/**
 * The sending loop. Runs on a time trigger, sends at most BATCH_SIZE emails,
 * and stops early on any of: outside the sending window, daily warm-up cap,
 * Gmail quota floor, or the run deadline.
 */

function processQueue() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return;

  var deadline = Date.now() + CONFIG.MAX_RUN_SECONDS * 1000;

  try {
    applySettings_();
    invalidateSchema_();

    if (!inSendingWindow_()) return;

    var cap = dailyCap_();
    var sentToday = sentToday_();
    if (sentToday >= cap) return;

    var quotaLeft = MailApp.getRemainingDailyQuota();
    if (quotaLeft < CONFIG.QUOTA_FLOOR) {
      log_('', '', '', 'HALTED', 'Gmail daily quota nearly exhausted (' + quotaLeft + ' left)');
      return;
    }

    var sheet = contactSheet_();
    var schema = getSchema_(true);

    if (schema.missing.length) {
      log_('', '', '', 'HALTED',
        'Unmapped required fields: ' + schema.missing.join(', ') + ' — run "Set up mapping"');
      return;
    }

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return;

    var width = Math.max(sheet.getLastColumn(), schema.width);
    var data = sheet.getRange(1, 1, lastRow, width).getValues();

    var me = myAddresses_();
    var templateCache = {};
    var budget = Math.min(CONFIG.BATCH_SIZE, cap - sentToday, quotaLeft - CONFIG.QUOTA_FLOOR);
    var sentThisRun = 0;

    for (var r = 1; r < data.length && budget > 0; r++) {
      if (Date.now() > deadline) break;

      var row = data[r];
      var rowNum = r + 1;
      if (isEmptyRow_(row)) continue;

      var email = cellText_(row, schema, 'EMAIL').toLowerCase();
      if (!emailSyntaxValid_(email)) continue;

      var status = cellText_(row, schema, 'STATUS');
      if (TERMINAL_STATUSES.indexOf(status) > -1 || status === 'Skipped') continue;

      var gate = rowSendable_(row, schema);
      if (!gate.ok) continue;

      var step = Number(cellText_(row, schema, 'STEP') || 0);
      if (step >= CONFIG.TEMPLATES.length) {
        writeFields_(sheet, rowNum, schema, { STATUS: 'Done', NEXT_DUE: '' });
        continue;
      }

      // Not due yet?
      var nextDue = cell_(row, schema, 'NEXT_DUE');
      if (step > 0 && nextDue instanceof Date && nextDue.getTime() > Date.now()) continue;

      var threadId = cellText_(row, schema, 'THREAD_ID');
      var messageId = cellText_(row, schema, 'MESSAGE_ID');

      // Before any follow-up, confirm they have not replied since the last sweep.
      if (step > 0 && threadId) {
        var reply = threadReply_(threadId, me);
        if (reply) { markReplied_(sheet, rowNum, schema, email, reply); continue; }
      }

      var mergeObj = rowToMergeObject_(row, schema);

      try {
        var result = sendStep_(email, mergeObj, step, threadId, messageId, templateCache);

        var now = new Date();
        var nextStep = step + 1;
        var done = nextStep >= CONFIG.TEMPLATES.length;

        var updates = {
          STATUS: done ? 'Done' : 'Sent',
          STEP: nextStep,
          LAST_SENT: now,
          NEXT_DUE: done ? '' : addBusinessDays_(now, CONFIG.FOLLOWUP_DELAY_DAYS[nextStep] || 0)
        };
        if (result.threadId) updates.THREAD_ID = result.threadId;
        if (result.messageId) updates.MESSAGE_ID = result.messageId;
        writeFields_(sheet, rowNum, schema, updates);

        log_(email, nextStep, result.subject, 'SENT', result.via);
        budget--;
        sentThisRun++;
        bumpDailyCounter_();

      } catch (err) {
        writeFields_(sheet, rowNum, schema, {
          STATUS: 'Error',
          NOTES: String(err && err.message ? err.message : err).slice(0, 250)
        });
        log_(email, step + 1, '', 'ERROR', String(err && err.stack ? err.stack : err).slice(0, 400));
        continue;
      }

      // Random pause so the send pattern does not look machine-generated.
      if (budget > 0 && Date.now() < deadline) {
        var gap = CONFIG.MIN_GAP_SECONDS +
          Math.floor(Math.random() * Math.max(1, CONFIG.MAX_GAP_SECONDS - CONFIG.MIN_GAP_SECONDS));
        var room = Math.floor((deadline - Date.now()) / 1000);
        if (room > 5) Utilities.sleep(Math.min(gap, room) * 1000);
      }
    }

    if (sentThisRun > 0) SpreadsheetApp.flush();

  } finally {
    lock.releaseLock();
  }
}

/**
 * Builds the merge context for a row: every non-managed column by its own
 * header, plus the canonical field labels, plus configured defaults.
 * Lookup is case/punctuation-insensitive, so {{first name}}, {{FirstName}}
 * and {{first_name}} all resolve.
 */
function rowToMergeObject_(row, schema) {
  var obj = { _lookup: {} };

  function put_(key, value) {
    if (!key) return;
    obj[key] = value;
    obj._lookup[normalizeHeader_(key)] = value;
  }

  schema.dataColumns.forEach(function (dc) {
    var v = row[dc.col - 1];
    if (v instanceof Date) v = Utilities.formatDate(v, CONFIG.TIMEZONE, 'd MMM yyyy');
    put_(dc.header, v === null || v === undefined ? '' : String(v).trim());
  });

  // Canonical aliases: {{FirstName}} works whatever the column is called.
  Object.keys(INPUT_FIELDS).forEach(function (f) {
    if (!schema.col[f]) return;
    put_(INPUT_FIELDS[f].label, cellText_(row, schema, f));
  });

  Object.keys(CONFIG.DEFAULTS).forEach(function (k) {
    var norm = normalizeHeader_(k);
    if (!obj._lookup[norm]) put_(k, CONFIG.DEFAULTS[k]);
  });

  return obj;
}

/**
 * Writes state fields back to one row. Columns that happen to sit next to each
 * other are written in a single call; the rest go individually, so no column
 * this script does not own is ever touched.
 */
function writeFields_(sheet, rowNum, schema, updates) {
  var items = [];
  Object.keys(updates).forEach(function (f) {
    var col = schema.col[f];
    if (col) items.push({ col: col, value: updates[f] });
  });
  if (!items.length) return;

  items.sort(function (a, b) { return a.col - b.col; });

  var i = 0;
  while (i < items.length) {
    var run = [items[i]];
    while (i + 1 < items.length && items[i + 1].col === items[i].col + 1) {
      run.push(items[i + 1]);
      i++;
    }
    i++;
    var values = [run.map(function (x) { return x.value; })];
    sheet.getRange(rowNum, run[0].col, 1, run.length).setValues(values);
  }
}
