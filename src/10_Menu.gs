/** Menu, one-time setup and the status readout. */

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('StealthGear Outreach')
    .addItem('1. Prepare sheet', 'setupSheet')
    .addItem('1b. Use active sheet as data source', 'useActiveSheetAsDataSource')
    .addItem('2. Set up mapping', 'setupMappingSheet')
    .addItem('3. Set up settings', 'setupSettingsSheet')
    .addSeparator()
    .addItem('4. Check data', 'checkData')
    .addItem('5. Check templates', 'verifyTemplates')
    .addItem('6. Send test to myself', 'sendTestEmail')
    .addItem('7. Start sending (install trigger)', 'installTrigger')
    .addSeparator()
    .addItem('Run one batch now', 'processQueue')
    .addItem('Check replies now', 'sweepRepliesInteractive')
    .addItem('Show status', 'showStatus')
    .addSeparator()
    .addItem('Apply suggested email fixes', 'applySuggestedFixes')
    .addItem('Revert applied fixes', 'revertAppliedFixes')
    .addSeparator()
    .addItem('Pause sending (remove triggers)', 'removeTriggers')
    .addItem('Reset today counter', 'resetDailyCounter')
    .addItem('Restart warm-up ramp', 'resetWarmup')
    .addToUi();
}

/**
 * Prepares whatever sheet you point at. Existing data is never touched:
 * the script only appends its own Status/Step/... and Check_* columns to the
 * right of what is already there.
 */
function setupSheet() {
  applySettings_();
  invalidateSchema_();

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  var created = false;

  if (!sh) {
    sh = ss.insertSheet(CONFIG.SHEET_NAME);
    var starter = ['Email', 'FirstName', 'Company'];
    sh.getRange(1, 1, 1, starter.length).setValues([starter]);
    created = true;
  }

  var schema = buildSchema_(sh, true);
  SCHEMA_CACHE = schema;

  sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).setFontWeight('bold');
  sh.setFrozenRows(1);

  if (!ss.getSheetByName(CONFIG.LOG_SHEET_NAME)) {
    var log = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    log.getRange(1, 1, 1, 6)
       .setValues([['Timestamp', 'Email', 'Step', 'Subject', 'Result', 'Detail']])
       .setFontWeight('bold');
    log.setFrozenRows(1);
  }
  setupSuppressionSheet();

  var mapped = Object.keys(INPUT_FIELDS).filter(function (f) { return !!schema.col[f]; })
    .map(function (f) { return INPUT_FIELDS[f].label + ' ← "' + schema.headers[schema.col[f] - 1] + '"'; });

  ui_().alert(
    (created
      ? 'Created the "' + CONFIG.SHEET_NAME + '" sheet. Paste your data under the headers.\n\n'
      : 'Sheet "' + CONFIG.SHEET_NAME + '" prepared. Your existing columns were left exactly as they were.\n\n') +
    'Fields detected:\n  ' + (mapped.length ? mapped.join('\n  ') : 'none') + '\n\n' +
    (schema.missing.length
      ? 'STILL MISSING (required): ' +
        schema.missing.map(function (f) { return INPUT_FIELDS[f].label; }).join(', ') +
        '\nRun "Set up mapping" and point them at the right headers.\n\n'
      : '') +
    'Script-owned columns (Status … Check_At) were added on the right. ' +
    'Next: "Check data", then "Check templates", then a test send.'
  );
}

function installTrigger() {
  applySettings_();
  removeTriggers(true);
  ScriptApp.newTrigger('processQueue').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('sweepReplies').timeBased().everyHours(2).create();

  ui_().alert(
    'Sending started.\n\n' +
    'A batch of up to ' + CONFIG.BATCH_SIZE + ' runs every 30 minutes inside your window (' +
    CONFIG.SEND_START_HOUR + ':00–' + CONFIG.SEND_END_HOUR + ':59 ' + CONFIG.TIMEZONE + '). ' +
    'Today\'s cap is ' + dailyCap_() + '. Replies are swept every 2 hours.\n\n' +
    (CONFIG.REQUIRE_VALIDATION
      ? 'Rows that have not passed "Check data" will be skipped, and FAIL rows are never sent.\n\n'
      : '') +
    'Use "Pause sending" to stop at any time.'
  );
}

function removeTriggers(silent) {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  if (!silent) ui_().alert('Sending paused. All triggers removed.');
}

function sweepRepliesInteractive() {
  var n = sweepReplies();
  ui_().alert(n ? n + ' new reply/replies found and marked.' : 'No new replies.');
}

function showStatus() {
  applySettings_();
  invalidateSchema_();

  var sheet = contactSheet_();
  var schema = getSchema_(false);
  var lastRow = sheet.getLastRow();

  var statusCounts = {};
  var checkCounts = {};
  var inSequence = 0;
  var unchecked = 0;
  var rows = 0;

  if (lastRow >= 2) {
    var width = Math.max(sheet.getLastColumn(), schema.width);
    var data = sheet.getRange(2, 1, lastRow - 1, width).getValues();
    for (var i = 0; i < data.length; i++) {
      var row = data[i];
      if (isEmptyRow_(row)) continue;
      if (!schema.col.EMAIL || !cellText_(row, schema, 'EMAIL')) continue;
      rows++;

      var s = cellText_(row, schema, 'STATUS') || 'Queued';
      statusCounts[s] = (statusCounts[s] || 0) + 1;
      if (s === 'Queued' || s === 'Sent') inSequence++;

      var c = cellText_(row, schema, 'CHECK_STATUS') || '(unchecked)';
      checkCounts[c] = (checkCounts[c] || 0) + 1;
      if (c === '(unchecked)') unchecked++;
    }
  }

  var mappingLines = Object.keys(INPUT_FIELDS).map(function (f) {
    var col = schema.col[f];
    return '  ' + INPUT_FIELDS[f].label + ': ' +
      (col ? '"' + schema.headers[col - 1] + '"' : (INPUT_FIELDS[f].required ? 'NOT MAPPED (required)' : '—'));
  });

  var fmt = function (obj) {
    return Object.keys(obj).sort().map(function (k) { return '  ' + k + ': ' + obj[k]; }).join('\n') || '  none';
  };

  ui_().alert(
    'StealthGear Outreach\n\n' +
    'Sheet: ' + CONFIG.SHEET_NAME + ' (' + rows + ' contact rows)\n\n' +
    'Field mapping:\n' + mappingLines.join('\n') + '\n' +
    (schema.ambiguous.length ? '  ! ambiguous: ' + schema.ambiguous.join('; ') + '\n' : '') +
    '\nSend status:\n' + fmt(statusCounts) +
    '\n\nData check:\n' + fmt(checkCounts) +
    (unchecked && CONFIG.REQUIRE_VALIDATION
      ? '\n  ' + unchecked + ' unchecked row(s) will be skipped until you run "Check data"'
      : '') +
    '\n\nStill in sequence: ' + inSequence +
    '\nDaily cap today: ' + dailyCap_() + ' (day ' + daysSinceStart_() + ' of warm-up)' +
    '\nSent today: ' + sentToday_() +
    '\nGmail quota left: ' + MailApp.getRemainingDailyQuota() +
    '\nTriggers active: ' + ScriptApp.getProjectTriggers().length +
    '\nSending window open: ' + (inSendingWindow_() ? 'yes' : 'no') +
    '\nGmail advanced service: ' + (gmailApiAvailable_() ? 'enabled' : 'off (follow-ups use GmailApp reply)') +
    (SETTINGS_UNKNOWN_KEYS.length
      ? '\n\nUnknown keys on the Settings sheet (ignored): ' + SETTINGS_UNKNOWN_KEYS.join(', ')
      : '')
  );
}
