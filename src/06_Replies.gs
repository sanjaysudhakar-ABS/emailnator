/**
 * Reply detection. A human reply stops the sequence; opt-out language also
 * adds the address to the Suppression sheet; bounces are marked separately.
 * Out-of-office autoresponders are noted but do NOT stop the sequence.
 */

function sweepReplies() {
  applySettings_();
  invalidateSchema_();

  var sheet = contactSheet_();
  var schema = getSchema_(true);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var width = Math.max(sheet.getLastColumn(), schema.width);
  var data = sheet.getRange(1, 1, lastRow, width).getValues();
  var me = myAddresses_();
  var found = 0;

  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    if (isEmptyRow_(row)) continue;

    var status = cellText_(row, schema, 'STATUS');
    if (TERMINAL_STATUSES.indexOf(status) > -1) continue;

    var threadId = cellText_(row, schema, 'THREAD_ID');
    if (!threadId) continue;

    var reply = threadReply_(threadId, me);
    if (!reply) continue;

    if (reply.autoreply) {
      writeFields_(sheet, r + 1, schema, { NOTES: 'Auto-reply seen ' + shortDate_(new Date()) });
      continue;
    }

    markReplied_(sheet, r + 1, schema, cellText_(row, schema, 'EMAIL'), reply);
    found++;
  }

  SpreadsheetApp.flush();
  return found;
}

/** Returns the first message on the thread that is not from us, or null. */
function threadReply_(threadId, myAddresses) {
  if (!threadId) return null;

  var thread;
  try { thread = GmailApp.getThreadById(threadId); } catch (e) { return null; }
  if (!thread) return null;

  var msgs = thread.getMessages();
  for (var i = 0; i < msgs.length; i++) {
    var from = String(msgs[i].getFrom() || '').toLowerCase();
    var isMine = myAddresses.some(function (a) { return a && from.indexOf(a) > -1; });
    if (isMine) continue;

    var subject = String(msgs[i].getSubject() || '').toLowerCase();
    var body = String(msgs[i].getPlainBody() || '').slice(0, 2000);
    return {
      from: from,
      subject: subject,
      body: body,
      date: msgs[i].getDate(),
      autoreply: looksAutomated_(subject, body, msgs[i])
    };
  }
  return null;
}

function looksAutomated_(subject, body, message) {
  var hay = (subject + ' ' + String(body || '').slice(0, 400)).toLowerCase();
  if (CONFIG.AUTOREPLY_HINTS.some(function (h) { return hay.indexOf(h) > -1; })) return true;
  try {
    var raw = message.getHeader ? String(message.getHeader('Auto-Submitted') || '') : '';
    if (raw && raw.toLowerCase().indexOf('auto-') === 0) return true;
  } catch (e) { /* header access is best-effort */ }
  return false;
}

function markReplied_(sheet, rowNum, schema, email, reply) {
  var body = String(reply.body || '').toLowerCase();
  var from = String(reply.from || '').toLowerCase();

  var optedOut = CONFIG.UNSUB_KEYWORDS.some(function (k) { return body.indexOf(k) > -1; });
  var bounced = CONFIG.BOUNCE_SENDERS.some(function (s) { return from.indexOf(s) > -1; });

  var status = bounced ? 'Bounced' : (optedOut ? 'Unsubscribed' : 'Replied');
  var note = bounced ? 'Delivery failure reported by ' + trunc_(from, 60)
           : (optedOut ? 'Opt-out language detected in reply' : 'Replied ' + shortDate_(reply.date));

  writeFields_(sheet, rowNum, schema, {
    STATUS: status,
    REPLIED: 'YES',
    NEXT_DUE: '',
    NOTES: note
  });

  if (optedOut || bounced) addToSuppression_(email, status);
  log_(email, '', '', status.toUpperCase(), trunc_(String(reply.body || '').replace(/\s+/g, ' '), 160));
}
