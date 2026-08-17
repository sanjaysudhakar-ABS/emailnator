/** Shared helpers: UI, logging, identity. */

/**
 * SpreadsheetApp.getUi() throws when the script runs from a time trigger.
 * This returns a stub in that case so shared code can call ui_().alert()
 * without branching; the stub logs instead, and answers "no" to prompts.
 */
function ui_() {
  try {
    var ui = SpreadsheetApp.getUi();
    if (ui) return ui;
  } catch (e) { /* headless */ }

  var stub = {
    Button: { YES: 'YES', NO: 'NO', OK: 'OK', CANCEL: 'CANCEL' },
    ButtonSet: { YES_NO: 'YES_NO', OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
    alert: function (msg) { Logger.log(msg); return stub.Button.NO; },
    prompt: function (msg) { Logger.log(msg); return { getSelectedButton: function () { return stub.Button.CANCEL; } }; }
  };
  return stub;
}

function log_(email, step, subject, result, detail) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) return;
    var log = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
    if (!log) {
      log = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
      log.getRange(1, 1, 1, 6)
         .setValues([['Timestamp', 'Email', 'Step', 'Subject', 'Result', 'Detail']])
         .setFontWeight('bold');
      log.setFrozenRows(1);
    }
    log.appendRow([new Date(), email, step, subject, result, detail]);
  } catch (e) { /* logging must never break a send */ }
}

function primaryAddress_() {
  var addr = '';
  try { addr = String(Session.getActiveUser().getEmail() || ''); } catch (e) { /* trigger context */ }
  if (!addr) {
    try { addr = String(Session.getEffectiveUser().getEmail() || ''); } catch (e2) { /* give up */ }
  }
  return addr;
}

function myAddresses_() {
  var list = [primaryAddress_().toLowerCase()];
  try {
    GmailApp.getAliases().forEach(function (a) { list.push(String(a).toLowerCase()); });
  } catch (e) { /* aliases not available */ }
  if (CONFIG.SEND_AS) list.push(String(CONFIG.SEND_AS).toLowerCase());
  if (CONFIG.REPLY_TO) list.push(String(CONFIG.REPLY_TO).toLowerCase());
  return unique_(list.filter(Boolean));
}

function unique_(arr) {
  var seen = {};
  var out = [];
  (arr || []).forEach(function (v) {
    var k = String(v);
    if (seen[k]) return;
    seen[k] = true;
    out.push(v);
  });
  return out;
}

function shortDate_(d) {
  if (!(d instanceof Date)) return '';
  return Utilities.formatDate(d, CONFIG.TIMEZONE, 'd MMM HH:mm');
}
