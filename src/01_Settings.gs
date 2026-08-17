/**
 * Settings sheet: key/value overrides for CONFIG, so limits, windows and
 * template names can be changed without touching code.
 *
 * Values are coerced to the type of the existing CONFIG entry:
 *   number  -> Number(value)
 *   boolean -> true/yes/1 vs false/no/0
 *   array   -> JSON if it parses, otherwise a comma-separated list
 *   string  -> used verbatim
 *
 * Unknown keys are ignored (and reported by "Show status") rather than
 * silently swallowed, so a typo in the sheet is visible.
 */

var SETTINGS_APPLIED = false;
var SETTINGS_UNKNOWN_KEYS = [];

/** Loads the Settings sheet over CONFIG. Safe to call repeatedly. */
function applySettings_() {
  if (SETTINGS_APPLIED) return;
  SETTINGS_APPLIED = true;
  SETTINGS_UNKNOWN_KEYS = [];

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return;
  var sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return;

  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (var i = 0; i < rows.length; i++) {
    var key = String(rows[i][0] || '').trim();
    if (!key || key.charAt(0) === '#') continue;

    var raw = rows[i][1];
    if (raw === '' || raw === null || raw === undefined) continue;

    if (!Object.prototype.hasOwnProperty.call(CONFIG, key)) {
      SETTINGS_UNKNOWN_KEYS.push(key);
      continue;
    }
    var coerced = coerceSetting_(CONFIG[key], raw);
    if (coerced !== undefined) CONFIG[key] = coerced;
  }
}

function coerceSetting_(current, raw) {
  if (typeof current === 'number') {
    var n = Number(raw);
    return isNaN(n) ? undefined : n;
  }
  if (typeof current === 'boolean') {
    var s = String(raw).trim().toLowerCase();
    if (['true', 'yes', 'y', '1', 'on'].indexOf(s) > -1) return true;
    if (['false', 'no', 'n', '0', 'off'].indexOf(s) > -1) return false;
    return undefined;
  }
  if (Array.isArray(current)) {
    var text = String(raw).trim();
    if (text.charAt(0) === '[') {
      try { return JSON.parse(text); } catch (e) { /* fall through to CSV */ }
    }
    var parts = text.split(',').map(function (p) { return p.trim(); })
                    .filter(function (p) { return p !== ''; });
    // Numeric lists (SEND_DAYS, FOLLOWUP_DELAY_DAYS) stay numeric.
    var allNumeric = parts.length > 0 && parts.every(function (p) { return p !== '' && !isNaN(Number(p)); });
    return allNumeric ? parts.map(Number) : parts;
  }
  if (current !== null && typeof current === 'object') {
    try { return JSON.parse(String(raw)); } catch (e) { return undefined; }
  }
  return String(raw);
}

/** Creates the Settings sheet pre-filled with the current values. */
function setupSettingsSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CONFIG.SETTINGS_SHEET_NAME);
  sh.clear();

  var keys = [
    'FROM_NAME', 'REPLY_TO', 'SEND_AS',
    'TEMPLATES', 'SUBJECTS', 'FOLLOWUP_DELAY_DAYS',
    'BATCH_SIZE', 'MIN_GAP_SECONDS', 'MAX_GAP_SECONDS', 'MAX_RUN_SECONDS',
    'WARMUP', 'SEND_DAYS', 'SEND_START_HOUR', 'SEND_END_HOUR', 'TIMEZONE',
    'STRICT_MERGE', 'REQUIRE_VALIDATION', 'SEND_ON_REVIEW',
    'SHEET_NAME', 'TEST_RECIPIENT'
  ];

  var rows = [['Setting', 'Value', 'What it does']];
  var help = {
    FROM_NAME: 'Display name on outgoing mail',
    REPLY_TO: 'Address replies go to',
    SEND_AS: 'Verified alias to send from; blank = primary address',
    TEMPLATES: 'Gmail draft subjects used as templates, one per step',
    SUBJECTS: 'Real subject lines; blank for steps 2+ inherits "Re: ..."',
    FOLLOWUP_DELAY_DAYS: 'Working days to wait before each step',
    BATCH_SIZE: 'Max emails per trigger run',
    MIN_GAP_SECONDS: 'Shortest random pause between sends',
    MAX_GAP_SECONDS: 'Longest random pause between sends',
    MAX_RUN_SECONDS: 'Stop a run before the 6-minute Apps Script limit',
    WARMUP: 'JSON [[days, daily cap], ...]; first match wins',
    SEND_DAYS: '0=Sun … 6=Sat',
    SEND_START_HOUR: 'Earliest hour a send may start',
    SEND_END_HOUR: 'Last hour a send may start',
    TIMEZONE: 'IANA timezone for the sending window',
    STRICT_MERGE: 'TRUE = abort a send when a merge tag cannot be resolved',
    REQUIRE_VALIDATION: 'TRUE = never send to rows that have not passed "Check data"',
    SEND_ON_REVIEW: 'TRUE = REVIEW rows are still sent; FAIL rows never are',
    SHEET_NAME: 'Name of the sheet holding your contacts',
    TEST_RECIPIENT: 'Where "Send test to myself" goes'
  };

  keys.forEach(function (k) {
    var v = CONFIG[k];
    var out = Array.isArray(v) || (v !== null && typeof v === 'object') ? JSON.stringify(v) : v;
    rows.push([k, out, help[k] || '']);
  });

  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  sh.getRange(1, 1, 1, 3).setFontWeight('bold').setBackground('#0b0c0d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 190);
  sh.setColumnWidth(2, 320);
  sh.setColumnWidth(3, 420);
  sh.getRange(2, 2, rows.length - 1, 1).setNumberFormat('@'); // keep JSON as text
}

/**
 * Upserts one Settings row. Creates the sheet (pre-filled) if it is missing.
 * Used when the user rebinds the engine to a different data tab.
 */
function writeSetting_(key, value) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  if (!sh) {
    setupSettingsSheet();
    sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET_NAME);
  }
  if (!sh) return;

  var last = Math.max(sh.getLastRow(), 1);
  var keys = sh.getRange(1, 1, last, 1).getValues();
  var out = Array.isArray(value) || (value !== null && typeof value === 'object')
    ? JSON.stringify(value) : value;

  for (var i = 1; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim() === key) {
      sh.getRange(i + 1, 2).setValue(out).setNumberFormat('@');
      return;
    }
  }
  sh.appendRow([key, out, '']);
  sh.getRange(sh.getLastRow(), 2).setNumberFormat('@');
}
