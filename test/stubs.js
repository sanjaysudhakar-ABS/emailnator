/**
 * Minimal Apps Script environment for running the .gs sources under Node.
 * Enough of SpreadsheetApp / Utilities / PropertiesService / CacheService /
 * UrlFetchApp to exercise the schema, validation and scheduling logic.
 */

'use strict';

// ---------- date helpers (real timezone maths via Intl) ----------

function tzParts(date, tz) {
  const dtf = new Intl.DateTimeFormat('en-US', {
    timeZone: tz, hour12: false,
    year: 'numeric', month: '2-digit', day: '2-digit',
    hour: '2-digit', minute: '2-digit', second: '2-digit', weekday: 'short'
  });
  const out = {};
  for (const p of dtf.formatToParts(date)) out[p.type] = p.value;
  out.hour = out.hour === '24' ? '00' : out.hour;
  return out;
}

function tzOffsetMs(date, tz) {
  const p = tzParts(date, tz);
  const asUTC = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
  return asUTC - Math.floor(date.getTime() / 1000) * 1000;
}

const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const ISO_DOW = { Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 };

function formatDate(date, tz, pattern) {
  const p = tzParts(date, tz);
  const map = {
    'yyyy-MM-dd HH:mm': `${p.year}-${p.month}-${p.day} ${p.hour}:${p.minute}`,
    'yyyy-MM-dd': `${p.year}-${p.month}-${p.day}`,
    'd MMM yyyy': `${+p.day} ${MONTHS[+p.month - 1]} ${p.year}`,
    'd MMM HH:mm': `${+p.day} ${MONTHS[+p.month - 1]} ${p.hour}:${p.minute}`,
    'H': String(+p.hour),
    'u': String(ISO_DOW[p.weekday])
  };
  if (!(pattern in map)) throw new Error('stub formatDate: unsupported pattern ' + pattern);
  return map[pattern];
}

function parseDate(str, tz, pattern) {
  if (pattern !== 'yyyy-MM-dd HH:mm') throw new Error('stub parseDate: unsupported pattern ' + pattern);
  const m = /^(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})$/.exec(str);
  if (!m) throw new Error('stub parseDate: bad input ' + str);
  const [, y, mo, d, h, mi] = m.map(Number);
  let ts = Date.UTC(y, mo - 1, d, h, mi);
  for (let i = 0; i < 3; i++) ts = Date.UTC(y, mo - 1, d, h, mi) - tzOffsetMs(new Date(ts), tz);
  return new Date(ts);
}

// ---------- fake spreadsheet ----------

class FakeRange {
  constructor(sheet, row, col, numRows, numCols) {
    this.sheet = sheet;
    this.row = row; this.col = col;
    this.numRows = numRows; this.numCols = numCols;
  }
  getRow() { return this.row; }
  getColumn() { return this.col; }
  getNumRows() { return this.numRows; }
  getNumColumns() { return this.numCols; }
  getValues() {
    const out = [];
    for (let r = 0; r < this.numRows; r++) {
      const line = [];
      for (let c = 0; c < this.numCols; c++) line.push(this.sheet._get(this.row + r, this.col + c));
      out.push(line);
    }
    return out;
  }
  getValue() { return this.sheet._get(this.row, this.col); }
  setValues(vals) {
    if (vals.length !== this.numRows) throw new Error('setValues row mismatch');
    for (let r = 0; r < this.numRows; r++) {
      if (vals[r].length !== this.numCols) throw new Error('setValues col mismatch');
      for (let c = 0; c < this.numCols; c++) this.sheet._set(this.row + r, this.col + c, vals[r][c]);
    }
    this.sheet.writes.push({ row: this.row, col: this.col, numRows: this.numRows, numCols: this.numCols });
    return this;
  }
  setValue(v) {
    this.sheet._set(this.row, this.col, v);
    this.sheet.writes.push({ row: this.row, col: this.col, numRows: 1, numCols: 1 });
    return this;
  }
  setFontWeight() { return this; }
  setBackground() { return this; }
  setFontColor() { return this; }
  setFontStyle() { return this; }
  setHorizontalAlignment() { return this; }
  setNumberFormat() { return this; }
  setDataValidation(rule) {
    this.sheet._validations = this.sheet._validations || [];
    this.sheet._validations.push({
      row: this.row, col: this.col, numRows: this.numRows, numCols: this.numCols, rule: rule
    });
    return this;
  }
  clearDataValidations() { return this; }
}

class FakeSheet {
  constructor(name, rows) {
    this.name = name;
    this.cells = new Map();     // "r,c" -> value
    this.maxColumns = 26;
    this.maxRows = 1000;
    this.writes = [];
    (rows || []).forEach((line, r) => line.forEach((v, c) => this._set(r + 1, c + 1, v)));
  }
  _key(r, c) { return r + ',' + c; }
  _get(r, c) { const v = this.cells.get(this._key(r, c)); return v === undefined ? '' : v; }
  _set(r, c, v) {
    if (v === '' || v === null || v === undefined) this.cells.delete(this._key(r, c));
    else this.cells.set(this._key(r, c), v);
    if (c > this.maxColumns) this.maxColumns = c;
  }
  getName() { return this.name; }
  getLastRow() {
    let max = 0;
    for (const k of this.cells.keys()) max = Math.max(max, +k.split(',')[0]);
    return max;
  }
  getLastColumn() {
    let max = 0;
    for (const k of this.cells.keys()) max = Math.max(max, +k.split(',')[1]);
    return max;
  }
  getMaxColumns() { return this.maxColumns; }
  getMaxRows() { return this.maxRows; }
  insertColumnsAfter(after, count) { this.maxColumns = Math.max(this.maxColumns, after + count); return this; }
  getRange(row, col, numRows, numCols) {
    return new FakeRange(this, row, col, numRows === undefined ? 1 : numRows, numCols === undefined ? 1 : numCols);
  }
  getDataRange() { return this.getRange(1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  setFrozenRows() { return this; }
  autoResizeColumns() { return this; }
  setColumnWidth() { return this; }
  clear() { this.cells.clear(); return this; }
  appendRow(values) {
    const r = this.getLastRow() + 1;
    values.forEach((v, i) => this._set(r, i + 1, v));
    return this;
  }
  getConditionalFormatRules() { return this._cf || []; }
  setConditionalFormatRules(rules) { this._cf = rules; return this; }
  /** Test helper: full grid snapshot. */
  snapshot() {
    const rows = [];
    for (let r = 1; r <= this.getLastRow(); r++) {
      const line = [];
      for (let c = 1; c <= this.getLastColumn(); c++) line.push(this._get(r, c));
      rows.push(line);
    }
    return rows;
  }
}

class FakeSpreadsheet {
  constructor() { this.sheets = []; this.active = null; }
  getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; }
  insertSheet(name) { const s = new FakeSheet(name, []); this.sheets.push(s); return s; }
  addSheet(sheet) { this.sheets.push(sheet); return sheet; }
  getActiveSheet() { return this.active || this.sheets[0] || null; }
  setActiveSheet(sheet) { this.active = sheet; return sheet; }
}

// ---------- environment factory ----------

function makeEnv(options) {
  options = options || {};
  const ss = new FakeSpreadsheet();
  const props = new Map();
  const cache = new Map();
  const uiCalls = [];
  const fetched = [];

  const cfRule = () => {
    const rule = {
      _ranges: [],
      whenTextEqualTo() { return rule; },
      setBackground() { return rule; },
      setRanges(r) { rule._ranges = r; return rule; },
      build() { return { getRanges: () => rule._ranges }; }
    };
    return rule;
  };

  const env = {
    console,
    Logger: { log: (m) => uiCalls.push(String(m)) },
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ss,
      getUi: () => {
        if (options.headless) throw new Error('no ui');
        return {
          Button: { YES: 'YES', NO: 'NO', OK: 'OK', CANCEL: 'CANCEL' },
          ButtonSet: { YES_NO: 'YES_NO', OK: 'OK', OK_CANCEL: 'OK_CANCEL' },
          alert: (msg) => { uiCalls.push(String(msg)); return options.answer || 'OK'; },
          createMenu: () => {
            const m = { addItem: () => m, addSeparator: () => m, addToUi: () => m };
            return m;
          }
        };
      },
      flush: () => {},
      newConditionalFormatRule: cfRule,
      newDataValidation: () => {
        const rule = {
          _list: null,
          requireValueInList(list) { rule._list = list.slice(); return rule; },
          setAllowInvalid() { return rule; },
          setHelpText() { return rule; },
          build() { return rule; }
        };
        return rule;
      }
    },
    Utilities: {
      formatDate,
      parseDate,
      getUuid: () => 'uuid-' + Math.random().toString(16).slice(2),
      sleep: () => {},
      base64Encode: (v) => Buffer.from(typeof v === 'string' ? v : Buffer.from(v)).toString('base64'),
      base64EncodeWebSafe: (v) => Buffer.from(typeof v === 'string' ? v : Buffer.from(v))
        .toString('base64').replace(/\+/g, '-').replace(/\//g, '_'),
      Charset: { UTF_8: 'UTF-8' }
    },
    PropertiesService: {
      getScriptProperties: () => ({
        getProperty: (k) => (props.has(k) ? props.get(k) : null),
        setProperty: (k, v) => props.set(k, String(v)),
        deleteProperty: (k) => props.delete(k)
      })
    },
    CacheService: {
      getScriptCache: () => ({
        get: (k) => (cache.has(k) ? cache.get(k) : null),
        put: (k, v) => cache.set(k, v)
      })
    },
    UrlFetchApp: {
      fetch: (url) => {
        fetched.push(url);
        const domain = decodeURIComponent((/name=([^&]+)/.exec(url) || [])[1] || '');
        const hasMx = !(options.noMxDomains || ['nomx.example']).includes(domain);
        return {
          getResponseCode: () => 200,
          getContentText: () => JSON.stringify(hasMx ? { Status: 0, Answer: [{ data: '10 mx.example' }] } : { Status: 0 })
        };
      }
    },
    MailApp: { getRemainingDailyQuota: () => options.quota === undefined ? 400 : options.quota },
    GmailApp: {
      getDrafts: () => options.drafts || [],
      getAliases: () => [],
      getThreadById: () => null
    },
    Session: {
      getActiveUser: () => ({ getEmail: () => options.user || 'sender@example.com' }),
      getEffectiveUser: () => ({ getEmail: () => options.user || 'sender@example.com' })
    },
    ScriptApp: {
      getProjectTriggers: () => [],
      newTrigger: () => ({ timeBased: () => ({ everyMinutes: () => ({ create: () => {} }), everyHours: () => ({ create: () => {} }) }) }),
      deleteTrigger: () => {}
    },
    LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
    _test: { ss, props, cache, uiCalls, fetched, FakeSheet }
  };
  env.globalThis = env;
  return env;
}

module.exports = { makeEnv, FakeSheet, FakeSpreadsheet, formatDate, parseDate };
