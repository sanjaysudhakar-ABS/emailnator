/**
 * Schema resolution: turns whatever headers your sheet happens to have into
 * the logical fields the rest of the script talks about.
 *
 * Resolution order for each logical field:
 *   1. Explicit override from the Mapping sheet (or script properties)
 *   2. Alias match against the header row (case/space/punctuation-insensitive)
 *   3. Unresolved — reported, not guessed
 *
 * Nothing else in the codebase knows a column number.
 */

var SCHEMA_CACHE = null;

function normalizeHeader_(s) {
  return String(s === null || s === undefined ? '' : s)
    .replace(/ /g, ' ')
    .trim()
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '');
}

/** Reads the Mapping sheet: logical field -> exact header text in your sheet. */
function readMappingOverride_() {
  var out = {};
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) return out;

  var sh = ss.getSheetByName(CONFIG.MAPPING_SHEET_NAME);
  if (sh && sh.getLastRow() > 1) {
    var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
    rows.forEach(function (r) {
      var field = String(r[0] || '').trim().toUpperCase();
      var header = String(r[1] || '').trim();
      if (field && header) out[field] = header;
    });
    return out;
  }

  // Fallback: a JSON override stashed in script properties.
  try {
    var raw = PropertiesService.getScriptProperties().getProperty(PROP_MAPPING_OVERRIDE);
    if (raw) {
      var parsed = JSON.parse(raw);
      Object.keys(parsed).forEach(function (k) { out[String(k).toUpperCase()] = parsed[k]; });
    }
  } catch (e) { /* ignore malformed override */ }

  return out;
}

/**
 * Builds the schema for a sheet.
 * @param {Sheet} sheet
 * @param {boolean} create  append any missing script-owned columns
 */
function buildSchema_(sheet, create) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];

  var byNorm = {};
  for (var c = 0; c < headers.length; c++) {
    var n = normalizeHeader_(headers[c]);
    if (n && byNorm[n] === undefined) byNorm[n] = c + 1;
  }

  var override = readMappingOverride_();
  var schema = {
    sheet: sheet,
    headers: headers,
    byNorm: byNorm,
    col: {},          // logical field -> 1-based column
    source: {},       // logical field -> 'mapping' | 'alias' | 'created'
    missing: [],      // required input fields with no column
    unmapped: [],     // optional input fields with no column
    ambiguous: []     // headers that matched more than one logical field
  };

  var claimed = {};   // column -> logical field, to spot double-mapping

  function resolve_(field, def) {
    var wanted = override[field];
    if (wanted) {
      var oc = byNorm[normalizeHeader_(wanted)];
      if (oc) { schema.col[field] = oc; schema.source[field] = 'mapping'; return; }
    }
    var aliases = def.aliases || [def.label];
    for (var i = 0; i < aliases.length; i++) {
      var col = byNorm[normalizeHeader_(aliases[i])];
      if (col) { schema.col[field] = col; schema.source[field] = 'alias'; return; }
    }
  }

  Object.keys(INPUT_FIELDS).forEach(function (f) { resolve_(f, INPUT_FIELDS[f]); });
  Object.keys(STATE_FIELDS).forEach(function (f) { resolve_(f, STATE_FIELDS[f]); });
  Object.keys(AUDIT_FIELDS).forEach(function (f) {
    resolve_(f, { label: AUDIT_FIELDS[f].label, aliases: [AUDIT_FIELDS[f].label] });
  });

  Object.keys(schema.col).forEach(function (f) {
    var col = schema.col[f];
    if (claimed[col] && claimed[col] !== f) {
      schema.ambiguous.push(headers[col - 1] + ' → ' + claimed[col] + ' & ' + f);
    }
    claimed[col] = f;
  });

  Object.keys(INPUT_FIELDS).forEach(function (f) {
    if (schema.col[f]) return;
    if (INPUT_FIELDS[f].required) schema.missing.push(f);
    else schema.unmapped.push(f);
  });

  // Script-owned columns are created on demand, appended to the right.
  if (create) {
    var toAdd = [];
    ['STATE', 'AUDIT'].forEach(function (kind) {
      var defs = kind === 'STATE' ? STATE_FIELDS : AUDIT_FIELDS;
      Object.keys(defs).forEach(function (f) {
        if (!schema.col[f]) toAdd.push({ field: f, label: defs[f].label });
      });
    });

    if (toAdd.length) {
      var start = Math.max(sheet.getLastColumn(), headers.length) + 1;
      var needed = start + toAdd.length - 1 - sheet.getMaxColumns();
      if (needed > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), needed);

      var labels = toAdd.map(function (t) { return t.label; });
      sheet.getRange(1, start, 1, labels.length).setValues([labels])
           .setFontWeight('bold').setBackground('#0b0c0d').setFontColor('#ffffff');

      toAdd.forEach(function (t, i) {
        schema.col[t.field] = start + i;
        schema.source[t.field] = 'created';
        schema.headers[start + i - 1] = t.label;
        schema.byNorm[normalizeHeader_(t.label)] = start + i;
      });
      SpreadsheetApp.flush();
    }
  }

  // Every column that is not script-owned is available as a merge tag.
  var managed = {};
  Object.keys(STATE_FIELDS).concat(Object.keys(AUDIT_FIELDS)).forEach(function (f) {
    if (schema.col[f]) managed[schema.col[f]] = true;
  });
  schema.dataColumns = [];
  for (var i = 0; i < schema.headers.length; i++) {
    var h = String(schema.headers[i] || '').trim();
    if (!h || managed[i + 1]) continue;
    schema.dataColumns.push({ header: h, col: i + 1 });
  }

  schema.width = Math.max(sheet.getLastColumn(), schema.headers.length);
  return schema;
}

/** Cached schema for the configured contacts sheet. */
function getSchema_(create) {
  if (SCHEMA_CACHE && !create) return SCHEMA_CACHE;
  var schema = buildSchema_(contactSheet_(), !!create);
  SCHEMA_CACHE = schema;
  return schema;
}

function invalidateSchema_() { SCHEMA_CACHE = null; }

function contactSheet_() {
  applySettings_();
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sh) {
    throw new Error('Sheet "' + CONFIG.SHEET_NAME + '" not found. ' +
      'Either rename your data sheet, or set SHEET_NAME on the Settings sheet.');
  }
  return sh;
}

// --- row helpers ------------------------------------------------

/** Value of a logical field in a row array (0-based array, 1-based columns). */
function cell_(row, schema, field) {
  var col = schema.col[field];
  if (!col) return '';
  var v = row[col - 1];
  return v === null || v === undefined ? '' : v;
}

function cellText_(row, schema, field) {
  var v = cell_(row, schema, field);
  if (v instanceof Date) return Utilities.formatDate(v, CONFIG.TIMEZONE, 'd MMM yyyy');
  return String(v).trim();
}

/**
 * User-facing headers on a data sheet: everything that is not a script-owned
 * Status/Check_* column. Used to build the Mapping picker for new datasets.
 */
function listUserHeaders_(sheet) {
  var lastCol = Math.max(sheet.getLastColumn(), 1);
  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var managed = {};
  Object.keys(STATE_FIELDS).forEach(function (f) {
    managed[normalizeHeader_(STATE_FIELDS[f].label)] = true;
  });
  Object.keys(AUDIT_FIELDS).forEach(function (f) {
    managed[normalizeHeader_(AUDIT_FIELDS[f].label)] = true;
  });

  var out = [];
  var seen = {};
  for (var i = 0; i < headers.length; i++) {
    var h = String(headers[i] || '').trim();
    if (!h) continue;
    var n = normalizeHeader_(h);
    if (managed[n] || seen[n]) continue;
    seen[n] = true;
    out.push(h);
  }
  return out;
}

/**
 * Writes the mapping the script resolved into a Mapping sheet, so you can see
 * and correct it. Column B is editable and gets a dropdown of every header on
 * the bound data sheet — paste a new CSV with different names, re-run this,
 * and remapping is a pick from the list.
 */
function setupMappingSheet() {
  applySettings_();
  invalidateSchema_();
  var dataSheet = contactSheet_();
  var schema = buildSchema_(dataSheet, false);
  var available = listUserHeaders_(dataSheet);

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.MAPPING_SHEET_NAME);
  if (!sh) sh = ss.insertSheet(CONFIG.MAPPING_SHEET_NAME);
  sh.clear();

  var rows = [['Field', 'Header in "' + CONFIG.SHEET_NAME + '"', 'Required', 'Detected by', 'Notes']];

  Object.keys(INPUT_FIELDS).forEach(function (f) {
    var def = INPUT_FIELDS[f];
    var col = schema.col[f];
    rows.push([
      f,
      col ? String(schema.headers[col - 1]) : '',
      def.required ? 'yes' : 'no',
      col ? schema.source[f] : 'not found',
      col ? '' : (def.required
        ? 'REQUIRED — pick the matching header from the dropdown'
        : 'Optional — leave blank if this dataset has no such column')
    ]);
  });

  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#0b0c0d').setFontColor('#ffffff');
  sh.setFrozenRows(1);

  // Dropdown on column B so remapping a new dataset is pick-from-list, not
  // type-the-exact-text. Invalid values are still allowed so free typing works.
  if (available.length && rows.length > 1) {
    var rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(available, true)
      .setAllowInvalid(true)
      .setHelpText('Headers found on "' + CONFIG.SHEET_NAME + '"')
      .build();
    sh.getRange(2, 2, rows.length - 1, 1).setDataValidation(rule);
  }

  // Side catalog: every header on the bound sheet, so you can see what is there
  // when the dataset changes.
  var catalog = [['Available headers on "' + CONFIG.SHEET_NAME + '"', 'Used by']];
  available.forEach(function (h) {
    var usedBy = [];
    Object.keys(schema.col).forEach(function (f) {
      if (!INPUT_FIELDS[f]) return;
      if (normalizeHeader_(schema.headers[schema.col[f] - 1]) === normalizeHeader_(h)) {
        usedBy.push(f);
      }
    });
    catalog.push([h, usedBy.join(', ') || '— (usable as {{' + h + '}} merge tag)']);
  });
  if (catalog.length === 1) catalog.push(['(no headers found)', '']);

  sh.getRange(1, 7, catalog.length, 2).setValues(catalog);
  sh.getRange(1, 7, 1, 2).setFontWeight('bold').setBackground('#0b0c0d').setFontColor('#ffffff');

  var note = sh.getRange(rows.length + 2, 1);
  note.setValue(
    'Bound data sheet: "' + CONFIG.SHEET_NAME + '". Column B is the only editable ' +
    'mapping column — pick a header from the dropdown, or type the exact text. ' +
    'Leave optional fields blank. To point at a different dataset, open that ' +
    'sheet and run "Use active sheet as data source", then re-run this.'
  );
  note.setFontStyle('italic');

  sh.autoResizeColumns(1, 5);
  sh.autoResizeColumns(7, 2);
  sh.setColumnWidth(2, 260);
  sh.setColumnWidth(8, 320);

  var mappedCount = Object.keys(INPUT_FIELDS).filter(function (f) { return !!schema.col[f]; }).length;
  var unusable = schema.missing.map(function (f) { return INPUT_FIELDS[f].label; });
  ui_().alert(
    'Mapping for "' + CONFIG.SHEET_NAME + '"\n\n' +
    'Detected: ' + mappedCount + ' of ' + Object.keys(INPUT_FIELDS).length + ' fields.\n' +
    'Headers on sheet: ' + available.length + '\n' +
    (unusable.length ? 'Still unmapped and required: ' + unusable.join(', ') + '\n' : '') +
    (schema.ambiguous.length ? 'Ambiguous headers: ' + schema.ambiguous.join('; ') + '\n' : '') +
    '\nEdit column B (dropdown) to remap any field. Extra columns stay as merge tags.'
  );
}

/**
 * Rebinds the engine to whichever sheet is currently active. Use this when you
 * paste a new CSV into a different tab (or rename the data tab) — it updates
 * SHEET_NAME on the Settings sheet, appends Status/Check_* columns if needed,
 * and rebuilds the Mapping sheet against the new headers. Source cells are
 * never rewritten.
 */
function useActiveSheetAsDataSource() {
  applySettings_();

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var active = ss.getActiveSheet();
  if (!active) { ui_().alert('No active sheet.'); return; }

  var name = active.getName();
  var reserved = [
    CONFIG.MAPPING_SHEET_NAME, CONFIG.SETTINGS_SHEET_NAME,
    CONFIG.LOG_SHEET_NAME, CONFIG.SUPPRESSION_SHEET_NAME
  ];
  if (reserved.indexOf(name) > -1) {
    ui_().alert(
      '"' + name + '" is a control sheet, not a contact list.\n\n' +
      'Click the tab that holds your data, then run this again.'
    );
    return;
  }

  if (active.getLastRow() < 1 || !String(active.getRange(1, 1).getValue() || '').trim()) {
    ui_().alert(
      'Sheet "' + name + '" has no header row.\n\n' +
      'Put column headers in row 1, paste your data under them, then retry.'
    );
    return;
  }

  CONFIG.SHEET_NAME = name;
  writeSetting_('SHEET_NAME', name);
  invalidateSchema_();

  var schema = buildSchema_(active, true);
  SCHEMA_CACHE = schema;
  active.getRange(1, 1, 1, Math.max(active.getLastColumn(), 1)).setFontWeight('bold');
  active.setFrozenRows(1);

  if (!ss.getSheetByName(CONFIG.LOG_SHEET_NAME)) {
    var log = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    log.getRange(1, 1, 1, 6)
       .setValues([['Timestamp', 'Email', 'Step', 'Subject', 'Result', 'Detail']])
       .setFontWeight('bold');
    log.setFrozenRows(1);
  }
  setupSuppressionSheet();

  // Rebuild Mapping against the new headers (alerts on its own).
  setupMappingSheet();
}
