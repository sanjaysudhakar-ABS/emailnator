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
 * Writes the mapping the script resolved into a Mapping sheet, so you can see
 * and correct it. Editing a header there re-points the field without code
 * changes.
 */
function setupMappingSheet() {
  applySettings_();
  invalidateSchema_();
  var schema = buildSchema_(contactSheet_(), false);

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
      col ? '' : 'Type the exact header text here to map it'
    ]);
  });

  sh.getRange(1, 1, rows.length, 5).setValues(rows);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#0b0c0d').setFontColor('#ffffff');
  sh.setFrozenRows(1);
  sh.autoResizeColumns(1, 5);

  var note = sh.getRange(rows.length + 2, 1);
  note.setValue(
    'Column B is the only editable column. Put the exact header text from your ' +
    'data sheet next to each field. Leave blank for fields you do not have — ' +
    'only fields marked required must be mapped.'
  );
  note.setFontStyle('italic');

  var unusable = schema.missing.map(function (f) { return INPUT_FIELDS[f].label; });
  ui_().alert(
    'Mapping sheet ready.\n\n' +
    'Detected: ' + Object.keys(INPUT_FIELDS).filter(function (f) { return !!schema.col[f]; }).length +
    ' of ' + Object.keys(INPUT_FIELDS).length + ' fields.\n' +
    (unusable.length ? 'Still unmapped and required: ' + unusable.join(', ') + '\n' : '') +
    (schema.ambiguous.length ? 'Ambiguous headers: ' + schema.ambiguous.join('; ') + '\n' : '') +
    '\nEdit column B on the Mapping sheet to correct anything.'
  );
}
