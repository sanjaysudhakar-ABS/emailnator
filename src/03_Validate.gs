/**
 * Data check. Additive by design: it reads your columns and writes only the
 * Check_* columns at the far right. It never edits, clears, reorders or
 * deletes a cell of source data, and it never removes a row — every problem
 * is reported in place for you to review by eye.
 *
 * Verdicts:
 *   OK     — usable as-is
 *   REVIEW — sendable but worth a human look (role mailbox, blank name,
 *            typo domain, no MX record, odd formatting)
 *   FAIL   — not sendable (missing/blank email, malformed address,
 *            duplicate, suppressed)
 */

function checkData() {
  applySettings_();
  invalidateSchema_();

  var sheet = contactSheet_();
  var schema = getSchema_(true);   // creates State_/Check_ columns if absent

  if (schema.missing.length) {
    ui_().alert(
      'Cannot check this sheet yet.\n\n' +
      'These required fields are not mapped: ' +
      schema.missing.map(function (f) { return INPUT_FIELDS[f].label; }).join(', ') + '\n\n' +
      'Run "Set up mapping" and type the matching header text in column B.'
    );
    return;
  }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) { ui_().alert('No data rows to check.'); return; }

  var width = Math.max(sheet.getLastColumn(), schema.width);
  var data = sheet.getRange(2, 1, lastRow - 1, width).getValues();

  var suppression = loadSuppression_();
  var seenEmail = {};
  var mx = mxLookupSession_();
  var now = new Date();

  var out = {};   // audit field -> column of values
  Object.keys(AUDIT_FIELDS).forEach(function (f) { out[f] = []; });

  var summary = { rows: 0, ok: 0, review: 0, fail: 0, blank: 0, issues: {} };

  for (var i = 0; i < data.length; i++) {
    var row = data[i];
    var rowNum = i + 2;

    if (isEmptyRow_(row)) {                       // untouched spacer rows
      Object.keys(AUDIT_FIELDS).forEach(function (f) { out[f].push(''); });
      continue;
    }

    var status = cellText_(row, schema, 'STATUS');
    if (!VALIDATION.RECHECK_IN_FLIGHT && status && status !== 'Queued') {
      Object.keys(AUDIT_FIELDS).forEach(function (f) {
        out[f].push(existingAudit_(row, schema, f));
      });
      continue;
    }

    var res = checkRow_(row, schema, {
      rowNum: rowNum,
      seenEmail: seenEmail,
      suppression: suppression,
      mx: mx
    });

    summary.rows++;
    if (res.verdict === 'FAIL') summary.fail++;
    else if (res.verdict === 'REVIEW') summary.review++;
    else summary.ok++;
    res.issues.forEach(function (code) {
      summary.issues[code] = (summary.issues[code] || 0) + 1;
    });

    out.CHECK_STATUS.push(res.verdict);
    out.CHECK_ISSUES.push(res.issues.join(', '));
    out.CHECK_DETAIL.push(res.detail.join(' | '));
    out.CHECK_SUGGESTED.push(res.suggested || '');
    out.CHECK_EMAIL_DNS.push(res.dns || '');
    out.CHECK_ORIGINAL.push(existingAudit_(row, schema, 'CHECK_ORIGINAL')); // preserved
    out.CHECK_AT.push(now);
  }

  writeAuditColumns_(sheet, schema, out, 2);
  formatAuditColumns_(sheet, schema, out.CHECK_STATUS.length);
  SpreadsheetApp.flush();

  var issueLines = Object.keys(summary.issues).sort().map(function (k) {
    return '  ' + k + ': ' + summary.issues[k];
  });

  ui_().alert(
    'Data check complete — nothing was changed in your columns.\n\n' +
    'Rows checked: ' + summary.rows + '\n' +
    '  OK: ' + summary.ok + '\n' +
    '  REVIEW: ' + summary.review + '  (still sendable' +
      (CONFIG.SEND_ON_REVIEW ? '' : ' — currently blocked by SEND_ON_REVIEW') + ')\n' +
    '  FAIL: ' + summary.fail + '  (never sent)\n\n' +
    (issueLines.length ? 'Issues found:\n' + issueLines.join('\n') + '\n\n' : '') +
    'Filter the Check_Status column to review. Proposed address fixes are in ' +
    'Check_SuggestedEmail and are NOT applied until you run ' +
    '"Apply suggested email fixes" (which backs the original up first).\n\n' +
    'Syntax and DNS checks cannot prove a mailbox exists. Run survivors ' +
    'through a verifier before a large first send.'
  );
}

/** Checks one row and returns {verdict, issues, detail, suggested, dns}. */
function checkRow_(row, schema, ctx) {
  var issues = [];
  var detail = [];
  var verdict = 'OK';
  var suggested = '';
  var dns = '';

  function raise_(level, code, text) {
    if (code && issues.indexOf(code) === -1) issues.push(code);
    if (text) detail.push(text);
    if (level === 'FAIL') verdict = 'FAIL';
    else if (level === 'REVIEW' && verdict !== 'FAIL') verdict = 'REVIEW';
  }

  // --- required and recommended fields ------------------------
  VALIDATION.REQUIRED.forEach(function (f) {
    if (!schema.col[f]) { raise_('FAIL', ISSUE.MISSING_COLUMN, 'no column for ' + f); return; }
    if (!cellText_(row, schema, f)) {
      raise_('FAIL', ISSUE.BLANK_REQUIRED, labelOf_(f) + ' is blank');
    }
  });

  VALIDATION.RECOMMENDED.forEach(function (f) {
    if (!schema.col[f]) return;
    if (!cellText_(row, schema, f)) {
      raise_('REVIEW', ISSUE.BLANK_RECOMMENDED,
        labelOf_(f) + ' is blank (will fall back to "' + (CONFIG.DEFAULTS[labelOf_(f)] || '') + '")');
    }
  });

  // --- per-field format checks --------------------------------
  Object.keys(INPUT_FIELDS).forEach(function (f) {
    if (!schema.col[f]) return;
    var raw = cell_(row, schema, f);
    var text = raw instanceof Date ? '' : String(raw);
    if (!text.trim()) return;

    if (text !== text.trim() || /[ \t]/.test(text)) {
      raise_('REVIEW', ISSUE.WHITESPACE, labelOf_(f) + ' has stray spaces/tabs');
    }
    if (/Ã|Â|â€/.test(text)) {
      raise_('REVIEW', ISSUE.ENCODING, labelOf_(f) + ' looks mis-encoded — re-import as UTF-8');
    }

    var type = INPUT_FIELDS[f].type;
    if (type === 'phone' && !isPlausiblePhone_(text)) {
      raise_('REVIEW', ISSUE.BAD_FORMAT, labelOf_(f) + ' "' + trunc_(text, 40) + '" is not a usable phone number');
    }
    if (type === 'url' && !isPlausibleUrl_(text)) {
      raise_('REVIEW', ISSUE.BAD_FORMAT, labelOf_(f) + ' "' + trunc_(text, 40) + '" is not a usable URL');
    }
    if (type === 'name') {
      if (text.indexOf('@') > -1) {
        raise_('REVIEW', ISSUE.BAD_FORMAT, labelOf_(f) + ' contains an email address');
      } else if (/\d{3,}/.test(text)) {
        raise_('REVIEW', ISSUE.BAD_FORMAT, labelOf_(f) + ' contains digits — check it is a real name');
      }
    }
  });

  // --- email ---------------------------------------------------
  var rawEmail = cellText_(row, schema, 'EMAIL');
  var email = rawEmail.trim().toLowerCase().replace(/ /g, '');

  if (!email) {
    return { verdict: 'FAIL', issues: issues, detail: detail, suggested: '', dns: '' };
  }

  if (rawEmail !== email) {
    suggested = email;
    raise_('REVIEW', ISSUE.WHITESPACE, 'address needs trimming/lower-casing');
  }

  if (!emailSyntaxValid_(email)) {
    var repaired = repairEmail_(email);
    if (repaired && emailSyntaxValid_(repaired)) {
      suggested = repaired;
      raise_('FAIL', ISSUE.BAD_EMAIL, 'malformed address — suggested "' + repaired + '"');
    } else {
      raise_('FAIL', ISSUE.BAD_EMAIL, 'malformed address "' + trunc_(rawEmail, 60) + '"');
    }
    return { verdict: verdict, issues: issues, detail: detail, suggested: suggested, dns: '' };
  }

  var parts = email.split('@');
  var local = parts[0];
  var domain = parts[1];

  // Suppression list wins over everything else.
  if (ctx.suppression.emails[email] || ctx.suppression.domains[domain]) {
    raise_('FAIL', ISSUE.SUPPRESSED, 'on the suppression list');
    return { verdict: verdict, issues: issues, detail: detail, suggested: suggested, dns: '' };
  }

  if (TYPO_DOMAINS[domain]) {
    suggested = local + '@' + TYPO_DOMAINS[domain];
    raise_(VALIDATION.TYPO_VERDICT, ISSUE.TYPO_DOMAIN, domain + ' → ' + TYPO_DOMAINS[domain]);
    domain = TYPO_DOMAINS[domain];
  }

  if (ROLE_PREFIXES.indexOf(local) > -1 && VALIDATION.ROLE_VERDICT !== 'OK') {
    raise_(VALIDATION.ROLE_VERDICT, ISSUE.ROLE_MAILBOX, 'generic mailbox (' + local + '@) — low reply rate');
  }

  if (DISPOSABLE_DOMAINS.indexOf(domain) > -1) {
    raise_(VALIDATION.DISPOSABLE_VERDICT, ISSUE.DISPOSABLE, 'disposable domain');
  }

  var dupKey = local + '@' + domain;
  if (ctx.seenEmail[dupKey]) {
    raise_(VALIDATION.DUPLICATE_VERDICT, ISSUE.DUPLICATE, 'duplicate of row ' + ctx.seenEmail[dupKey]);
  } else {
    ctx.seenEmail[dupKey] = ctx.rowNum;
  }

  if (VALIDATION.CHECK_MX) {
    dns = ctx.mx.lookup(domain);
    if (dns === 'no-mx') {
      raise_(VALIDATION.MX_VERDICT, ISSUE.NO_MX, domain + ' has no MX record — mail cannot be delivered');
    }
  } else {
    dns = 'off';
  }

  return { verdict: verdict, issues: issues, detail: detail, suggested: suggested, dns: dns };
}

/**
 * Copies Check_SuggestedEmail into the email column, after copying the current
 * value into Check_OriginalEmail. This is the only function that writes to a
 * source column, it runs only when you choose it from the menu, and the old
 * value is always kept.
 */
function applySuggestedFixes() {
  applySettings_();
  invalidateSchema_();
  var sheet = contactSheet_();
  var schema = getSchema_(true);

  var emailCol = schema.col.EMAIL;
  var sugCol = schema.col.CHECK_SUGGESTED;
  var origCol = schema.col.CHECK_ORIGINAL;
  if (!emailCol || !sugCol) { ui_().alert('Run "Check data" first.'); return; }

  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var n = lastRow - 1;
  var emails = sheet.getRange(2, emailCol, n, 1).getValues();
  var sugs = sheet.getRange(2, sugCol, n, 1).getValues();
  var origs = sheet.getRange(2, origCol, n, 1).getValues();

  var changed = 0;
  var preview = [];
  for (var i = 0; i < n; i++) {
    var current = String(emails[i][0] || '').trim();
    var sug = String(sugs[i][0] || '').trim();
    if (!sug || sug.toLowerCase() === current.toLowerCase()) continue;
    if (!emailSyntaxValid_(sug.toLowerCase())) continue;
    if (preview.length < 8) preview.push('  row ' + (i + 2) + ': ' + current + ' → ' + sug);
    changed++;
  }

  if (!changed) { ui_().alert('No suggested fixes to apply.'); return; }

  var resp = ui_().alert(
    'Apply ' + changed + ' suggested address fix(es)?\n\n' +
    preview.join('\n') + (changed > preview.length ? '\n  …' : '') + '\n\n' +
    'The current address is copied to Check_OriginalEmail first, so nothing is lost.',
    ui_().ButtonSet.YES_NO
  );
  if (resp !== ui_().Button.YES) return;

  for (var j = 0; j < n; j++) {
    var cur = String(emails[j][0] || '').trim();
    var s = String(sugs[j][0] || '').trim();
    if (!s || s.toLowerCase() === cur.toLowerCase()) continue;
    if (!emailSyntaxValid_(s.toLowerCase())) continue;
    if (!String(origs[j][0] || '').trim()) origs[j][0] = cur;
    emails[j][0] = s;
  }

  sheet.getRange(2, origCol, n, 1).setValues(origs);
  sheet.getRange(2, emailCol, n, 1).setValues(emails);
  SpreadsheetApp.flush();

  ui_().alert('Applied ' + changed + ' fix(es). Originals are in Check_OriginalEmail.\n\n' +
              'Re-run "Check data" to refresh the verdicts.');
}

/** Restores addresses from Check_OriginalEmail — the undo for the above. */
function revertAppliedFixes() {
  applySettings_();
  invalidateSchema_();
  var sheet = contactSheet_();
  var schema = getSchema_(true);
  var lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  var n = lastRow - 1;
  var emails = sheet.getRange(2, schema.col.EMAIL, n, 1).getValues();
  var origs = sheet.getRange(2, schema.col.CHECK_ORIGINAL, n, 1).getValues();
  var restored = 0;

  for (var i = 0; i < n; i++) {
    var o = String(origs[i][0] || '').trim();
    if (!o) continue;
    emails[i][0] = o;
    origs[i][0] = '';
    restored++;
  }
  if (!restored) { ui_().alert('Nothing to revert.'); return; }

  sheet.getRange(2, schema.col.EMAIL, n, 1).setValues(emails);
  sheet.getRange(2, schema.col.CHECK_ORIGINAL, n, 1).setValues(origs);
  ui_().alert('Reverted ' + restored + ' address(es) to their original values.');
}

// ============================================================
// Send-time gate
// ============================================================

/**
 * Decides whether a row may be emailed. The check columns are advisory for
 * humans and binding for the sender: FAIL never sends, and unchecked rows do
 * not send while REQUIRE_VALIDATION is on.
 */
function rowSendable_(row, schema) {
  var verdict = String(cellText_(row, schema, 'CHECK_STATUS') || '').toUpperCase();

  if (verdict === 'FAIL') return { ok: false, reason: 'check FAIL' };
  if (!verdict) {
    if (CONFIG.REQUIRE_VALIDATION) return { ok: false, reason: 'not checked yet' };
    return { ok: true, reason: '' };
  }
  if (verdict === 'REVIEW' && !CONFIG.SEND_ON_REVIEW) {
    return { ok: false, reason: 'check REVIEW' };
  }
  return { ok: true, reason: '' };
}

// ============================================================
// Suppression list
// ============================================================

function loadSuppression_() {
  var out = { emails: {}, domains: {} };
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SUPPRESSION_SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return out;

  var vals = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  vals.forEach(function (r) {
    var v = String(r[0] || '').trim().toLowerCase();
    if (!v) return;
    if (v.charAt(0) === '@') out.domains[v.slice(1)] = true;
    else if (v.indexOf('@') > -1) out.emails[v] = true;
    else out.domains[v] = true;
  });
  return out;
}

function addToSuppression_(email, reason) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(CONFIG.SUPPRESSION_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SUPPRESSION_SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['Email or @domain', 'Reason', 'AddedAt']])
      .setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  sh.appendRow([String(email || '').toLowerCase(), reason || '', new Date()]);
}

function setupSuppressionSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getSheetByName(CONFIG.SUPPRESSION_SHEET_NAME)) return;
  var sh = ss.insertSheet(CONFIG.SUPPRESSION_SHEET_NAME);
  sh.getRange(1, 1, 1, 3).setValues([['Email or @domain', 'Reason', 'AddedAt']])
    .setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 260);
}

// ============================================================
// MX lookup (DNS over HTTPS, cached)
// ============================================================

function mxLookupSession_() {
  var cache = CacheService.getScriptCache();
  var local = {};
  var budget = VALIDATION.MAX_MX_LOOKUPS_PER_RUN;

  return {
    lookup: function (domain) {
      if (!domain) return 'unknown';
      if (local[domain]) return local[domain];

      var key = 'mx_' + domain;
      var hit = cache.get(key);
      if (hit) { local[domain] = hit; return hit; }
      if (budget <= 0) { local[domain] = 'unknown'; return 'unknown'; }
      budget--;

      var verdict = 'unknown';
      try {
        var resp = UrlFetchApp.fetch(
          'https://dns.google/resolve?name=' + encodeURIComponent(domain) + '&type=MX',
          { muteHttpExceptions: true, followRedirects: true }
        );
        if (resp.getResponseCode() === 200) {
          var body = JSON.parse(resp.getContentText());
          if (body.Status === 0 && body.Answer && body.Answer.length) verdict = 'mx';
          else if (body.Status === 0 || body.Status === 3) verdict = 'no-mx';
        }
      } catch (e) {
        verdict = 'unknown';   // network trouble must never fail a row
      }

      local[domain] = verdict;
      cache.put(key, verdict, 21600);   // 6 hours
      return verdict;
    }
  };
}

// ============================================================
// Field-level validators
// ============================================================

/** Strict-but-practical syntax check. Not full RFC 5322, deliberately. */
function emailSyntaxValid_(e) {
  if (!e || /\s/.test(e)) return false;
  if (e.length > 254) return false;
  var parts = e.split('@');
  if (parts.length !== 2) return false;
  var local = parts[0], domain = parts[1];
  if (!local || !domain) return false;
  if (local.length > 64) return false;
  if (/^[.]|[.]$|[.]{2}/.test(local)) return false;
  if (/^[.-]|[.-]$|[.]{2}/.test(domain)) return false;
  if (domain.indexOf('.') === -1) return false;
  if (domain.split('.').pop().length < 2) return false;
  if (!/^[A-Za-z0-9._%+'-]+$/.test(local)) return false;
  if (!/^[A-Za-z0-9.-]+$/.test(domain)) return false;
  return true;
}

/** Best-effort repair of the mistakes that dominate scraped lists. */
function repairEmail_(raw) {
  var e = String(raw || '').trim().toLowerCase();
  e = e.replace(/^mailto:/, '')
       .replace(/[ \s]+/g, '')
       .replace(/^[<("']+|[>)"',.;]+$/g, '')
       .replace(/\(at\)|\[at\]|\s+at\s+/g, '@')
       .replace(/\(dot\)|\[dot\]|\s+dot\s+/g, '.')
       .replace(/,/g, '.')
       .replace(/\.{2,}/g, '.')
       .replace(/@{2,}/g, '@');

  // "a@b.com;c@d.com" or "a@b.com / c@d.com" — keep the first address only.
  var firstToken = e.split(/[;|/]/)[0];
  if (firstToken.indexOf('@') > -1) e = firstToken;

  var parts = e.split('@');
  if (parts.length === 2 && TYPO_DOMAINS[parts[1]]) e = parts[0] + '@' + TYPO_DOMAINS[parts[1]];
  return e;
}

function isPlausiblePhone_(text) {
  var digits = String(text).replace(/[^0-9]/g, '');
  return digits.length >= 7 && digits.length <= 15;
}

function isPlausibleUrl_(text) {
  var t = String(text).trim().toLowerCase().replace(/^https?:\/\//, '').replace(/^www\./, '');
  if (!t || /\s/.test(t)) return false;
  var host = t.split('/')[0];
  return host.indexOf('.') > 0 && /^[a-z0-9.-]+$/.test(host) && host.split('.').pop().length >= 2;
}

// ============================================================
// Audit column plumbing
// ============================================================

function existingAudit_(row, schema, field) {
  var col = schema.col[field];
  if (!col) return '';
  var v = row[col - 1];
  return v === null || v === undefined ? '' : v;
}

/** Writes each Check_* column in one call, leaving every other column alone. */
function writeAuditColumns_(sheet, schema, out, startRow) {
  Object.keys(AUDIT_FIELDS).forEach(function (f) {
    var col = schema.col[f];
    var vals = out[f];
    if (!col || !vals || !vals.length) return;
    var block = vals.map(function (v) { return [v]; });
    sheet.getRange(startRow, col, block.length, 1).setValues(block);
  });
}

function formatAuditColumns_(sheet, schema, rowCount) {
  if (!rowCount) return;
  var col = schema.col.CHECK_STATUS;
  if (!col) return;

  var range = sheet.getRange(2, col, rowCount, 1);
  range.setHorizontalAlignment('center');

  var rules = sheet.getConditionalFormatRules().filter(function (r) {
    // Drop our own previous rules on this column, keep everything else.
    var ranges = r.getRanges();
    return !ranges.some(function (g) { return g.getColumn() === col; });
  });

  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('FAIL').setBackground('#f4c7c3').setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('REVIEW').setBackground('#fce8b2').setRanges([range]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule()
    .whenTextEqualTo('OK').setBackground('#d9ead3').setRanges([range]).build());

  sheet.setConditionalFormatRules(rules);

  if (schema.col.CHECK_AT) {
    sheet.getRange(2, schema.col.CHECK_AT, rowCount, 1)
         .setNumberFormat('yyyy-mm-dd hh:mm');
  }
}

function labelOf_(field) {
  if (INPUT_FIELDS[field]) return INPUT_FIELDS[field].label;
  if (STATE_FIELDS[field]) return STATE_FIELDS[field].label;
  return field;
}

function isEmptyRow_(row) {
  for (var i = 0; i < row.length; i++) {
    var v = row[i];
    if (v !== '' && v !== null && v !== undefined) return false;
  }
  return true;
}

function trunc_(s, n) {
  s = String(s || '');
  return s.length > n ? s.slice(0, n) + '…' : s;
}
