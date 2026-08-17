/**
 * Test runner: loads the .gs sources into a stubbed Apps Script environment
 * and exercises the pure logic — schema mapping, validation, merge tags,
 * scheduling, settings coercion and the non-destructive write path.
 *
 *   node test/run.js
 */

'use strict';

const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const { makeEnv, FakeSheet } = require('./stubs');

const SRC_DIR = path.join(__dirname, '..', 'src');
const SOURCES = fs.readdirSync(SRC_DIR).filter(f => f.endsWith('.gs')).sort();

function load(options) {
  const env = makeEnv(options);
  const ctx = vm.createContext(env);
  for (const file of SOURCES) {
    vm.runInContext(fs.readFileSync(path.join(SRC_DIR, file), 'utf8'), ctx, { filename: file });
  }
  return env;
}

let passed = 0;
const failures = [];

/** deepStrictEqual across the vm realm boundary (arrays have a foreign prototype). */
function sameJson(actual, expected, msg) {
  assert.strictEqual(JSON.stringify(actual), JSON.stringify(expected), msg);
}

function test(name, fn) {
  try {
    fn();
    passed++;
    console.log('  ok  ' + name);
  } catch (err) {
    failures.push({ name, err });
    console.log('FAIL  ' + name + '\n      ' + (err && err.message));
  }
}

// ---------------------------------------------------------------
// header normalisation + mapping
// ---------------------------------------------------------------

test('normalizeHeader_ ignores case, spaces and punctuation', () => {
  const env = load();
  assert.strictEqual(env.normalizeHeader_('E-Mail Address'), 'emailaddress');
  assert.strictEqual(env.normalizeHeader_('  first_name '), 'firstname');
  assert.strictEqual(env.normalizeHeader_('Company Name'), 'companyname');
});

test('schema resolves fields from arbitrary headers', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [
    ['E-Mail Address', 'Contact Name', 'Organisation', 'Deal Size'],
    ['a@b.com', 'Asha', 'Acme', 1000]
  ]);
  env._test.ss.addSheet(sheet);

  const schema = env.buildSchema_(sheet, false);
  assert.strictEqual(schema.col.EMAIL, 1);
  assert.strictEqual(schema.col.FIRSTNAME, 2);
  assert.strictEqual(schema.col.COMPANY, 3);
  sameJson(schema.missing, []);
  // Unmapped user column is still exposed as a merge tag.
  assert.ok(schema.dataColumns.some(d => d.header === 'Deal Size'));
});

test('Mapping sheet overrides alias detection', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [
    ['Email', 'Primary Contact Email', 'Name'],
    ['old@b.com', 'new@b.com', 'Asha']
  ]);
  env._test.ss.addSheet(sheet);
  env._test.ss.addSheet(new FakeSheet('Mapping', [
    ['Field', 'Header'],
    ['EMAIL', 'Primary Contact Email']
  ]));

  const schema = env.buildSchema_(sheet, false);
  assert.strictEqual(schema.col.EMAIL, 2, 'override should win over the alias match');
  assert.strictEqual(schema.source.EMAIL, 'mapping');
});

test('required field left unmapped is reported, not guessed', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [['Person', 'Notes About Them'], ['Asha', 'x']]);
  env._test.ss.addSheet(sheet);
  const schema = env.buildSchema_(sheet, false);
  sameJson(schema.missing, ['EMAIL']);
});

test('listUserHeaders_ excludes Status and Check_* columns', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [
    ['Work Email', 'Org', 'Status', 'Check_Status', 'Deal Size'],
    ['a@b.com', 'Acme', '', '', 10]
  ]);
  env._test.ss.addSheet(sheet);
  sameJson(env.listUserHeaders_(sheet), ['Work Email', 'Org', 'Deal Size']);
});

test('setupMappingSheet writes a header catalog and dropdown list', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [
    ['Work Email', 'Contact Name', 'Organisation', 'Region'],
    ['a@b.com', 'Asha', 'Acme', 'West']
  ]);
  env._test.ss.addSheet(sheet);
  env.setupMappingSheet();

  const map = env._test.ss.getSheetByName('Mapping');
  assert.ok(map, 'Mapping sheet created');
  assert.strictEqual(map._get(1, 1), 'Field');
  assert.strictEqual(map._get(2, 1), 'EMAIL');
  assert.strictEqual(map._get(2, 2), 'Work Email');
  assert.strictEqual(map._get(1, 7), 'Available headers on "Contacts"');
  assert.strictEqual(map._get(2, 7), 'Work Email');
  assert.ok(String(map._get(2, 8)).includes('EMAIL'));
  assert.ok(map._validations && map._validations.length > 0, 'dropdown installed on column B');
  assert.ok(map._validations[0].rule._list.includes('Region'));
});

test('useActiveSheetAsDataSource rebinds SHEET_NAME and remaps headers', () => {
  const env = load();
  const oldSheet = new FakeSheet('Contacts', [
    ['Email', 'FirstName'],
    ['old@b.com', 'Old']
  ]);
  const newSheet = new FakeSheet('Q3 Leads', [
    ['Primary Email', 'Person', 'Firm'],
    ['new@b.com', 'Asha', 'Acme']
  ]);
  env._test.ss.addSheet(oldSheet);
  env._test.ss.addSheet(newSheet);
  env._test.ss.setActiveSheet(newSheet);

  env.useActiveSheetAsDataSource();

  assert.strictEqual(env.CONFIG.SHEET_NAME, 'Q3 Leads');
  const settings = env._test.ss.getSheetByName('Settings');
  assert.ok(settings, 'Settings sheet created so the rebinding persists');
  const settingsSnap = settings.snapshot();
  const sheetNameRow = settingsSnap.find(r => r[0] === 'SHEET_NAME');
  assert.ok(sheetNameRow, 'SHEET_NAME row present');
  assert.strictEqual(sheetNameRow[1], 'Q3 Leads');

  const schema = env.getSchema_(false);
  assert.strictEqual(schema.col.EMAIL, 1);
  assert.strictEqual(schema.headers[0], 'Primary Email');
  assert.strictEqual(schema.col.FIRSTNAME, 2);
  assert.strictEqual(schema.col.COMPANY, 3);
  assert.ok(schema.col.CHECK_STATUS > 3, 'audit columns appended on the new sheet');
  assert.strictEqual(newSheet._get(2, 1), 'new@b.com', 'source data untouched');
});

test('useActiveSheetAsDataSource refuses control sheets', () => {
  const env = load();
  const contacts = new FakeSheet('Contacts', [['Email'], ['a@b.com']]);
  const mapping = new FakeSheet('Mapping', [['Field'], ['EMAIL']]);
  env._test.ss.addSheet(contacts);
  env._test.ss.addSheet(mapping);
  env._test.ss.setActiveSheet(mapping);
  env.useActiveSheetAsDataSource();
  assert.strictEqual(env.CONFIG.SHEET_NAME, 'Contacts', 'SHEET_NAME left alone');
  assert.ok(env._test.uiCalls.some(m => /control sheet/i.test(m)));
});

test('state and audit columns are appended without moving user data', () => {
  const env = load();
  const sheet = new FakeSheet('Contacts', [
    ['Email', 'Contact Name', 'Organisation'],
    ['a@b.com', 'Asha', 'Acme']
  ]);
  env._test.ss.addSheet(sheet);
  const before = sheet.snapshot();

  const schema = env.buildSchema_(sheet, true);
  const after = sheet.snapshot();

  sameJson(after[1].slice(0, 3), before[1].slice(0, 3), 'data row must be untouched');
  sameJson(after[0].slice(0, 3), before[0].slice(0, 3), 'headers must be untouched');
  assert.ok(schema.col.STATUS > 3 && schema.col.CHECK_STATUS > 3);
  assert.strictEqual(sheet._get(1, schema.col.CHECK_STATUS), 'Check_Status');
});

// ---------------------------------------------------------------
// validation
// ---------------------------------------------------------------

function contactsEnv(rows, options) {
  const env = load(options);
  const sheet = new FakeSheet('Contacts', rows);
  env._test.ss.addSheet(sheet);
  return { env, sheet };
}

test('checkData flags every class of problem and changes no source cell', () => {
  const rows = [
    ['Email', 'FirstName', 'Company'],
    ['good@example.com', 'Asha', 'Acme'],          // OK
    ['', 'NoEmail', 'Acme'],                        // FAIL blank
    ['not-an-email', 'Bad', 'Acme'],                // FAIL malformed
    ['someone@gmial.com', 'Typo', 'Acme'],          // REVIEW typo
    ['info@example.com', 'Role', 'Acme'],           // REVIEW role mailbox
    ['good@example.com', 'Dupe', 'Acme'],           // FAIL duplicate
    ['  Mixed@Example.com ', '', 'Acme'],           // REVIEW whitespace + blank name
    ['user@nomx.example', 'NoMx', 'Acme']           // REVIEW no MX
  ];
  const { env, sheet } = contactsEnv(rows);
  const sourceBefore = sheet.snapshot().map(r => r.slice(0, 3));

  env.checkData();

  const schema = env.getSchema_(false);
  const sourceAfter = sheet.snapshot().map(r => r.slice(0, 3));
  sameJson(sourceAfter, sourceBefore, 'source columns must be byte-identical');

  const verdict = (rowNum) => sheet._get(rowNum, schema.col.CHECK_STATUS);
  const issues = (rowNum) => String(sheet._get(rowNum, schema.col.CHECK_ISSUES));

  assert.strictEqual(verdict(2), 'OK');
  assert.strictEqual(verdict(3), 'FAIL');
  assert.ok(issues(3).includes('BLANK_REQUIRED'));
  assert.strictEqual(verdict(4), 'FAIL');
  assert.ok(issues(4).includes('BAD_EMAIL'));
  assert.strictEqual(verdict(5), 'REVIEW');
  assert.ok(issues(5).includes('TYPO_DOMAIN'));
  assert.strictEqual(sheet._get(5, schema.col.CHECK_SUGGESTED), 'someone@gmail.com');
  assert.strictEqual(verdict(6), 'REVIEW');
  assert.ok(issues(6).includes('ROLE_MAILBOX'));
  assert.strictEqual(verdict(7), 'FAIL');
  assert.ok(issues(7).includes('DUPLICATE'));
  assert.ok(issues(8).includes('WHITESPACE') && issues(8).includes('BLANK_RECOMMENDED'));
  assert.strictEqual(sheet._get(8, schema.col.CHECK_SUGGESTED), 'mixed@example.com');
  assert.strictEqual(verdict(9), 'REVIEW');
  assert.ok(issues(9).includes('NO_MX'));
  assert.strictEqual(sheet._get(9, schema.col.CHECK_EMAIL_DNS), 'no-mx');
});

test('checkData never deletes or reorders rows', () => {
  const rows = [
    ['Email', 'FirstName'],
    ['a@example.com', 'A'],
    ['', ''],
    ['bad', 'B'],
    ['c@example.com', 'C']
  ];
  const { env, sheet } = contactsEnv(rows);
  env.checkData();
  assert.strictEqual(sheet.getLastRow(), 5);
  assert.strictEqual(sheet._get(5, 1), 'c@example.com');
  const schema = env.getSchema_(false);
  assert.strictEqual(sheet._get(3, schema.col.CHECK_STATUS), '', 'blank spacer row stays blank');
});

test('suppression list forces FAIL', () => {
  const { env, sheet } = contactsEnv([
    ['Email', 'FirstName'],
    ['blocked@example.com', 'A'],
    ['anyone@blockeddomain.com', 'B']
  ]);
  env._test.ss.addSheet(new FakeSheet('Suppression', [
    ['Email or @domain', 'Reason'],
    ['blocked@example.com', 'unsubscribed'],
    ['@blockeddomain.com', 'competitor']
  ]));

  env.checkData();
  const schema = env.getSchema_(false);
  assert.strictEqual(sheet._get(2, schema.col.CHECK_STATUS), 'FAIL');
  assert.strictEqual(sheet._get(3, schema.col.CHECK_STATUS), 'FAIL');
  assert.ok(String(sheet._get(2, schema.col.CHECK_ISSUES)).includes('SUPPRESSED'));
});

test('MX lookups are cached per domain', () => {
  const { env } = contactsEnv([
    ['Email'],
    ['a@example.com'],
    ['b@example.com'],
    ['c@example.com']
  ]);
  env.checkData();
  assert.strictEqual(env._test.fetched.length, 1, 'one HTTP call for three addresses on one domain');
});

test('email syntax validator accepts real addresses and rejects junk', () => {
  const env = load();
  ['a@b.co', "o'brien@firm.co.uk", 'first.last+tag@sub.domain.com'].forEach(e =>
    assert.ok(env.emailSyntaxValid_(e), 'should accept ' + e));
  ['', 'a@b', 'a b@c.com', '@b.com', 'a@.com', 'a@b..com', 'a..b@c.com', 'a@b.c'].forEach(e =>
    assert.ok(!env.emailSyntaxValid_(e), 'should reject ' + JSON.stringify(e)));
});

test('repairEmail_ fixes the common scrape damage', () => {
  const env = load();
  assert.strictEqual(env.repairEmail_('mailto:Asha@Acme.com'), 'asha@acme.com');
  assert.strictEqual(env.repairEmail_('asha(at)acme(dot)com'), 'asha@acme.com');
  assert.strictEqual(env.repairEmail_('<asha@acme.com>'), 'asha@acme.com');
  assert.strictEqual(env.repairEmail_('asha@acme.com; ops@acme.com'), 'asha@acme.com');
  assert.strictEqual(env.repairEmail_('asha@gmial.com'), 'asha@gmail.com');
});

// ---------------------------------------------------------------
// send-time gate
// ---------------------------------------------------------------

test('rowSendable_ blocks FAIL and unchecked rows', () => {
  const { env, sheet } = contactsEnv([['Email'], ['a@example.com']]);
  const schema = env.getSchema_(true);
  const row = sheet.getRange(2, 1, 1, schema.width).getValues()[0];

  env.CONFIG.REQUIRE_VALIDATION = true;
  assert.strictEqual(env.rowSendable_(row, schema).ok, false, 'unchecked blocked');

  env.CONFIG.REQUIRE_VALIDATION = false;
  assert.strictEqual(env.rowSendable_(row, schema).ok, true, 'unchecked allowed when not required');

  row[schema.col.CHECK_STATUS - 1] = 'FAIL';
  assert.strictEqual(env.rowSendable_(row, schema).ok, false);

  row[schema.col.CHECK_STATUS - 1] = 'REVIEW';
  env.CONFIG.SEND_ON_REVIEW = true;
  assert.strictEqual(env.rowSendable_(row, schema).ok, true);
  env.CONFIG.SEND_ON_REVIEW = false;
  assert.strictEqual(env.rowSendable_(row, schema).ok, false);

  row[schema.col.CHECK_STATUS - 1] = 'OK';
  assert.strictEqual(env.rowSendable_(row, schema).ok, true);
});

// ---------------------------------------------------------------
// merge tags
// ---------------------------------------------------------------

test('merge tags resolve by header, alias, default and inline fallback', () => {
  const { env, sheet } = contactsEnv([
    ['E-Mail Address', 'Contact Name', 'Organisation', 'Deal Size'],
    ['a@b.com', 'Asha', 'Acme', 1000]
  ]);
  const schema = env.getSchema_(true);
  const data = sheet.getRange(1, 1, 2, schema.width).getValues();
  const obj = env.rowToMergeObject_(data[1], schema);

  const missing = [];
  assert.strictEqual(env.fill_('Hi {{FirstName}} at {{Company}}', obj, missing), 'Hi Asha at Acme');
  assert.strictEqual(env.fill_('Header tag: {{Contact Name}}', obj, missing), 'Header tag: Asha');
  assert.strictEqual(env.fill_('Loose: {{contact_name}}', obj, missing), 'Loose: Asha');
  assert.strictEqual(env.fill_('Extra column: {{Deal Size}}', obj, missing), 'Extra column: 1000');
  sameJson(missing, []);

  assert.strictEqual(env.fill_('{{Nope|hello}}', obj, missing), 'hello');
  sameJson(missing, [], 'inline fallback is not a missing tag');

  assert.strictEqual(env.fill_('{{Nope}}', obj, missing), '');
  sameJson(missing, ['Nope']);
});

test('blank mapped field falls back to CONFIG.DEFAULTS', () => {
  const { env, sheet } = contactsEnv([
    ['Email', 'FirstName', 'Company'],
    ['a@b.com', '', '']
  ]);
  const schema = env.getSchema_(true);
  const data = sheet.getRange(1, 1, 2, schema.width).getValues();
  const obj = env.rowToMergeObject_(data[1], schema);
  const missing = [];
  assert.strictEqual(env.fill_('Hi {{FirstName}}, hope {{Company}} is well', obj, missing),
    'Hi there, hope your team is well');
  sameJson(missing, []);
});

// ---------------------------------------------------------------
// non-destructive writes
// ---------------------------------------------------------------

test('writeFields_ groups adjacent columns and skips columns it does not own', () => {
  const { env, sheet } = contactsEnv([
    ['Email', 'FirstName'],
    ['a@b.com', 'Asha']
  ]);
  const schema = env.getSchema_(true);
  sheet.writes.length = 0;

  env.writeFields_(sheet, 2, schema, {
    STATUS: 'Sent', STEP: 1, LAST_SENT: new Date(), NOTES: 'x'
  });

  // Status/Step/LastSentAt are adjacent -> one write; Notes is separate.
  assert.strictEqual(sheet.writes.length, 2);
  assert.strictEqual(sheet._get(2, 1), 'a@b.com', 'user data untouched');
  assert.strictEqual(sheet._get(2, schema.col.STATUS), 'Sent');
  assert.strictEqual(sheet._get(2, schema.col.STEP), 1);
});

test('applySuggestedFixes preserves the original address', () => {
  const { env, sheet } = contactsEnv([
    ['Email', 'FirstName'],
    ['asha@gmial.com', 'Asha']
  ], { answer: 'YES' });

  env.checkData();
  env.applySuggestedFixes();

  const schema = env.getSchema_(false);
  assert.strictEqual(sheet._get(2, schema.col.EMAIL), 'asha@gmail.com');
  assert.strictEqual(sheet._get(2, schema.col.CHECK_ORIGINAL), 'asha@gmial.com');

  env.revertAppliedFixes();
  assert.strictEqual(sheet._get(2, schema.col.EMAIL), 'asha@gmial.com');
});

test('a declined confirmation applies nothing', () => {
  const { env, sheet } = contactsEnv([
    ['Email', 'FirstName'],
    ['asha@gmial.com', 'Asha']
  ], { answer: 'NO' });

  env.checkData();
  env.applySuggestedFixes();
  const schema = env.getSchema_(false);
  assert.strictEqual(sheet._get(2, schema.col.EMAIL), 'asha@gmial.com');
});

// ---------------------------------------------------------------
// settings + scheduling
// ---------------------------------------------------------------

test('Settings sheet coerces values by target type', () => {
  const env = load();
  env._test.ss.addSheet(new FakeSheet('Settings', [
    ['Setting', 'Value'],
    ['BATCH_SIZE', '9'],
    ['SEND_DAYS', '1,2,3'],
    ['WARMUP', '[[2,5],[9999,60]]'],
    ['STRICT_MERGE', 'FALSE'],
    ['FROM_NAME', 'Ops Team'],
    ['NOT_A_REAL_KEY', 'x']
  ]));

  env.applySettings_();
  assert.strictEqual(env.CONFIG.BATCH_SIZE, 9);
  sameJson(env.CONFIG.SEND_DAYS, [1, 2, 3]);
  sameJson(env.CONFIG.WARMUP, [[2, 5], [9999, 60]]);
  assert.strictEqual(env.CONFIG.STRICT_MERGE, false);
  assert.strictEqual(env.CONFIG.FROM_NAME, 'Ops Team');
  sameJson(env.SETTINGS_UNKNOWN_KEYS, ['NOT_A_REAL_KEY']);
});

test('warm-up cap follows days elapsed', () => {
  const env = load();
  const props = env.PropertiesService.getScriptProperties();
  const today = env.Utilities.formatDate(new Date(), env.CONFIG.TIMEZONE, 'yyyy-MM-dd');
  props.setProperty(env.PROP_START_DATE, today);
  assert.strictEqual(env.dailyCap_(), 10);

  const shift = (days) => {
    const d = new Date(Date.now() - days * 86400000);
    props.setProperty(env.PROP_START_DATE, env.Utilities.formatDate(d, env.CONFIG.TIMEZONE, 'yyyy-MM-dd'));
  };
  shift(5);  assert.strictEqual(env.dailyCap_(), 20);
  shift(12); assert.strictEqual(env.dailyCap_(), 30);
  shift(60); assert.strictEqual(env.dailyCap_(), 50);
});

test('addBusinessDays_ skips non-sending days and lands in the window', () => {
  const env = load();
  // Fri 2026-08-14 12:00 IST + 4 working days (Sun excluded) -> Wed 2026-08-19 10:00 IST
  const from = env.Utilities.parseDate('2026-08-14 12:00', env.CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
  const due = env.addBusinessDays_(from, 4);
  assert.strictEqual(env.Utilities.formatDate(due, env.CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm'), '2026-08-19 10:00');

  env.CONFIG.SEND_DAYS = [1, 2, 3, 4, 5];    // Mon-Fri only
  const due2 = env.addBusinessDays_(from, 1);
  assert.strictEqual(env.Utilities.formatDate(due2, env.CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm'), '2026-08-17 10:00');
});

test('sending window respects days and hours in the configured timezone', () => {
  const env = load();
  const at = (s) => env.Utilities.parseDate(s, env.CONFIG.TIMEZONE, 'yyyy-MM-dd HH:mm');
  const orig = Date;
  const withNow = (d, fn) => {
    env.Date = class extends orig { constructor(...a) { return a.length ? new orig(...a) : new orig(d); } };
    env.Date.now = () => d.getTime();
    try { return fn(); } finally { env.Date = orig; }
  };
  assert.strictEqual(withNow(at('2026-08-17 11:00'), () => env.inSendingWindow_()), true, 'Mon 11:00');
  assert.strictEqual(withNow(at('2026-08-17 09:30'), () => env.inSendingWindow_()), false, 'too early');
  assert.strictEqual(withNow(at('2026-08-17 18:10'), () => env.inSendingWindow_()), false, 'too late');
  assert.strictEqual(withNow(at('2026-08-16 11:00'), () => env.inSendingWindow_()), false, 'Sunday');
});

// ---------------------------------------------------------------
// MIME
// ---------------------------------------------------------------

test('buildRaw_ threads a reply and nests inline images correctly', () => {
  const env = load();
  const blob = {
    getName: () => 'logo.png',
    getContentType: () => 'image/png',
    getBytes: () => Buffer.from('png')
  };
  const raw = env.buildRaw_({
    fromName: 'Sanjay | StealthGear',
    from: 'sender@example.com',
    to: 'a@b.com',
    replyTo: 'info@example.com',
    subject: 'Re: Hello',
    text: 'plain',
    html: '<p>rich</p>',
    inReplyTo: '<abc@mail.gmail.com>',
    references: '<abc@mail.gmail.com>',
    inlineImages: { logo: blob },
    attachments: [blob]
  });

  assert.ok(raw.includes('In-Reply-To: <abc@mail.gmail.com>'));
  assert.ok(raw.includes('References: <abc@mail.gmail.com>'));
  assert.ok(raw.includes('Content-Type: multipart/mixed'));
  assert.ok(raw.includes('multipart/related'));
  assert.ok(raw.includes('Content-ID: <logo>'));
  assert.ok(raw.includes('Content-Disposition: attachment; filename="logo.png"'));
  assert.ok(raw.includes('Reply-To: info@example.com'));
});

test('encodeHeader_ base64-encodes non-ASCII display names', () => {
  const env = load();
  assert.strictEqual(env.encodeHeader_('Sanjay'), 'Sanjay');
  assert.ok(env.encodeHeader_('Sanjay — StealthGear').startsWith('=?UTF-8?B?'));
});

// ---------------------------------------------------------------

console.log('\n' + passed + ' passed, ' + failures.length + ' failed');
if (failures.length) {
  failures.forEach(f => console.log('\n--- ' + f.name + '\n' + (f.err && f.err.stack)));
  process.exit(1);
}
