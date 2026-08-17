/**
 * StealthGear Outreach Engine — configuration.
 *
 * Everything editable lives in this file. Two other places can override it at
 * runtime, both optional:
 *
 *   1. The "Settings" sheet  — key/value rows, edited by non-developers.
 *   2. The "Mapping" sheet   — maps YOUR spreadsheet's headers onto the
 *                              logical fields the script needs.
 *
 * Nothing below is addressed by column number. Columns are resolved by header
 * text at runtime (see 02_Schema.gs), so the same script runs against any
 * dataset as long as the mapping resolves.
 */

// ============================================================
// CONFIG — safe to edit. Anything here can also be overridden
// per-spreadsheet from the Settings sheet.
// ============================================================

var CONFIG = {
  // --- Sheets -------------------------------------------------
  SHEET_NAME: 'Contacts',
  LOG_SHEET_NAME: 'Log',
  SETTINGS_SHEET_NAME: 'Settings',
  MAPPING_SHEET_NAME: 'Mapping',
  SUPPRESSION_SHEET_NAME: 'Suppression',

  // --- Identity -----------------------------------------------
  FROM_NAME: 'Sanjay | StealthGear',
  REPLY_TO: 'info@stealthgear.in',
  // Blank = send from the account's primary address. To use an alias, put it
  // here AND verify it first in Gmail → Settings → Accounts → Send mail as.
  SEND_AS: '',

  // --- Templates ----------------------------------------------
  // Gmail draft subjects used as template IDs. One entry per step.
  TEMPLATES: ['SG-1', 'SG-2', 'SG-3'],
  // Real subject lines. Steps 2+ reply on the same thread, so leave them
  // blank to inherit "Re: <step 1 subject>".
  SUBJECTS: ['Corporate gifting for {{Company}}', '', ''],
  // Working days to wait before each step. Index 0 is the first email.
  FOLLOWUP_DELAY_DAYS: [0, 4, 6],

  // --- Throttling ---------------------------------------------
  BATCH_SIZE: 4,             // max sends per trigger run
  MIN_GAP_SECONDS: 25,       // random pause between sends inside a batch
  MAX_GAP_SECONDS: 80,
  MAX_RUN_SECONDS: 280,      // bail out before Apps Script's 6-minute cap
  QUOTA_FLOOR: 5,            // stop when Gmail's remaining quota drops below this

  // Warm-up ramp: [days since first send, daily cap]. First match wins.
  WARMUP: [[3, 10], [7, 20], [14, 30], [21, 40], [9999, 50]],

  // --- Sending window (0 = Sunday … 6 = Saturday) --------------
  SEND_DAYS: [1, 2, 3, 4, 5, 6],
  SEND_START_HOUR: 10,
  SEND_END_HOUR: 17,         // last hour in which a send may START
  TIMEZONE: 'Asia/Kolkata',

  // --- Merge behaviour ----------------------------------------
  // Fallbacks for blank merge fields, keyed by logical field or header text.
  DEFAULTS: { 'FirstName': 'there', 'Company': 'your team' },
  // true  = a merge tag with no matching column and no default aborts the send
  // false = it renders as an empty string
  STRICT_MERGE: true,

  // --- Gating on validation results ----------------------------
  REQUIRE_VALIDATION: true,  // never send to a row that has not been checked
  SEND_ON_REVIEW: true,      // REVIEW rows are soft warnings — still sendable
  // FAIL rows are never sent, regardless of these switches.

  // --- Replies -------------------------------------------------
  UNSUB_KEYWORDS: [
    'unsubscribe', 'remove me', 'not interested', 'opt out', 'opt-out',
    'do not email', 'stop emailing', 'take me off'
  ],
  BOUNCE_SENDERS: ['mailer-daemon', 'postmaster', 'mail delivery subsystem'],
  AUTOREPLY_HINTS: [
    'out of office', 'ooo:', 'automatic reply', 'auto-reply', 'autoreply',
    'on leave', 'annual leave', 'currently away'
  ],

  TEST_RECIPIENT: 'info@stealthgear.in'
};

// ============================================================
// FIELD MAP — logical field -> candidate header names
// ============================================================

/**
 * INPUT_FIELDS are the columns that come from YOUR data. Headers are matched
 * case/space/punctuation-insensitively against these aliases; the first match
 * in the sheet wins. Add aliases freely, or override per-spreadsheet from the
 * Mapping sheet ("Set up mapping sheet" in the menu).
 *
 *   required : the row cannot be used at all without it
 *   type     : drives validation (see 03_Validate.gs)
 */
var INPUT_FIELDS = {
  EMAIL: {
    label: 'Email',
    aliases: ['email', 'email address', 'e-mail', 'emailid', 'mail',
              'work email', 'business email', 'primary email', 'contact email'],
    required: true,
    type: 'email'
  },
  FIRSTNAME: {
    label: 'FirstName',
    aliases: ['firstname', 'first name', 'fname', 'given name', 'name',
              'contact name', 'full name', 'person'],
    required: false,
    type: 'name'
  },
  COMPANY: {
    label: 'Company',
    aliases: ['company', 'company name', 'organisation', 'organization',
              'org', 'account', 'business', 'firm'],
    required: false,
    type: 'text'
  },
  // Optional extras — mapped when present, ignored when absent.
  LASTNAME:  { label: 'LastName',  aliases: ['lastname', 'last name', 'surname', 'family name'], required: false, type: 'name' },
  TITLE:     { label: 'Title',     aliases: ['title', 'job title', 'designation', 'role', 'position'], required: false, type: 'text' },
  PHONE:     { label: 'Phone',     aliases: ['phone', 'mobile', 'contact number', 'phone number', 'telephone'], required: false, type: 'phone' },
  WEBSITE:   { label: 'Website',   aliases: ['website', 'url', 'site', 'domain', 'web'], required: false, type: 'url' },
  CITY:      { label: 'City',      aliases: ['city', 'location', 'town'], required: false, type: 'text' },
  SEGMENT:   { label: 'Segment',   aliases: ['segment', 'category', 'industry', 'vertical', 'list'], required: false, type: 'text' }
};

/**
 * STATE_FIELDS are owned by the script. If the columns are missing they are
 * appended to the right of your data — your own columns are never moved,
 * renamed or overwritten.
 */
var STATE_FIELDS = {
  STATUS:     { label: 'Status',     aliases: ['status', 'send status'] },
  STEP:       { label: 'Step',       aliases: ['step', 'sequence step'] },
  LAST_SENT:  { label: 'LastSentAt', aliases: ['lastsentat', 'last sent', 'last sent at'] },
  NEXT_DUE:   { label: 'NextDueAt',  aliases: ['nextdueat', 'next due', 'next due at'] },
  THREAD_ID:  { label: 'ThreadId',   aliases: ['threadid', 'thread id'] },
  MESSAGE_ID: { label: 'MessageId',  aliases: ['messageid', 'message id'] },
  REPLIED:    { label: 'Replied',    aliases: ['replied'] },
  NOTES:      { label: 'Notes',      aliases: ['notes', 'note'] }
};

/**
 * AUDIT_FIELDS hold the results of "Check data". They are always appended at
 * the far right so the check is purely additive — it never edits, clears or
 * reorders a single cell of your source data.
 */
var AUDIT_FIELDS = {
  CHECK_STATUS:    { label: 'Check_Status' },     // OK | REVIEW | FAIL
  CHECK_ISSUES:    { label: 'Check_Issues' },     // machine-readable codes
  CHECK_DETAIL:    { label: 'Check_Detail' },     // human-readable explanation
  CHECK_SUGGESTED: { label: 'Check_SuggestedEmail' }, // proposed fix, NOT applied
  CHECK_EMAIL_DNS: { label: 'Check_DomainDNS' },  // mx | no-mx | unknown | off
  CHECK_ORIGINAL:  { label: 'Check_OriginalEmail' }, // backup, filled only on apply
  CHECK_AT:        { label: 'Check_At' }
};

// Statuses that mean "leave this row alone".
var TERMINAL_STATUSES = ['Replied', 'Unsubscribed', 'Done', 'Bounced', 'Suppressed'];

var PROP_START_DATE = 'SG_FIRST_SEND_DATE';
var PROP_DAILY_PREFIX = 'SG_SENT_';
var PROP_MAPPING_OVERRIDE = 'SG_MAPPING_OVERRIDE';

// ============================================================
// VALIDATION — rules for "Check data"
// ============================================================

var VALIDATION = {
  // Logical fields that must be present as columns AND non-blank per row.
  // EMAIL is always required; add e.g. 'FIRSTNAME' to make personalisation
  // mandatory. Blank values in these fields make the row FAIL.
  REQUIRED: ['EMAIL'],

  // Fields that should be filled but do not block a send. Blank => REVIEW.
  RECOMMENDED: ['FIRSTNAME', 'COMPANY'],

  // Verdict applied to the 2nd+ occurrence of the same address.
  DUPLICATE_VERDICT: 'FAIL',

  // Role mailboxes (info@, sales@…): 'REVIEW' flags them, 'FAIL' blocks them,
  // 'OK' ignores them.
  ROLE_VERDICT: 'REVIEW',

  // Known typo domains: suggestion is written to Check_SuggestedEmail and the
  // row is flagged. It is applied only when you run "Apply suggested fixes".
  TYPO_VERDICT: 'REVIEW',

  // Look up MX records for each domain over DNS-over-HTTPS. Slower (one HTTP
  // call per unique domain, cached for 6 hours) but catches dead domains.
  CHECK_MX: true,
  MX_VERDICT: 'REVIEW',        // verdict when a domain has no MX record
  MX_TIMEOUT_MS: 5000,
  MAX_MX_LOOKUPS_PER_RUN: 400, // stay well inside the UrlFetch daily quota

  // Free/disposable domains are usually noise on a B2B list.
  DISPOSABLE_VERDICT: 'REVIEW',

  // Rows already sent to are re-checked but never re-flagged as duplicates of
  // themselves; set false to skip in-flight rows entirely.
  RECHECK_IN_FLIGHT: true
};

var ROLE_PREFIXES = [
  'info', 'sales', 'support', 'admin', 'contact', 'hello', 'help',
  'office', 'enquiry', 'enquiries', 'inquiry', 'careers', 'hr', 'jobs',
  'marketing', 'noreply', 'no-reply', 'donotreply', 'webmaster', 'postmaster',
  'billing', 'accounts', 'team', 'mail', 'service', 'feedback'
];

var TYPO_DOMAINS = {
  'gmail.co': 'gmail.com', 'gmail.con': 'gmail.com', 'gmial.com': 'gmail.com',
  'gmai.com': 'gmail.com', 'gmail.cm': 'gmail.com', 'gmail.comm': 'gmail.com',
  'gnail.com': 'gmail.com', 'gamil.com': 'gmail.com', 'gmaill.com': 'gmail.com',
  'googlemail.co': 'gmail.com',
  'yahoo.co': 'yahoo.com', 'yaho.com': 'yahoo.com', 'yahooo.com': 'yahoo.com',
  'yahoo.cm': 'yahoo.com', 'yahoo.comm': 'yahoo.com',
  'hotmail.co': 'hotmail.com', 'hotmal.com': 'hotmail.com',
  'hotmial.com': 'hotmail.com', 'hotmail.cm': 'hotmail.com',
  'outlook.co': 'outlook.com', 'outlok.com': 'outlook.com', 'outllok.com': 'outlook.com',
  'rediffmail.co': 'rediffmail.com', 'rediff.co': 'rediffmail.com',
  'hotmail.co.in': 'hotmail.com'
};

var DISPOSABLE_DOMAINS = [
  'mailinator.com', 'guerrillamail.com', 'guerrillamail.info', '10minutemail.com',
  'tempmail.com', 'temp-mail.org', 'throwawaymail.com', 'yopmail.com',
  'trashmail.com', 'sharklasers.com', 'getnada.com', 'dispostable.com',
  'fakeinbox.com', 'maildrop.cc', 'mohmal.com', 'emailondeck.com'
];

// Issue codes written to Check_Issues. Kept short so the column stays filterable.
var ISSUE = {
  MISSING_COLUMN: 'MISSING_COLUMN',
  BLANK_REQUIRED: 'BLANK_REQUIRED',
  BLANK_RECOMMENDED: 'BLANK_RECOMMENDED',
  BAD_EMAIL: 'BAD_EMAIL',
  TYPO_DOMAIN: 'TYPO_DOMAIN',
  ROLE_MAILBOX: 'ROLE_MAILBOX',
  DISPOSABLE: 'DISPOSABLE',
  NO_MX: 'NO_MX',
  DUPLICATE: 'DUPLICATE',
  SUPPRESSED: 'SUPPRESSED',
  BAD_FORMAT: 'BAD_FORMAT',
  WHITESPACE: 'WHITESPACE',
  ENCODING: 'ENCODING'
};
