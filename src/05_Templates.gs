/**
 * Templates, merge tags and the actual Gmail send.
 *
 * Step 1 opens a new thread with GmailApp. Steps 2+ reply inside that thread:
 * via the Gmail advanced service when it is enabled (full control of
 * In-Reply-To/References), otherwise via GmailApp's own reply, which still
 * threads correctly. Either way the recipient sees a reply, not a new message.
 */

function sendStep_(email, mergeObj, step, threadId, messageId, cache) {
  var draftSubject = CONFIG.TEMPLATES[step];
  if (!draftSubject) throw new Error('No template configured for step ' + (step + 1));

  var tpl = getTemplate_(draftSubject, cache);
  var missing = [];

  var configured = CONFIG.SUBJECTS[step];
  var subject;
  if (step === 0) {
    subject = fill_(configured || tpl.subjectFallback || 'Hello', mergeObj, missing);
  } else {
    subject = configured ? fill_(configured, mergeObj, missing) : null; // null => inherit thread subject
  }

  var html = fill_(tpl.html, mergeObj, missing);
  var text = fill_(tpl.text, mergeObj, missing);

  if (missing.length && CONFIG.STRICT_MERGE) {
    throw new Error('Unresolved merge tag(s): ' + unique_(missing).join(', ') +
      '. Map the column, add a DEFAULTS entry, or turn STRICT_MERGE off.');
  }

  // --- Step 1: brand-new thread -------------------------------
  if (step === 0 || !threadId) {
    var opts = {
      htmlBody: html,
      attachments: tpl.attachments,
      inlineImages: tpl.inlineImages,
      name: CONFIG.FROM_NAME,
      replyTo: CONFIG.REPLY_TO
    };
    if (CONFIG.SEND_AS) opts.from = CONFIG.SEND_AS;

    var msg = GmailApp.createDraft(email, subject, text, opts).send();
    return {
      threadId: msg.getThread().getId(),
      messageId: rfcMessageId_(msg.getId()),
      subject: subject,
      via: 'GmailApp'
    };
  }

  // --- Steps 2+: reply on the existing thread ------------------
  var thread = GmailApp.getThreadById(threadId);
  if (!thread) throw new Error('Thread ' + threadId + ' no longer exists');
  var replySubject = subject || ensureRe_(thread.getFirstMessageSubject());

  if (gmailApiAvailable_()) {
    var raw = buildRaw_({
      fromName: CONFIG.FROM_NAME,
      from: CONFIG.SEND_AS || primaryAddress_(),
      to: email,
      replyTo: CONFIG.REPLY_TO,
      subject: replySubject,
      text: text,
      html: html,
      inReplyTo: messageId,
      references: messageId,
      attachments: tpl.attachments
    });

    var sent = Gmail.Users.Messages.send(
      { raw: Utilities.base64EncodeWebSafe(raw), threadId: threadId }, 'me'
    );

    return {
      threadId: threadId,
      messageId: rfcMessageId_(sent.id) || messageId,
      subject: replySubject,
      via: 'Gmail API'
    };
  }

  // Fallback: no advanced service enabled.
  var replyOpts = {
    htmlBody: html,
    attachments: tpl.attachments,
    inlineImages: tpl.inlineImages,
    name: CONFIG.FROM_NAME,
    replyTo: CONFIG.REPLY_TO
  };
  if (CONFIG.SEND_AS) replyOpts.from = CONFIG.SEND_AS;
  thread.reply(text, replyOpts);

  var msgs = thread.getMessages();
  var last = msgs[msgs.length - 1];
  return {
    threadId: threadId,
    messageId: rfcMessageId_(last.getId()) || messageId,
    subject: replySubject,
    via: 'GmailApp reply'
  };
}

/**
 * Pulls a Gmail draft by its subject and returns body, attachments and inline
 * images ready to re-send. Adapted from Google's mail-merge sample, with the
 * cid matching made order-independent.
 */
function getTemplate_(draftSubject, cache) {
  cache = cache || {};
  if (cache[draftSubject]) return cache[draftSubject];

  var drafts = GmailApp.getDrafts();
  var found = null;
  for (var i = 0; i < drafts.length; i++) {
    if (drafts[i].getMessage().getSubject() === draftSubject) { found = drafts[i]; break; }
  }
  if (!found) {
    throw new Error('No Gmail draft found with subject "' + draftSubject +
      '". Create it, or change TEMPLATES on the Settings sheet.');
  }

  var msg = found.getMessage();
  var html = msg.getBody();

  var inlineBlobs = msg.getAttachments({ includeAttachments: false, includeInlineImages: true });
  var attachments = msg.getAttachments({ includeInlineImages: false });

  var byName = {};
  inlineBlobs.forEach(function (b) { byName[b.getName()] = b; });

  // Map every cid: reference in the body to a blob. Try the alt text first
  // (Gmail's own convention), then the cid itself, then fall back to position.
  var inlineImages = {};
  var imgTags = html.match(/<img[^>]*>/g) || [];
  var used = {};
  imgTags.forEach(function (tag, idx) {
    var cidMatch = tag.match(/src="cid:([^"]+)"/);
    if (!cidMatch) return;
    var cid = cidMatch[1];
    var altMatch = tag.match(/alt="([^"]*)"/);
    var blob = (altMatch && byName[altMatch[1]]) || byName[cid] || inlineBlobs[idx];
    if (blob && !used[cid]) { inlineImages[cid] = blob; used[cid] = true; }
  });

  var tpl = {
    html: html,
    text: msg.getPlainBody(),
    attachments: attachments,
    inlineImages: inlineImages,
    subjectFallback: draftSubject,
    tags: mergeTagsIn_(html + ' ' + msg.getPlainBody())
  };
  cache[draftSubject] = tpl;
  return tpl;
}

/**
 * Replaces {{Tag}} and {{Tag|fallback}}. Lookup ignores case, spaces and
 * punctuation. Tags that resolve to nothing are collected in `missing` so the
 * caller can refuse to send a half-merged email.
 */
function fill_(str, obj, missing) {
  var lookup = (obj && obj._lookup) || {};
  return String(str === null || str === undefined ? '' : str)
    .replace(/\{\{([^}]+)\}\}/g, function (whole, inner) {
      var pipe = String(inner).split('|');
      var key = pipe[0].trim();
      var fallback = pipe.length > 1 ? pipe.slice(1).join('|').trim() : null;

      var v = lookup[normalizeHeader_(key)];
      if (v !== undefined && v !== null && String(v).trim() !== '') return String(v).trim();
      if (fallback !== null) return fallback;

      var def = CONFIG.DEFAULTS[key];
      if (def !== undefined) return def;

      if (missing) missing.push(key);
      return '';
    });
}

function mergeTagsIn_(text) {
  var out = [];
  var re = /\{\{([^}]+)\}\}/g;
  var m;
  while ((m = re.exec(String(text || ''))) !== null) {
    out.push(String(m[1]).split('|')[0].trim());
  }
  return unique_(out);
}

/**
 * Cross-checks every merge tag used by the drafts and subject lines against
 * the columns this sheet actually has. Catches "Hi ," before a send does.
 */
function verifyTemplates() {
  applySettings_();
  invalidateSchema_();
  var schema = getSchema_(false);

  var known = {};
  schema.dataColumns.forEach(function (dc) { known[normalizeHeader_(dc.header)] = dc.header; });
  Object.keys(INPUT_FIELDS).forEach(function (f) {
    if (schema.col[f]) known[normalizeHeader_(INPUT_FIELDS[f].label)] = INPUT_FIELDS[f].label;
  });
  Object.keys(CONFIG.DEFAULTS).forEach(function (k) { known[normalizeHeader_(k)] = k + ' (default)'; });

  var lines = [];
  var problems = 0;
  var cache = {};

  for (var s = 0; s < CONFIG.TEMPLATES.length; s++) {
    var name = CONFIG.TEMPLATES[s];
    var tags;
    try {
      var tpl = getTemplate_(name, cache);
      tags = tpl.tags.concat(mergeTagsIn_(CONFIG.SUBJECTS[s] || ''));
    } catch (e) {
      lines.push('Step ' + (s + 1) + ' (' + name + '): ' + e.message);
      problems++;
      continue;
    }

    tags = unique_(tags);
    var bad = tags.filter(function (t) { return !known[normalizeHeader_(t)]; });
    problems += bad.length;
    lines.push('Step ' + (s + 1) + ' (' + name + '): ' +
      (tags.length ? tags.length + ' tag(s) — ' + tags.join(', ') : 'no merge tags') +
      (bad.length ? '\n    UNRESOLVED: ' + bad.join(', ') : ''));
  }

  ui_().alert(
    'Template check\n\n' + lines.join('\n\n') + '\n\n' +
    (problems
      ? problems + ' problem(s). Map the column, add a DEFAULTS entry, or write ' +
        'the tag as {{Tag|fallback text}}.'
      : 'All merge tags resolve against this sheet.')
  );
}

function sendTestEmail() {
  applySettings_();
  invalidateSchema_();

  var schema = getSchema_(false);
  var sheet = contactSheet_();
  var mergeObj;

  // Prefer a real row so the test exercises the real data.
  var lastRow = sheet.getLastRow();
  if (lastRow >= 2 && !schema.missing.length) {
    var width = Math.max(sheet.getLastColumn(), schema.width);
    var block = sheet.getRange(1, 1, Math.min(lastRow, 50), width).getValues();
    for (var r = 1; r < block.length; r++) {
      if (isEmptyRow_(block[r])) continue;
      if (!emailSyntaxValid_(cellText_(block[r], schema, 'EMAIL').toLowerCase())) continue;
      mergeObj = rowToMergeObject_(block[r], schema);
      break;
    }
  }
  if (!mergeObj) {
    mergeObj = { _lookup: {} };
    mergeObj._lookup[normalizeHeader_('FirstName')] = 'Priya';
    mergeObj._lookup[normalizeHeader_('Company')] = 'Acme Industries';
  }

  var missing = [];
  var tpl = getTemplate_(CONFIG.TEMPLATES[0], {});
  var subject = '[TEST] ' + fill_(CONFIG.SUBJECTS[0] || tpl.subjectFallback, mergeObj, missing);

  var opts = {
    htmlBody: fill_(tpl.html, mergeObj, missing),
    attachments: tpl.attachments,
    inlineImages: tpl.inlineImages,
    name: CONFIG.FROM_NAME,
    replyTo: CONFIG.REPLY_TO
  };
  if (CONFIG.SEND_AS) opts.from = CONFIG.SEND_AS;

  GmailApp.sendEmail(CONFIG.TEST_RECIPIENT, subject, fill_(tpl.text, mergeObj, missing), opts);

  ui_().alert(
    'Test sent to ' + CONFIG.TEST_RECIPIENT + '.\n\n' +
    (missing.length ? 'WARNING — unresolved merge tags: ' + unique_(missing).join(', ') + '\n\n' : '') +
    'Check: merge tags filled, attachments present, images intact, and that it ' +
    'does not land in Promotions or Spam.'
  );
}

function gmailApiAvailable_() {
  try {
    return typeof Gmail !== 'undefined' && !!Gmail.Users && !!Gmail.Users.Messages;
  } catch (e) {
    return false;
  }
}
