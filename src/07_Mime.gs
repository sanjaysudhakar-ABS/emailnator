/**
 * RFC 5322 message builder, used only for threaded follow-ups sent through the
 * Gmail advanced service. Structure depends on what the message carries:
 *
 *   text + html                       -> multipart/alternative
 *   + inline images                   -> multipart/related
 *   + file attachments                -> multipart/mixed
 */

function buildRaw_(o) {
  var nl = '\r\n';
  var mixed = 'mx_' + Utilities.getUuid().replace(/-/g, '');
  var related = 'rl_' + Utilities.getUuid().replace(/-/g, '');
  var alt = 'al_' + Utilities.getUuid().replace(/-/g, '');

  var attachments = o.attachments || [];
  var inline = o.inlineImages || {};
  var inlineKeys = Object.keys(inline);
  var hasAtt = attachments.length > 0;
  var hasInline = inlineKeys.length > 0;

  // --- body ----------------------------------------------------
  var altPart =
    '--' + alt + nl +
    'Content-Type: text/plain; charset="UTF-8"' + nl +
    'Content-Transfer-Encoding: base64' + nl + nl +
    chunk_(Utilities.base64Encode(o.text || '', Utilities.Charset.UTF_8)) + nl +
    '--' + alt + nl +
    'Content-Type: text/html; charset="UTF-8"' + nl +
    'Content-Transfer-Encoding: base64' + nl + nl +
    chunk_(Utilities.base64Encode(o.html || '', Utilities.Charset.UTF_8)) + nl +
    '--' + alt + '--' + nl;

  var inner = altPart;
  var innerType = 'multipart/alternative; boundary="' + alt + '"';

  if (hasInline) {
    var rel = '--' + related + nl +
      'Content-Type: multipart/alternative; boundary="' + alt + '"' + nl + nl +
      altPart + nl;
    inlineKeys.forEach(function (cid) {
      var blob = inline[cid];
      rel += '--' + related + nl +
        'Content-Type: ' + blob.getContentType() + '; name="' + blob.getName() + '"' + nl +
        'Content-Disposition: inline; filename="' + blob.getName() + '"' + nl +
        'Content-ID: <' + cid + '>' + nl +
        'X-Attachment-Id: ' + cid + nl +
        'Content-Transfer-Encoding: base64' + nl + nl +
        chunk_(Utilities.base64Encode(blob.getBytes())) + nl;
    });
    rel += '--' + related + '--' + nl;

    inner = rel;
    innerType = 'multipart/related; boundary="' + related + '"';
  }

  var body;
  var topType;
  if (hasAtt) {
    topType = 'multipart/mixed; boundary="' + mixed + '"';
    body = '--' + mixed + nl + 'Content-Type: ' + innerType + nl + nl + inner + nl;
    attachments.forEach(function (att) {
      body += '--' + mixed + nl +
        'Content-Type: ' + att.getContentType() + '; name="' + att.getName() + '"' + nl +
        'Content-Disposition: attachment; filename="' + att.getName() + '"' + nl +
        'Content-Transfer-Encoding: base64' + nl + nl +
        chunk_(Utilities.base64Encode(att.getBytes())) + nl;
    });
    body += '--' + mixed + '--' + nl;
  } else {
    topType = innerType;
    body = inner;
  }

  // --- headers -------------------------------------------------
  var h = [];
  h.push('From: ' + encodeHeader_(o.fromName) + ' <' + o.from + '>');
  h.push('To: ' + o.to);
  if (o.replyTo) h.push('Reply-To: ' + o.replyTo);
  h.push('Subject: ' + encodeHeader_(o.subject));
  if (o.inReplyTo) {
    h.push('In-Reply-To: ' + o.inReplyTo);
    h.push('References: ' + (o.references || o.inReplyTo));
  }
  h.push('MIME-Version: 1.0');
  h.push('Content-Type: ' + topType);

  return h.join(nl) + nl + nl + body;
}

function chunk_(b64) {
  return (String(b64).match(/.{1,76}/g) || []).join('\r\n');
}

function encodeHeader_(s) {
  s = String(s === null || s === undefined ? '' : s);
  if (/^[\x20-\x7E]*$/.test(s)) return s;
  return '=?UTF-8?B?' + Utilities.base64Encode(s, Utilities.Charset.UTF_8) + '?=';
}

/** Gmail message id -> RFC Message-ID header, used to thread the next reply. */
function rfcMessageId_(gmailMessageId) {
  if (!gmailMessageId || !gmailApiAvailable_()) return '';
  try {
    var meta = Gmail.Users.Messages.get('me', gmailMessageId,
      { format: 'metadata', metadataHeaders: ['Message-ID'] });
    var headers = (meta.payload && meta.payload.headers) || [];
    for (var i = 0; i < headers.length; i++) {
      if (String(headers[i].name).toLowerCase() === 'message-id') return headers[i].value;
    }
  } catch (e) { /* threading falls back to threadId alone */ }
  return '';
}

function ensureRe_(subject) {
  var s = String(subject || '');
  return /^re:/i.test(s) ? s : 'Re: ' + s;
}
