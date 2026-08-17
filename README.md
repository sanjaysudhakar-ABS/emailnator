# StealthGear Outreach Engine

A Gmail + Google Sheets mail merge for a three-step outreach sequence: one
opening email and two follow-ups threaded onto it. Sends stay inside safe
limits via a warm-up ramp, small batches, random gaps and a business-hours
window. Replies stop the sequence automatically.

Setup is in [SETUP.md](SETUP.md).

## What is different from a hard-coded mail merge

**Nothing is addressed by column number.** Columns are resolved by header text
at run time, so the same script works against any CSV you paste in. Resolution
order per field:

1. the **Mapping** sheet (you type — or pick from a dropdown — the exact header text), then
2. alias matching against the header row — `Email`, `E-Mail Address`,
   `Work Email`, `emailid`… all resolve to `EMAIL`, ignoring case, spaces and
   punctuation, then
3. unresolved, which is *reported*, never guessed.

Only `EMAIL` is required. Everything else is optional, and **every column you
paste in is usable as a merge tag by its own header name** — `{{Deal Size}}`,
`{{Region}}`, whatever you have.

To point the engine at a different tab (or a fresh CSV with different headers),
open that sheet and run **Use active sheet as data source** — it rebinds
`SHEET_NAME`, appends `Status`/`Check_*` if needed, and rebuilds Mapping.

**Limits are not hard-coded either.** Batch size, gaps, warm-up ramp, sending
window, timezone, template names and subject lines all live on a **Settings**
sheet as key/value rows, coerced to the right type. Editing them needs no code
change.

**The data check is additive.** "Check data" writes only to `Check_*` columns
appended at the far right. It never edits, clears, reorders or deletes source
data, and it never removes a row. Problems are marked in place for you to
review by eye.

## Sheets the script uses

| Sheet | Purpose |
|---|---|
| `Contacts` | your data + the script's `Status…Notes` and `Check_*` columns |
| `Mapping` | field → header text; edit column B to re-point a field |
| `Settings` | key/value overrides for anything in `CONFIG` |
| `Suppression` | addresses and `@domains` never to email |
| `Log` | one row per send, reply, bounce or error |

## Columns the script adds

Appended to the right of your data, created once and reused:

**State** — `Status`, `Step`, `LastSentAt`, `NextDueAt`, `ThreadId`,
`MessageId`, `Replied`, `Notes`

**Check** — `Check_Status`, `Check_Issues`, `Check_Detail`,
`Check_SuggestedEmail`, `Check_DomainDNS`, `Check_OriginalEmail`, `Check_At`

## The data check

Run **Check data** before sending. Each row gets one of three verdicts,
colour-coded in `Check_Status`:

| Verdict | Meaning | Sent? |
|---|---|---|
| `OK` | usable as-is | yes |
| `REVIEW` | sendable, but worth a human look | yes, unless you set `SEND_ON_REVIEW` to FALSE |
| `FAIL` | not sendable | never |

Issue codes written to `Check_Issues`:

| Code | Verdict | What it means |
|---|---|---|
| `BLANK_REQUIRED` | FAIL | a required field is empty |
| `BAD_EMAIL` | FAIL | address is malformed |
| `DUPLICATE` | FAIL | second or later occurrence of the same address |
| `SUPPRESSED` | FAIL | on the Suppression sheet |
| `MISSING_COLUMN` | FAIL | a required field has no column at all |
| `BLANK_RECOMMENDED` | REVIEW | e.g. no first name — the default is used |
| `TYPO_DOMAIN` | REVIEW | `gmial.com` → `gmail.com`, suggestion written |
| `ROLE_MAILBOX` | REVIEW | `info@`, `sales@` — low reply rate |
| `DISPOSABLE` | REVIEW | throwaway mailbox provider |
| `NO_MX` | REVIEW | the domain has no MX record, so mail cannot be delivered |
| `BAD_FORMAT` | REVIEW | phone/URL/name does not look right |
| `WHITESPACE` | REVIEW | stray spaces, tabs or mixed case |
| `ENCODING` | REVIEW | mojibake — re-import the CSV as UTF-8 |

### Email validity

Three layers, cheapest first:

1. **Syntax** — practical RFC-shaped check (length limits, dot rules,
   allowed characters, real TLD).
2. **Repair** — `mailto:` prefixes, `(at)`/`(dot)` obfuscation, wrapping
   brackets, two addresses in one cell, comma-for-dot slips and known typo
   domains all produce a *suggestion*.
3. **DNS** — an MX lookup per unique domain over DNS-over-HTTPS, cached for six
   hours, recorded in `Check_DomainDNS` as `mx` / `no-mx` / `unknown`. Turn it
   off with `VALIDATION.CHECK_MX = false`.

No suggestion is ever applied automatically. **Apply suggested email fixes**
copies the current address into `Check_OriginalEmail` first, and **Revert
applied fixes** puts it back.

None of this proves a mailbox exists. Run survivors through a verifier
(NeverBounce, ZeroBounce) before a large first send.

## Sending

Step 1 opens a thread with `GmailApp`. Steps 2 and 3 reply *inside* that
thread: through the Gmail advanced service when it is enabled (full control of
`In-Reply-To` / `References`, inline images and attachments preserved),
otherwise through `GmailApp`'s own reply. Either way the recipient sees a
reply, not a new message.

Guards on every run: sending window, warm-up cap, Gmail's remaining quota, a
run deadline that keeps each execution under the six-minute limit, and a script
lock so two triggers never overlap.

Replies stop the sequence. Opt-out language (`unsubscribe`, `remove me`, …)
also adds the address to the Suppression sheet. Bounces are marked `Bounced`
and suppressed. Out-of-office autoresponders are noted in `Notes` and do **not**
stop the sequence.

## Tests

The Apps Script logic runs under Node against a stubbed
`SpreadsheetApp`/`Utilities`/`UrlFetchApp`:

```bash
node test/run.js
```

Covers header mapping, mapping overrides, the additive-write guarantee,
every validation verdict, merge-tag resolution, the send gate, warm-up
maths, timezone-correct scheduling, settings coercion and MIME assembly.
