# Setup

About 20 minutes end to end. Everything happens inside one Google Sheet.

## 1. Create the script

1. Make a new Google Sheet (or open the one with your list in it).
2. **Extensions → Apps Script**.
3. Delete the placeholder `Code.gs`.
4. Create one script file per file in `src/`, with the same names, and paste
   the contents in. The number prefixes keep them in load order — keep them.
5. **Project Settings → Show "appsscript.json"**, then paste in
   [`appsscript.json`](appsscript.json) from this repo.
6. Set the project timezone to match `CONFIG.TIMEZONE` (Asia/Kolkata by
   default).
7. Save, then reload the spreadsheet. A **StealthGear Outreach** menu appears.

Prefer the command line? `npm i -g @google/clasp`, `clasp login`,
`clasp create --type sheets`, then `clasp push` with `src/` as `rootDir`.

### Enable the Gmail advanced service (recommended)

In the Apps Script editor: **Services → +** → **Gmail API** → identifier
`Gmail` → Add.

Without it the script still works — follow-ups fall back to `GmailApp`'s reply,
which threads correctly but gives less control over headers. "Show status"
tells you which path is active.

## 2. Prepare the sheet

1. Paste your CSV into a sheet named `Contacts`, headers in row 1. Any headers,
   any order, any extra columns.
2. **StealthGear Outreach → 1. Prepare sheet.**
   The script appends its own `Status…Notes` and `Check_*` columns to the right
   and leaves your data exactly as it is.
3. **2. Set up mapping.**
   Writes which header matched each field, plus a catalog of every header on
   the bound sheet. Only `Email` must be mapped. Column B has a dropdown of
   available headers — pick to remap, or leave optional fields blank.
4. **3. Set up settings.**
   Creates the Settings sheet pre-filled with the current values. Change batch
   size, warm-up ramp, sending window, timezone, template names, subject lines
   and so on there.

Using a different tab (or a fresh CSV with different headers)? Open that tab
and run **1b. Use active sheet as data source**. It sets `SHEET_NAME`, appends
`Status`/`Check_*` if needed, and rebuilds Mapping. Source cells are never
rewritten.

## 3. Write the three drafts

Create three Gmail drafts whose **subject lines are exactly** `SG-1`, `SG-2`,
`SG-3` (these are template IDs, not the subjects recipients see — change them
with `TEMPLATES` on the Settings sheet).

Write the bodies with merge tags:

- `{{FirstName}}`, `{{Company}}` — canonical names, work whatever your columns
  are called
- `{{Deal Size}}`, `{{Region}}` — any other column, by its own header
- `{{FirstName|there}}` — inline fallback for a blank cell

The real subject line of email 1 is `SUBJECTS[0]` on the Settings sheet.
Leave steps 2 and 3 blank so they inherit `Re: <subject 1>` on the same thread.

Attachments and inline images in the drafts are carried through.

## 4. Check before you send

1. **4. Check data.** Writes verdicts into the `Check_*` columns and changes
   nothing else. Filter `Check_Status` and work through `FAIL` first, then
   `REVIEW`.
   - Fix what you can in the source cells by hand.
   - Where `Check_SuggestedEmail` is filled and you agree with it, run
     **Apply suggested email fixes** — the old address is saved to
     `Check_OriginalEmail`, and **Revert applied fixes** undoes it.
   - Re-run "Check data" after edits.
2. **5. Check templates.** Cross-checks every merge tag in the drafts and
   subject lines against the columns this sheet actually has. Fix anything
   listed as UNRESOLVED before sending.
3. **6. Send test to myself.** Uses a real row from your sheet, so what you see
   is what recipients get. Check the merge fields, attachments, images, and
   that it does not land in Promotions or Spam.

Rows that have not been checked are skipped while `REQUIRE_VALIDATION` is
`TRUE`, and `FAIL` rows are never sent.

## 5. Start sending

**7. Start sending (install trigger).** A batch runs every 30 minutes inside
the window; replies are swept every two hours.

- **Run one batch now** — send immediately without waiting for the trigger.
- **Show status** — mapping, send status, check verdicts, today's cap, quota
  left, whether the window is open.
- **Pause sending** — removes both triggers. State is kept; restart any time.

### Deliverability

- Warm up. The default ramp is 10/day for three days, then 20, 30, 40, 50.
  Do not raise it because it feels slow.
- Set up SPF, DKIM and DMARC on the sending domain before the first batch.
- Personalise beyond `{{FirstName}}` — one specific line per segment beats a
  clever template.
- Watch the Log sheet. Bounces above ~3% mean the list needs more cleaning, not
  more sending.

## Troubleshooting

| Symptom | Cause |
|---|---|
| "Sheet … not found" | `SHEET_NAME` does not match the tab name. Set it on the Settings sheet. |
| "Unmapped required fields: EMAIL" | No column matched. Type the header text in column B of the Mapping sheet. |
| "No Gmail draft found with subject …" | The draft subject must match `TEMPLATES` exactly, including case. |
| "Unresolved merge tag(s): X" | Map the column, add a `DEFAULTS` entry, or write `{{X|fallback}}`. |
| Nothing sends, no errors | Outside the window, daily cap reached, or rows unchecked. "Show status" says which. |
| Follow-ups arrive as new messages | `ThreadId` is blank for those rows — step 1 was sent outside this script. |
| Check_DomainDNS says `unknown` | The DNS lookup did not complete. Harmless; it never blocks a row. |
