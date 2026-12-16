# Snippets — Apps Script: Record Who Edited a Cell or Row in Google Sheets (Last Edited By)

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-record-who-edited-cell-or.html

The full script is in [Code.gs](Code.gs). This file collects the setup steps and the fixes for the common errors.

## The one decision that matters

Use an **installable** on-edit trigger, not a simple `onEdit` trigger. A function literally named `onEdit` runs in a restricted, unauthorized mode where the editor's identity is often withheld, and it runs as the editor, so it cannot write stamp columns you have protected. The installable trigger runs with your authorization and reads the editor from `e.user.getEmail()`, which identifies same-domain editors reliably.

Important limit: Google generally only reveals the editor's email when the editor and the script owner are in the same Google Workspace domain. On a sheet shared between personal Gmail accounts, the timestamp still works but the email comes back empty. The script writes "Unknown editor" in that case instead of leaving a silent blank.

The stamp reacts to value changes only. Formatting, sorting, moving cells, or inserting and deleting rows does not fire the on-edit trigger.

## Setup

1. Name the data sheet **Tracker** (or note your sheet name for the settings). Headers in row 1, data in columns A to F, column G headed **Last edited by**, column H headed **Last edited at**, data from row 2. Format column H as date and time (Format > Number > Date time).
2. Keep the stamp columns **outside** the data columns. If the stamp column sits inside the watched range, editing the stamp itself restamps the row.
3. **Extensions > Apps Script**, delete the placeholder `myFunction`, paste [Code.gs](Code.gs), and change the five settings at the top (`SHEET_NAME`, `FIRST_DATA_COL`, `LAST_DATA_COL`, `FIRST_DATA_ROW`, `STAMP_COL`) to match your sheet.
4. Install the trigger while signed in as the spreadsheet owner, or at least an account in the same Workspace domain as your editors. An installable trigger always runs as the account that created it, and it stops working if that account loses access to the file.
5. In the editor, click the **Triggers** icon (alarm clock) > **Add Trigger**: function **stampEdit**, event source **From spreadsheet**, event type **On edit**. Save and approve the authorization prompt.

## Test it like an editor, not like the owner

- Change a Status cell: columns G and H on that row fill in immediately.
- Paste several rows at once into columns A to F: every pasted row gets stamped, not just the top one. The row calculation uses `getRow()` and `getLastRow()` and writes all stamps in one `setValues()` call; stamping only the first row is the bug in most short snippets for this task.
- Edit the header row: nothing stamps.
- Edit column G or H directly: nothing restamps, those columns are outside the watched range.
- Ask a colleague in your Workspace domain to edit a row: their email, not yours, should appear. That is the test that proves the trigger is installable and authorized correctly.

## Optional: full change log

`logEdit(e)` in [Code.gs](Code.gs) appends every edit to a **Change Log** sheet (timestamp, editor, sheet, cell, old value, new value). To run both from one trigger, add the line `logEdit(e);` as the last line of `stampEdit`, just before its closing brace. One trigger then drives the stamp and the log; Apps Script allows 20 triggers per user per script, so consolidate instead of stacking.

Three limits: simultaneous edits can race on `appendRow()` and occasionally lose a log row, so treat the log as a useful audit trail rather than a guaranteed record. The log grows one row per edit without limit, so archive rows older than 90 days on a schedule. `e.oldValue` and `e.value` are only populated for single-cell edits; a multi-cell paste logs the range (for example C2:C9) with empty old and new values.

## Common failures

- **Email blank or "Unknown editor":** Google withholds the email when editor and script owner are not in the same Workspace domain; no script change can extract an email Google withholds. Inside a domain, check the trigger is installed, was created by an account in the same domain as the editors, and that the function is not named `onEdit`. If your editors are on personal Gmail, the realistic options are moving the sheet into a shared Workspace domain, collecting changes through a Google Form that records respondent emails and stamping from the form-submit trigger, or a manual "Edited by" dropdown each editor sets.
- **Timestamp updates but the email never changes:** you probably have two functions, a simple `onEdit` left over from an earlier attempt plus the installable trigger. Both fire on the same edit in no guaranteed order, and the simple one can overwrite the stamp with a blank or stale email. Delete or rename any function literally named `onEdit`, keep only `stampEdit`, and confirm under Triggers that exactly one on-edit trigger exists.
- **Form responses and script edits not stamped:** the on-edit trigger fires only for edits a person makes in the Sheets interface. Values written by Apps Script, an add-on, the API, or a Google Form response do not fire it. For form-driven sheets, add an installable on-form-submit trigger and stamp the new row there.
- **Per-cell history:** stamp columns hold only the latest editor per row. Use the Change Log, which records the cell reference for every single-cell edit, or right-click a cell and choose "Show edit history" for a one-off manual check.
- **Stamp time wrong by a few hours:** the script writes a real date value and Sheets displays it in the spreadsheet's time zone. Check File > Settings > Time zone.
- **A formula instead:** there is none. Sheets has no built-in formula that returns the last editor, and `NOW()` is volatile, so it recalculates rather than holding the edit time and says nothing about who edited.

## Going further

- **Protect the stamp columns:** Data > Protected sheets and ranges, restrict columns G and H to yourself. The installable trigger runs as its creator, so the script still writes the stamp while other editors cannot fake an email or backdate a timestamp. "Show a warning" only asks for confirmation; it does not prevent changes.
- **Stamp only selected columns:** narrow the watched range, for example `LAST_DATA_COL = 5` so only columns A to E stamp the row while `STAMP_COL` stays at 7.
- **Sort by recency safely:** sort a copy with a `SORT` formula on a dashboard sheet instead of sorting the live range while people edit.
