# Snippets — Delete Rows Based on a Cell Value in Google Sheets with Apps Script

Tutorial: https://flowscripthq.blogspot.com/2026/12/delete-rows-based-on-cell-value-in.html

The full script is in [Code.gs](Code.gs). This file collects the setup steps and the fixes for the common errors.

## How the logic works

Read the check column once, collect every matching row number, then delete from the **bottom up** so row numbers do not shift. If the script deleted row 5 first, the old row 6 would become row 5 and every saved row number below would point at the wrong row. Neighbouring matches are grouped into one `deleteRows` call each, which keeps the script fast when matches sit together instead of one slow call per row.

Worked example (column D is Status): row 2 Completed kept, row 3 Cancelled deleted, row 4 Pending kept, row 5 cancelled deleted (capitalisation ignored). The dry run logs: `DRY RUN: would delete 2 row(s): 3, 5`.

Two safety features are built in. `DRY_RUN` is true by default, so the first run only logs the row numbers it would delete. A document lock means only one run can delete rows at a time; a second run waits up to 30 seconds, then stops with an error if the first is still running. The lock does not stop manual edits or other scripts, so do not edit the sheet while a run is in progress.

## Setup

- Row 1 must be the header row and data must start in row 2. If title rows sit above your header, move the header to row 1 first, because the script always treats row 1 as the header.
- A column holding the value to match, for example a Status column containing Cancelled.
- Editor access, so you can open **Extensions > Apps Script**.
- A backup copy for your first real run: **File > Make a copy**. Do not rely on Ctrl+Z or Cmd+Z to undo rows deleted by a script.

Four settings at the top of the script:

- `SHEET_NAME`: the exact tab name, including spaces and capitalisation. A wrong name stops the script with a clear error instead of guessing.
- `COLUMN_LETTER`: the column to check, as a letter. The helper converts it to a number and handles two-letter columns such as AA. Re-check the letter after any sheet restructure; checking the wrong column because columns were inserted is a common mistake.
- `TARGET_VALUE`: the exact value to match. Matching ignores capitalisation and leading or trailing spaces, so `cancelled`, `Cancelled`, and `" Cancelled "` all match. It is a whole-cell match: "Cancelled by customer" does not match "Cancelled", and "Canceled" does not match "Cancelled". Extra spaces inside the value are not removed. Matching compares the underlying cell value converted to text, not the displayed formatting: a cell showing $1,000.00 holds the number 1000, and a checkbox cell holds TRUE or FALSE, so set the target to the underlying value.
- `DRY_RUN`: leave true for the first run.

## Run it

1. **Extensions > Apps Script**, delete the placeholder, paste [Code.gs](Code.gs), rename the project, save. Copy the code from the rendered page, not the page source: comparisons must show `<` and `>`, not HTML entities such as `&lt;`.
2. Set the four settings. Keep `DRY_RUN = true`.
3. Select `deleteRowsByValue` in the function dropdown and click **Run**. On the first run, **Review permissions**, choose your account; if Google says it has not verified the app, **Advanced > Go to [project name] (unsafe) > Allow**. This warning is normal for a script you created yourself.
4. Check the Execution log: it lists every row number that would be deleted. Spot-check two or three of those rows in the sheet. Do not skip the spot-check; it prevents the column letter pointing at the wrong column from deleting the wrong block.
5. Change `DRY_RUN` to `false`, save, run again. The log reports how many rows were deleted. Confirm the matching rows are gone and the header is intact.

Deletion is not all-or-nothing. If a later block fails (a protected range you cannot edit, a timeout), blocks already deleted stay deleted and the final count is not logged. The dry run lists rows; it does not test whether you are allowed to delete them. The script ignores filters and hidden rows: a matching row is deleted even if a filter hides it, and deleting a row removes its data in every column. Rows below shift up; no blank rows are left in place.

## Custom menu for editors (optional)

Add the `onOpen` function from Code.gs below the main script, save, reload the spreadsheet. A **Cleanup** menu appears next to Help. Viewers and commenters do not get the menu. Each editor authorises the script on their first click, the function runs as that editor, and they still need permission to delete any protected rows. If the project already has an `onOpen`, merge this menu into it instead of adding a second one, because the later definition replaces the earlier one.

Menu users do not see the Execution log in the sheet, so a dry run from the menu gives them no visible list of rows. Keep the menu for the real run only, or add a toast or alert that reports the result. Keep `DRY_RUN` false only if everyone using the menu understands it deletes immediately.

## Going further

- **Several values at once:** replace the single target check with a list. `var TARGET_VALUES = ['Cancelled', 'Refunded', 'Test'];`, build a Set with `var lookup = new Set(TARGET_VALUES.map(function (value) { return String(value).trim().toLowerCase(); }));` and test `if (lookup.has(cellText))`. Do not use a plain object as the lookup: values such as "constructor" and "toString" would match through inherited object properties.
- **Any column equals the value:** read the full width instead of one column: `var values = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();`, replace the cellText line with `var matches = values[i].some(function (cell) { return String(cell).trim().toLowerCase() === target; });` and test `if (matches)`. Use only when the value cannot legitimately appear in a column you want to keep.
- **Numeric comparison:** point the column at a number column and replace the test with `values[i][0] !== '' && Number(values[i][0]) > 100`. The blank check matters: `Number('')` is 0, so without it a "less than" test would delete every blank row. Text cells convert to NaN and never match, so they are kept.
- **Older than a date:** point the column at a date column and compare `values[i][0]` as a Date object against a cutoff. Check `value instanceof Date` first, so blank or text cells are skipped rather than deleted by accident.
- **Schedule it:** set `DRY_RUN` to false and save first, or the scheduled run will only log. **Triggers** (clock icon) **> Add Trigger > deleteRowsByValue > Time-driven > Day timer**. The trigger runs as the person who created it. Check results on the Executions page, not in the sheet. Only schedule after several manual runs have produced the expected result, and re-check the sheet name and column letter after any restructure.

## Common failures

- **Wrong rows deleted, or matches skipped:** skipped matches almost always come from a top-down deletion loop in older snippets: after each deletion the rows shift, so the next match is skipped. The bottom-up loop avoids that. Wrong rows usually mean the column letter no longer matches the sheet layout, which is what the dry run catches.
- **No rows matched, but Cancelled is visible:** check the column letter (a hidden column still counts), the exact sheet tab name, and whether the cell holds extra text such as "Cancelled (duplicate)", which does not equal "Cancelled" in a whole-cell match.
- **Partial matching:** change the comparison to `cellText.indexOf(target) !== -1`, tested with the dry run because partial matches catch more than people expect. Never combine partial matching with an empty target: every cell contains an empty string, so every data row would match.
- **Empty cells:** set `TARGET_VALUE` to `''`. Blank cells, spaces-only cells, and formulas returning an empty string then match, including rows holding data in other columns and continuation rows of merged cells. The scan stops at the last row containing content anywhere, so trailing formatted blank rows are not removed. Careful on sheets where blank status rows are legitimate drafts.
- **Formulas referencing the sheet:** within the same spreadsheet, references to surviving rows update automatically, and references to a deleted row become #REF! errors. A range such as `SUM(D2:D500)` shrinks when rows inside it are deleted, and becomes #REF! if every row in the range is deleted. Formulas in other files do not track row identity: they read whatever data shifts into the referenced range, so check external dashboards after the first real run.
- **Large sheets:** the read is a single call, so tens of thousands of rows are fine. Deletion is the slow part when matches are scattered, because each separate block needs one `deleteRows` call. A few hundred scattered blocks can approach or exceed the 6-minute execution limit, and a timeout leaves earlier blocks already deleted. Test on a copy first; split the cleanup into smaller batches if the run is slow.
- **Fast method for very large plain-data sheets:** `deleteRowsByValueFast` in Code.gs filters the values in memory and rewrites the sheet in a handful of calls. Use only on plain data exports, and run the main script's dry run first so you know how many rows should survive. The rewrite turns formulas into static values, formatting and data validation stay fixed by position rather than moving with their rows, notes do not carry over, and it has no dry-run mode. For sheets with formulas or formatting that matters, stay with the main script and batch the cleanup.
- **Undo:** do not count on Ctrl+Z or Cmd+Z after a script run. Use **File > Version history > See version history**, and either copy the missing rows back from an earlier version or restore that version. Restoring replaces the whole file, so copying rows back is safer when later edits must be kept.
