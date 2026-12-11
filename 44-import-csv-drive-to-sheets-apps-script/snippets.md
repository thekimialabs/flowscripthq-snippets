# Snippets — Apps Script: Import CSV From Google Drive to Google Sheets

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-import-csv-from-google.html

The full script is in [Code.gs](Code.gs). This file collects the setup steps, the sample test file, and the fixes for the common errors.

## Do you need a script at all?

If your CSV sits at a public URL and you only need a live mirror of it, put `=IMPORTDATA("https://example.com/export.csv")` in an empty tab and stop there. IMPORTDATA cannot read a private Drive file, append history, clean values, or archive processed files. Use the script when the file lands in Drive, when you need an append-only history, or when processed files must be moved so they are never imported twice.

## Setup

A Google account, a spreadsheet you can edit, and a Drive folder where the CSV files are placed. No paid add-on and no API key: DriveApp, SpreadsheetApp, and Utilities are built into Apps Script.

Decide one thing before you start: replace or append? If each CSV is a full snapshot (today's complete stock list), use **replace** mode, which clears the tab and writes the new file. If each CSV is an increment (this week's new orders), use **append** mode, which adds rows below the existing data and skips the CSV header row. You set one config value.

1. In Google Drive, create two folders: **CSV Inbox** and **CSV Archive**. Put one sample CSV in CSV Inbox so you have something to test with. Open each folder and copy the folder ID from the address bar (the long string after `/folders/`).
2. Create a spreadsheet, or open the one that should receive the data. Rename the first tab to **Import** (or note the tab name you want to use). Then go to **Extensions > Apps Script**, delete the placeholder `myFunction` code, and name the project something clear, for example "CSV Import".
3. Paste [Code.gs](Code.gs) into the script editor, then replace the two folder IDs and check the sheet name and mode in `CONFIG`.

One warning about shared drives: `DriveApp.getFolderById()` can open an accessible shared drive folder by ID, but the archive step is role-sensitive. Moving a file within the same shared drive needs Content manager or Manager access. Contributor access allows adding and editing files, but it does not allow moving them. Moving the file out to My Drive or to another shared drive needs Manager access on the source shared drive. The simplest setup keeps CSV Inbox and CSV Archive in the same shared drive with your account as Content manager or Manager. If the import works and the archive step fails, your shared drive role is the first thing to check.

## Sample test file

This sample exercises the cases that break naive parsers: a quoted field containing a comma, and a short final row.

```csv
OrderID,Customer,Total
1001,"Smith, Ana",49.99
1002,Lee,25.00
1003,Patel
```

`Utilities.parseCsv()` handles quoted commas and line breaks inside quoted fields correctly, which is why the script uses it instead of splitting lines on commas.

## Four details in the code

- **The newest-file picker.** `getNewestCsvFile_()` compares `getLastUpdated()` instead of trusting the order Drive returns files in, which is not sorted. It also filters by the `.csv` extension rather than MIME type, because CSV files uploaded from some systems arrive with a generic MIME type and a `getFilesByType(MimeType.CSV)` search silently misses them.
- **The byte order mark strip.** CSV files exported from Excel often start with an invisible BOM character. Left in place, it attaches itself to your first header name, so a header that looks like OrderID is really `\uFEFFOrderID` and every lookup against it fails. Note the script reads the file as UTF-8: if your export is Windows-1252 (the default for plain "CSV" in desktop Excel, as opposed to "CSV UTF-8"), accented characters will display incorrectly unless you re-export as UTF-8 or change `getDataAsString('UTF-8')` to `getDataAsString('windows-1252')`.
- **Row padding.** `setValues()` throws "The number of columns in the data does not match the number of columns in the range" if rows have different lengths, which happens whenever a CSV row ends with empty fields that the exporting system trimmed. Padding every row to the widest row fixes it.
- **One batch write.** The whole file goes in with a single `setValues()` call. Writing row by row with `appendRow()` in a loop is the most common reason these scripts hit the 6-minute execution limit on files with a few thousand rows.

One assumption to check: append mode trusts that every CSV has the same columns in the same order. If your exporting system reorders or renames columns between exports, appended rows land under the wrong headers with no error. Compare the header row before appending, or use replace mode for exports whose structure drifts.

## Run it, then put it on a trigger

Save the project, select **importNewestCsv** in the function dropdown, and click **Run**. Google shows an authorization dialog the first time: choose your account, and if you see an "unverified app" notice (that notice appears for your own scripts too), click **Advanced**, then **Go to CSV Import (unsafe)**, then allow access to Drive and Sheets. The Import tab should now hold the CSV contents, header row included, and the file should have moved from CSV Inbox to CSV Archive. Check the Execution log for the "Processed N rows" line. Then reload the spreadsheet: a **CSV Import** menu appears next to Help, so you can run future manual imports from the menu.

Apps Script has no "file created in Drive" trigger, so the standard pattern is a clock trigger that checks the inbox on a schedule. Because processed files move to the archive folder, a run that finds an empty inbox logs a message and exits without changing the sheet. In the script editor, click the **Triggers** icon (the clock) in the left sidebar, then **Add Trigger**. Choose function **importNewestCsv**, event source **Time-driven**, and a frequency that matches how often files arrive: every hour for same-day exports, or a day timer at a set hour for overnight exports.

Match the trigger to the mode. In replace mode, an hourly trigger is safe only while at most one file is waiting. If two files arrive between runs, the first run imports and archives the newest file. The next run then imports the older file and overwrites the tab with stale data. In append mode, the older rows are added after the newer rows. Clear any backlog before enabling the trigger, or use the import-every-file variant in [Code.gs](Code.gs).

Append mode depends on the archive step. If archiving is disabled and the trigger runs twice on the same file, every row is duplicated. Keep the archive folder set. As a second line of defence, set `keyColumn` in the config to the column holding a unique ID (1 for column A): append mode then skips rows whose key already exists in the tab. This prevents duplicates but does not update rows that changed; if each export restates existing records, use replace mode instead.

## Going further

- **Import every file, not just the newest.** `importAllCsvs()` in [Code.gs](Code.gs) imports in oldest-first order and archives each file after its import. Point your trigger or menu item at it. Use append mode, or each file overwrites the previous one.
- **Fetch from a URL instead of Drive.** `importCsvFromUrl()` in [Code.gs](Code.gs) is the replace-mode variant for a CSV at a stable URL. If the URL needs a token or API key, store it in Script Properties (Project Settings in the editor) and send it in the fetch headers; do not paste secrets into code you share.
- **Email yourself a failure alert.** Wrap the body of `importNewestCsv()` in a try/catch and send the error with `MailApp.sendEmail()`. Without an alert, a trigger failure can leave the sheet out of date until someone checks it.

## Common failures

- **All the data appears in one column:** the delimiter is wrong. Many European Excel installations export CSV with semicolons, because the comma is the decimal separator. Open the file in a text editor, look at the first line, and set `delimiter: ';'` in the config if you see semicolons. Tab-separated files use `'\t'`.
- **The script says no CSV file was found when the folder has one:** three usual causes. The folder ID is wrong (copy it again from the address bar, and make sure it is the folder ID, not a file ID). The file name does not end in `.csv`, for example `export.csv.txt` from a system that appends `.txt`. Or the file sits in a subfolder of CSV Inbox, because `getFiles()` only returns direct children of the folder. The extension check in `getNewestCsvFile_()` is where to look first.
- **Import one specific file instead of the newest:** replace `const file = getNewestCsvFile_(CONFIG.inboxFolderId);` with `const file = DriveApp.getFileById('PASTE_FILE_ID');`, using the ID from the file's Drive URL. Do not put this variant on a time-driven trigger: the file ID stays the same after archiving, so every run re-imports the same file.
- **Leading zeros disappear, or dates change format:** `Utilities.parseCsv()` returns every cell as a string, but Sheets then interprets strings that look like numbers and dates when they are written. A product code like 00123 becomes 123, and 03/04/2026 is read as either 3 April or March 4, depending on your spreadsheet locale. If a column must stay exactly as exported, format that column as plain text (Format > Number > Plain text) before importing, or prefix the values in code. Check your spreadsheet locale under File > Settings if dates swap day and month.
- **setValues throws a column-count error:** that is the ragged-row problem: some rows are shorter than others because trailing empty fields were trimmed by the exporting system. The padding code in the script handles it. If you removed that block, put it back. The same error appears if you hard-code the range width instead of using the widest row.
- **A CSV bigger than 20 million cells:** no. A Google Sheets spreadsheet holds at most 20 million cells across all its tabs (or 100 MB), and Apps Script also has a standard 6-minute execution limit per run. This script's practical ceiling is far below the cell limit, because it holds the whole CSV as a string plus the parsed and padded arrays in memory at once. For large files, filter or aggregate before importing, split the file by month, or load it into BigQuery and pull a summarized result into Sheets instead.
- **A CSV from an untrusted source:** treat CSV content as untrusted input. A cell value starting with `=` can be interpreted by Sheets as a formula when written, which is the CSV injection problem. If the file comes from outside your organization, strip or prefix values starting with `=`, `+`, `-`, or `@` before the `setValues()` call.
