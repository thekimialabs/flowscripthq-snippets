# Snippets — Apps Script: Email a Google Sheet as a PDF (One Sheet)

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-email-google-sheet-as-pdf.html

Copy `Code.gs` into the Apps Script editor bound to your spreadsheet (Extensions > Apps Script). The script exports one sheet tab as a PDF through the Sheets export URL and emails it with `MailApp.sendEmail`, on a weekly trigger, with a Sent Log that stops duplicate sends.

## Setup

A spreadsheet with a tab named **Weekly Report** and a second tab called **Sent Log** with three headers in row 1: `Date sent`, `Recipients`, `File`. If you skip the Sent Log tab, the script creates it on the first run. Change the four values in `CONFIG` to match your sheet: the sheet name, the recipient addresses, the subject prefix, and the file name.

The full script is in `Code.gs`. Its parts:

- `CONFIG` — sheet name, log sheet name, recipients, CC, BCC, subject prefix, file name, and the export settings (page size, landscape, fit to width, gridlines, repeat frozen rows).
- `onOpen()` — adds an **Email PDF** menu with a "Send report now" item. A menu item runs as the person who clicks it, not as you: that person is prompted to authorize the script themselves, and the email then comes from their address. Only the weekly installable trigger runs as you.
- `sendReportPdf()` — checks the Sent Log for today's date first and stops if the report already went out, exports the tab with `exportSheetAsPdf_`, names the file with today's date, sends it with `MailApp.sendEmail`, and logs the send. On a send failure it logs the failure and rethrows.
- `exportSheetAsPdf_(ss, sheet)` — builds the Sheets export URL with the `gid` of your tab, fetches it with the script's own OAuth token, and returns the PDF as a blob. The export URL is the same endpoint the Sheets interface uses, not a documented public API, but its parameters have been stable for years.
- `logSend_(dateStamp, recipients, fileName)` — appends one row to the Sent Log.
- `alreadySentToday_(dateStamp)` — the duplicate guard. It reads the dates from the Sent Log and formats any `Date` values back to `yyyy-MM-dd` before comparing, because Sheets parses a written date string into a `Date` on write and `getValues()` returns `Date` objects. Comparing the raw value to the date string would never match and the guard would be dead code.
- `createWeeklyTrigger()` — installs a time-driven trigger that runs `sendReportPdf` every Monday at 7:00 AM in the script project's timezone, deleting any older copy of the same trigger first so running it twice never creates a duplicate.

## Export URL parameters

The export URL is built from these parameters in `exportSheetAsPdf_`:

```
format=pdf
gid=<sheet ID>        — the numeric ID of one sheet tab; this is what exports one tab instead of the whole workbook
size=A4               — change CONFIG.PAGE_SIZE to LETTER for US Letter
portrait=true/false   — set by CONFIG.LANDSCAPE (false = landscape)
fitw=true             — scale the tab to fit the page width
sheetnames=false      — hide the tab name header
printtitle=false
pagenum=UNDEFINED
gridlines=true/false  — CONFIG.SHOW_GRIDLINES
fzr=true              — repeat frozen rows at the top of every page (freeze the header row with View > Freeze > 1 row)
```

If you do want the whole workbook in one PDF, replace the `exportSheetAsPdf_` call with `ss.getAs(MimeType.PDF)` and hide any tab you do not want included first, then unhide it after the send. `getAs` on a spreadsheet always exports the whole workbook.

## Limits

- `MailApp` counts recipients, not messages: 100 recipients a day on a free Gmail account and 1,500 a day on a Google Workspace account, with at most 50 recipients in a single message.
- The PDF export uses the same export service as File > Download > PDF, so the PDF looks exactly like the printed sheet: same column widths, same print settings. Set the print area and column widths before you automate.
- Gmail rejects messages over 25 MB including attachments.

## Variants from the tutorial

**Send to a list kept in the sheet instead of a hardcoded string:**

```javascript
ss.getSheetByName('Recipients').getRange('A2:A').getValues().flat().filter(String).join(',')
```

Assign the result to `CONFIG.RECIPIENTS` at the top of `sendReportPdf`.

**Send only part of a sheet as a PDF:** add a `range` parameter to the export URL, for example `'range=A1:F20'`, and the PDF contains only those cells. Set the print area to the same range first so the manual preview matches what the script sends.

**Send one PDF per row instead:** loop the rows, skip any row whose Sent Date cell is already filled, copy the row values into a template sheet, export that template sheet with the same `exportSheetAsPdf_` function, email it to the address in that row, then write today's date into the row's Sent Date cell before moving to the next row. If each row already has a finished PDF in Drive, fetch it with `DriveApp.getFileById()` and attach `getBlob()` instead of exporting.

**Send a different tab to a different list:** do not just duplicate `sendReportPdf`: `SHEET_NAME` and `RECIPIENTS` live in the shared `CONFIG` object, so a verbatim copy would still send the same tab to the same list. Give the function parameters, for example `sendReportPdf_(sheetName, recipients)`, and add thin wrappers such as `sendFinanceReportPdf` that call it with the finance tab and list, then add a second trigger for the wrapper.

**Store the PDFs in Drive as well:** add `DriveApp.getFolderById('FOLDER_ID').createFile(pdfBlob)` after the send.

**React to changes instead of a schedule:** use an installable On edit trigger, not a plain `onEdit(e)` function. A simple `onEdit` trigger cannot call services that need authorization, so it cannot call `MailApp.sendEmail` or `UrlFetchApp.fetch`. Create a wrapper such as `sendOnEdit(e)` that checks the edited range and value, then calls `sendReportPdf()`, and install it with `ScriptApp.newTrigger('sendOnEdit').forSpreadsheet(ss).onEdit().create()` or from the Triggers page. Combine it with the Sent Log so a flurry of edits does not send the same report repeatedly.

**Change the day or hour:** edit the two lines in `createWeeklyTrigger`. `onWeekDay(ScriptApp.WeekDay.FRIDAY)` with `atHour(16)` sends the report on Friday at 4:00 PM. `atHour` gives a one-hour window, not an exact minute, so the email arrives between 7:00 and 8:00 AM, not at 7:00 sharp. Check the script project's timezone under Project Settings if the send time looks wrong.

## Test run

Send the first report to yourself before you send it to anyone else. Put only your own address in `RECIPIENTS`, run `sendReportPdf`, and check your inbox. Open the PDF and confirm three things: it contains only the Weekly Report tab, the columns fit the page, and the file name includes today's date. Then check the Sent Log tab for the new row. If all four checks pass, replace `RECIPIENTS` with the real distribution list, delete today's row from the Sent Log so the duplicate guard does not skip the second send, and run it once more.

## Common failures

- **The PDF contains every tab, not just the report:** the export URL did not receive the `gid`, or the code fell back to `getAs(MimeType.PDF)`. Check that `exportSheetAsPdf_` builds the URL with `'gid=' + sheet.getSheetId()` and that `sendReportPdf` calls `exportSheetAsPdf_`, not `getAs`.
- **HTTP 401 or 403 on the export fetch:** the OAuth token does not carry a scope the export endpoint accepts. Add a `DriveApp` reference anywhere in the project, for example a line calling `DriveApp.getRootFolder()`; Apps Script detects scopes from the code, so the reference alone adds the Drive scope when you save. Save, run the script again, accept the new Drive permission when prompted, then re-run.
- **The email arrives but the PDF is blank or cut off:** open File > Print on the report tab and look at the preview. A blank PDF usually means the print area is set to an empty range, and a cut-off PDF means columns run past the page edge. Set `FIT_TO_WIDTH` to `true` and `LANDSCAPE` to `true` for wide reports, or narrow the columns.
- **The trigger exists but the email never arrives:** open the Executions page in the editor and look for the Monday run. If there is no run at all, the trigger was created in a different project or was deleted; run `createWeeklyTrigger` again. If the run shows a failure, the error message names the cause, most often a renamed tab or an empty recipient list. If the run shows Completed but no email arrived, check the Sent Log tab: a row there means the email was sent and the problem is on the receiving side.
- **"This app isn't verified" during authorization:** it appears for every Apps Script project that Google has not reviewed, including one you wrote yourself. Click Advanced and then "Go to Email Sheet as PDF (unsafe)". Only authorize scripts you wrote or copied from a source you trust.
