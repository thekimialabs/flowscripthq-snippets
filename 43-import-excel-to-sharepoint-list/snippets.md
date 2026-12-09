# Snippets — Power Automate: Import Excel to SharePoint List (Table Method)

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-import-excel-to.html

Power Automate has no importable code files — this file collects the exact expressions, action settings, and filter queries from the tutorial so you can copy them into the right action.

## Setup

A SharePoint site where you can create a list, and an **.xlsx** workbook stored in OneDrive for Business or in a SharePoint document library. The file must contain a formatted Excel Table, not just a range of cells: click inside the data, Insert > Table, tick **My table has headers**, then rename the table on the Table Design tab (the example uses **Employees**). The example file has five columns: EmployeeID (text), FullName (text), Department (choice), Email (person), and StartDate (date). Change the column names and the Step 4 mapping, and the same flow works for any table.

No premium licence needed: every connector in this flow is standard.

## Step 1 — Format the Excel data as a table

Before building anything, check the data: one header row at the top, one record per row, no blank rows inside the data, no merged cells, and no totals row at the bottom (a totals row becomes a list item with the word "Total" in it). Keep headers short and free of special characters: FullName maps more cleanly than Full Name, and headers with slashes or brackets cause trouble in expressions. Save the workbook, then upload it to a SharePoint document library if it is not there already. The example uses **Employees.xlsx** in the site's default Documents library.

## Step 2 — Create the SharePoint list with matching columns

Create a blank list named **Employees**. The default Title column is already there: rename it to **FullName** (list settings > click Title > rename), since the person's name is the natural title of each item, or keep Title and map the name column to it in Step 4. Then add one column per Excel column, matching the data types:

- **EmployeeID** — Single line of text. Use text, not number, for IDs: a leading zero in an ID like 00421 survives as text and is stripped as a number.
- **Department** — Choice, with the same values as the spreadsheet (for example Finance, Operations, HR). The flow writes the exact text, so a value in the file that is not in the choice list fails the row.
- **Email** — Person, single selection. The flow writes the email address, and SharePoint resolves it to the person.
- **StartDate** — Date and Time, date only.

Create the list empty, with no test rows. Testing happens in Step 5 on a copy of the file, so the real list stays clean until the full run.

## Step 3 — Build the flow that reads the Excel rows

Create an **Instant cloud flow** named **Import Employees from Excel** with a **Manually trigger a flow** trigger (it takes no inputs here: the file and table are fixed in the actions below). Add the **Excel Online (Business)** action **List rows present in a table** and fill in:

- **Location:** your SharePoint site (or OneDrive for Business, if the file lives there).
- **Document Library:** Documents.
- **File:** Employees.xlsx, from the file picker.
- **Table:** the Employees table. If the table does not appear, the file has no formatted table: go back to Step 1.

**Fix the setting that silently breaks large imports.** The List rows action returns only **256 rows by default, with no warning**. A 400-row file imports 256 items and reports success, and nobody notices the missing 144 until someone counts the items. Open the action's **...** menu, choose **Settings**, and under **Networking** turn **Pagination** on, then set the **Threshold** to the number of rows your file actually has, up to 100,000. Save the flow and run it once now, before adding the Create item step: open the run history, expand the List rows outputs, and check the row count matches the file.

## Step 4 — Loop over the rows and create one item per row

Add a **Control > Apply to each** action. For its input, select **value** from the List rows step. This is the array of rows. Do not select **body** from List rows: body is the whole response object, not an array, so Apply to each fails outright when its input is not an array.

Inside the loop, add a SharePoint **Create item** action. Set **Site Address** to your site and **List Name** to Employees. The action now shows one field per list column. Map each one to the matching dynamic content from List rows, following the type rules below. The dynamic content picker lists the table headers, so each field maps to the header of the same name.

| Column type | How to map it | What goes wrong otherwise |
|---|---|---|
| Single line of text | Select the header directly | Nothing: text maps as-is |
| Number | Select the header directly | A header with text in a number field fails the row |
| Choice | Select the header directly; the value must match a choice exactly | A value missing from the choice list fails the row |
| Person | Put the header in the **Claims** sub-field of the person column; the cell must hold an email address | A display name instead of an email fails to resolve, and the row fails |
| Date | Use the Expression tab (see below) | A blank date cell writes an invalid date and fails the row; a raw value can arrive as an Excel serial number instead of a date |

**Date expression** (Expression tab, in the date field):

```
if(empty(items('Apply_to_each')?['StartDate']), null, formatDateTime(items('Apply_to_each')?['StartDate'], 'yyyy-MM-dd'))
```

List rows usually returns dates as ISO strings, which formatDateTime handles. But a date cell formatted as General in Excel can arrive as a serial number instead, for example 46023 for 2026-01-01. If your StartDate column fills with numbers instead of dates, use this expression instead:

```
if(empty(items('Apply_to_each')?['StartDate']), null, addDays('1899-12-30', int(float(items('Apply_to_each')?['StartDate'])), 'yyyy-MM-dd'))
```

Excel counts days from 30 December 1899, so adding the serial number to that date reconstructs the real one. There is a simpler option when the serial-number problem is the only date issue: open the List rows action's advanced options and set **DateTime Format** to **ISO 8601**, which makes the connector return dates as ISO strings instead of serial numbers, and the plain formatDateTime expression above works. Use the addDays expression only when the format setting does not fix it, or when the file mixes date formats.

Lookup columns are the one type the table above does not cover: a lookup column takes the ID of the related item, not its display text, so the file needs an ID column for it. Multi-select choice and person columns cannot be written by a single Create item field; use single-select columns for the import, or join the values into text first.

Two behaviours to expect. First, the loop is slow: Create item makes one SharePoint call per row, roughly one row per second, so 400 rows take about seven minutes. That is normal. Second, the loop runs one row at a time by default. You can raise the Apply to each concurrency setting (action Settings > Concurrency Control) to a modest level, for example 10 parallel branches, to speed up a large import; only very high parallelism risks triggering SharePoint throttling (429 errors), so raise it in small steps and watch the run history.

## Step 5 — Test on three rows, then run the full import

Never run the first import against the real list with the full file. Make a copy of the workbook with only three rows, upload it as **Employees-Test.xlsx**, and point the List rows action at the test file. Save the flow, click **Test**, choose **Manually**, and run it. Open the Employees list: three items should be there, with the right department, the right person, and the right start date on each.

Check the run history before anything else. A green run with wrong data is worse than a failed run, because it looks finished. Open one item and compare every field against the spreadsheet row. If a choice column is blank, the file value does not match the choice list exactly. If the person column is blank, the cell holds a name instead of an email. If the date is a number, use the serial-number expression from Step 4.

Once the three test rows are right, delete them from the list, point the List rows action back at the real Employees.xlsx, save, and run the flow for real. When it finishes, compare the item count in the list against the row count in the file. If they differ, the run history shows exactly which rows failed and why.

## Step 6 (optional) — Skip rows that are already in the list

Re-running the flow after a partial failure, or running it twice by accident, creates duplicate items unless you guard against it. The guard is a check inside the loop, before Create item, using the EmployeeID as the key. It costs one extra SharePoint call per row, so use it only when re-runs are likely, not on a clean first import.

Inside the **Apply to each** loop, before Create item, add a SharePoint **Get items** action on the Employees list with this **Filter Query**:

```
EmployeeID eq '@{items('Apply_to_each')?['EmployeeID']}'
```

One trap in that filter: OData uses the column's **internal** name, not its display name. A column created as EmployeeID keeps that internal name, but a column you renamed later does not: rename Title to FullName and the filter still needs Title. If the filter returns nothing when the row plainly exists, open List settings, click the column name, and read the internal name from the end of the page URL.

Set **Top Count** to **1**: one match is enough to know the row exists. Then add a **Condition** that tests whether the Get items output is empty, using the expression:

```
length(outputs('Get_items')?['body/value']) is equal to 0
```

Move the Create item action into the **If yes** branch. Rows already in the list are skipped; new rows are created. The OData syntax for that filter, including the quoting rules for text, numbers, and dates, is covered in the guide to Power Automate Get items filter query. If your file has no unique ID column, add one before importing: a duplicate check without a key column cannot tell two people with the same name apart.

**Update the existing item instead of skipping it.** Skipping is right for a one-off re-run, but a weekly import usually needs to update changed rows, not ignore them. Add a SharePoint **Update item** action in the **If no** branch of the same Condition. Set **Id** to the ID of the item Get items found, using the expression:

```
outputs('Get_items')?['body/value'][0]?['ID']
```

then map the fields exactly as in Create item. Now each row either creates a new item (If yes) or updates the matching one (If no): the flow becomes a true upsert, and re-importing the same file keeps the list in sync instead of either duplicating rows or ignoring changes.

## Method 2 — Import a raw CSV file instead

Some exports arrive as raw .csv files you cannot reformat into an Excel Table, for example a nightly dump from an old HR system. The List rows action cannot read a .csv at all, so this method parses the text with expressions instead. It is the fallback, not the first choice: it breaks if any field contains a comma, so use Method 1 whenever the file is an .xlsx you control.

Build a manual flow with these actions, in order:

1. **SharePoint > Get file content**, pointing at the .csv file in the document library. Leave **Infer Content Type** set to **Yes** (the default), so the file arrives as plain text.
2. **Data Operation > Compose** with this expression, which strips carriage returns, splits the file text into one array entry per line, and drops the first entry, the header row:

```
skip(split(replace(body('Get_file_content'), decodeUriComponent('%0D'), ''), decodeUriComponent('%0A')), 1)
```

If a run shows the body as a `{"$content": ...}` object instead, use this expression in the Compose action:

```
skip(split(replace(base64ToString(body('Get_file_content')?['$content']), decodeUriComponent('%0D'), ''), decodeUriComponent('%0A')), 1)
```

3. **Apply to each** over the Compose outputs. Inside the loop, add a **Compose** with this expression to split one line into fields:

```
split(items('Apply_to_each'), ',')
```

4. **SharePoint > Create item** inside the loop, mapping each field by position: `outputs('Compose_1')?[0]` for the first column, `?[1]` for the second, and so on. (If your Compose action has a different name, use its actual name in place of Compose_1.)

Skip empty lines with a Condition that tests whether the line is blank before Create item, or the trailing newline at the end of the file creates one empty item. And remember the comma rule: a field like Smith, John splits into two fields and shifts every column after it. If your CSV has commas inside fields, convert it to .xlsx and use Method 1. If converting is not possible, change the export delimiter to a pipe character (|) and replace the comma in the split expression in item 3 with a pipe: `split(items('Apply_to_each'), '|')`.

## Going further

- **Run the import automatically when a file arrives.** Duplicate the flow and change its trigger to the SharePoint **When a file is created or modified (properties only)** trigger, pointed at the Documents library. Use the trigger's **Identifier** dynamic content as the **File** in the List rows action, so the flow reads whichever file just landed instead of a fixed one. If the file does not arrive in SharePoint but sits in a fixed location, use a **Recurrence** trigger instead and run the same flow on a schedule, for example every Monday at 7am. Keep the manual flow as well: the automatic copy handles the weekly file, the manual copy handles one-off imports.
- **Handle lists over 5,000 items.** An import that pushes a list past 5,000 items can hit the SharePoint list view threshold on later reads. The guide on getting more than 5,000 SharePoint items with Get items covers Top Count, pagination, and ID batching, and the same threshold rules apply to the Get items check in Step 6: filter on an indexed column, or the check fails on a large list.
- **Know the size limit before a big import.** Pagination lifts List rows to 100,000 rows, but the loop still creates one item per call at roughly one row per second, so a 5,000-row file takes around 80 minutes at the default one row per second. For files above a few thousand rows, raise the Apply to each concurrency from Step 4 first, and split anything approaching 100,000 rows into several files run in sequence.

## Common failures

- **The flow imports only 256 rows:** List rows present in a table returns 256 rows by default. Open the action's Settings, turn on Pagination under Networking, and set the Threshold to your row count, up to 100,000. Without pagination the flow reports success and silently drops the rest, so always verify the imported count against the file's row count.
- **List rows says the table is not found:** three usual causes. First, the data is a plain range, not a table: select the range and use Insert > Table, as in Step 1. Second, the file picker is pointing at a different copy of the workbook than the one you formatted; the file in SharePoint and the file on your desktop are not the same file until you upload it. Third, the table was renamed after the flow was built: reopen the List rows action and re-select the table.
- **Some rows fail with an invalid choice value:** a choice column value in the file does not match the choice list exactly, including case and spacing. finance does not match a choice labelled Finance. Check the failed iteration in run history: the error names the value. Fix the spreadsheet or add the missing value to the choice column, then re-run only the failed rows.
- **The person column is blank after the import:** the cell holds a display name instead of an email address. The person column resolves by email, so the file must contain the address SharePoint knows, for example ana@company.com. A name that matches nobody, or a name that matches two people, does not resolve. Fix the file and re-run.
- **Dates arrive as numbers like 46023:** the date cells are formatted as General, so the Excel connector returns the serial number instead of a date. Use the addDays expression from Step 4, or format the date column as Date in Excel before importing, which is the simpler fix when you control the file.
- **Re-running creates duplicates:** that is expected without the Step 6 guard. Add the Get items check and Condition from Step 6, or the upsert variant, before re-running.
