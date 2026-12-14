# Snippets — Power Automate: Update an Excel Row When a SharePoint Item Changes

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-update-excel-row-when.html

Power Automate has no importable code files — this file collects the exact expressions, action settings, and trigger conditions from the tutorial so you can copy them into the right action.

## Setup

A Microsoft 365 account with access to SharePoint and Power Automate; both connectors are standard, so no premium licence is needed. The account used by the flow connections needs read access to the SharePoint list and edit access to the Excel workbook, which must be stored in OneDrive for Business or a SharePoint document library. A workbook on your desktop cannot be reached by the flow.

The workbook must contain a formatted Excel Table, not a plain range, and one column must hold a value that is unique for every row and identical to a column in the SharePoint list. The example: SharePoint list **Assets** with columns AssetID (text), Title, Status (single-select choice), Owner (single person), and DueDate (date); workbook **Asset-Register.xlsx** in a SharePoint document library, with a table named **Assets** using the same five headers. The key is AssetID, a short text code like AST-1042. The list's built-in ID can serve as the key if the workbook already contains those IDs, but a business code you control is safer because it survives exports, imports, and list rebuilds.

Seed the workbook first: this flow only writes a row when an item is created or edited, so untouched existing items never reach Excel. Export the list once, or copy current IDs and values into the table, then let the flow maintain it.

One warning: this flow makes SharePoint the authoritative copy. Manual workbook edits get overwritten by the next list edit, so decide which side owns the data first.

## Step 1 — Prepare the Excel table and the key column

Check the data first: one header row, one record per row, no blank rows inside the data, no merged cells, no totals row. Click anywhere in the data, go to **Insert > Table**, tick **My table has headers**, and click OK. Rename the table on the **Table Design** tab from Table1 to Assets.

Now check the key column, because the whole flow depends on it. Every AssetID must appear exactly once in the table and match the list character for character. Three mismatches cause most failures: leading zeros (the number 421 does not match the text 00421, so store IDs as text on both sides), trailing spaces from copy and paste, and duplicates, where Update a row updates only one matching row and leaves the other stale with no error.

Keep headers short and free of special characters: DueDate maps cleanly in the designer; Due date (revised) does not. Matching the SharePoint column names makes the field mapping in Step 3 easier to check.

## Step 2 — Create the flow with the SharePoint trigger

Create an **Automated cloud flow** named **Sync Asset Status to Excel**, select the SharePoint trigger **When an item is created or modified**, and set **Site Address** to your site and **List Name** to Assets.

Two trigger details matter. First, this trigger polls the list rather than reacting instantly; on standard Microsoft 365 plans the check runs every few minutes, so an edit can take several minutes to reach Excel. Second, it fires on every create and edit. For a busy list, add a trigger condition so the flow only runs for the items you want to sync: open the trigger's **...** menu, choose **Settings**, and under **Trigger Conditions** add an expression such as:

```
@not(equals(triggerBody()?['Status']?['Value'], 'Draft'))
```

Trigger conditions use the column's internal name, the same rule as the Get items filter query.

## Step 3 — Add Update a row and map the SharePoint fields

Add the **Excel Online (Business)** action **Update a row** and fill in the location fields first:

- **Location:** your SharePoint site (or OneDrive for Business, if the workbook lives there).
- **Document Library:** Documents, or the library holding the workbook.
- **File:** Asset-Register.xlsx, from the file picker.
- **Table:** Assets. If the table does not appear, the workbook has no formatted table; go back to Step 1.
- **Key Column:** AssetID.
- **Key Value:** the AssetID dynamic content from the trigger.

The action now shows one field per table column. Map each column to the matching trigger value, following the type rules below. Leave the AssetID field itself mapped to the trigger's AssetID as well, so the key stays written in the row.

| SharePoint column type | What to insert in the Excel field | What goes wrong otherwise |
|---|---|---|
| Single line of text | The column's dynamic content directly | Nothing. Text maps directly. |
| Choice | The **Status Value** dynamic content (the entry ending in Value) | An expression that returns the whole Status object, without /Value, cannot be written into a cell |
| Person | The **Owner Email** dynamic content, if the Excel column holds addresses; Owner DisplayName if it holds names | The Owner object itself cannot be written into a cell |
| Date and Time | An expression (see below) | A raw timestamp writes a long date-time string into the cell; a blank date can fail the run |
| Number | The column's dynamic content directly | If the source column is text that merely looks numeric, the value can land in Excel as text and break formulas that expect numbers; use a real Number column in SharePoint |

**Date expression** (Expression tab, in the DueDate field):

```
if(empty(triggerBody()?['DueDate']), null, formatDateTime(triggerBody()?['DueDate'], 'yyyy-MM-dd'))
```

For a multi-select choice column, add a **Select** action before Update a row that maps each selected value to its Value, then write this into the Excel field so the cell holds one comma-separated text value:

```
join(body('Select'), ', ')
```

A multi-person column works the same way: Select over the person column, map each entry to `item()?['Email']` (or `item()?['DisplayName']`), and join the result.

One behaviour to know before you test: fields you leave empty in Update a row are not written, so the existing cell value stays as it is. That is convenient when you sync only two columns out of ten. It also means this flow cannot clear a cell when a SharePoint field is cleared; the old Excel value remains. If clearing matters, write an explicit placeholder such as a single space or the word None through an expression like this, and accept that the cell holds a placeholder instead of being truly empty:

```
if(empty(triggerBody()?['Owner']?['Email']), 'None', triggerBody()?['Owner']?['Email'])
```

Never map a value into a table column that holds a formula: the write replaces the formula with a fixed value.

## Step 4 — Add a new Excel row when no match exists

Update a row fails when the key value is not in the table, which happens the first time a brand-new list item appears. Without a fallback, every new item produces a failed run and no Excel row.

The fix is a second action that runs only when the update fails. Add an **Excel Online (Business)** **Add a row into a table** action below Update a row, pointing at the same file and table, with the same field mapping. Open its run-after settings (**...** menu, **Configure run after**; in the current designer, select the action and open **Settings**), untick **is successful**, tick **has failed**, and click Done. Leave **has timed out** unticked: a timeout can mean the update actually landed, and adding a row then creates a duplicate. This update-or-insert pattern, an upsert, keeps the workbook complete without a separate import.

Be careful with one side effect: Add a row also runs when Update a row fails for another reason, such as a value that does not fit the column, which can duplicate an existing asset's row. A locked workbook usually fails both actions, so it produces failed runs rather than duplicates. Keep manual editing of the workbook to a minimum while the flow is active: simultaneous manual edits, in Excel for the web or on the desktop, are not supported alongside connector writes and can cause lock errors. A checked-out file blocks the flow until it is checked in.

## Step 5 — Test with one edit, one new item, one bad key

Save the flow, then run three tests. First, edit the Status of an existing asset, wait for the trigger to poll, and check the workbook row shows the new status, with Update a row successful and Add a row skipped in the run history. Second, create an asset with a fresh AssetID: Update a row should fail, Add a row should run, and the new row should appear at the bottom of the table. Third, edit an item whose AssetID has a deliberate typo (AST-1042 in the list, AST-1024 in Excel): the flow adds a second row instead of updating the first, the duplicate behaviour to watch for in production.

Check the run history after each test, not just the workbook: a green run that updated the wrong row looks finished. Confirm the Update a row outputs carry the AssetID you edited.

## Going further

- **Sync only when a specific column changes.** The trigger fires on any edit, so a typo fix rewrites the Excel row too. On a busy list, set the trigger's concurrency control to **1** (trigger Settings, Concurrency Control) so simultaneous runs queue instead of colliding in one workbook. To go further, add **Get changes for an item or a file (properties only)** after the trigger, with **Id** set to the trigger's ID, **Since** to the Trigger Window Start Token, and **Until** to the Trigger Window End Token; a Condition on **Has Column Changed: Status** then stops the flow when the status did not move. It relies on list versioning, so confirm versioning is on under List settings. Trade-off: Owner or DueDate edits alone will not sync until the status next changes.
- **Rebuild the whole workbook on a schedule.** A row-by-row sync cannot fix rows deleted from the list, because this trigger does not fire on deletions. A separate flow using the **When an item is deleted** trigger and the Excel **Delete a row** action can handle that, or pair the sync with a weekly rebuild that exports the full list to a fresh workbook.
- **Keep an audit trail.** Add a LastSynced column mapped to `utcNow('yyyy-MM-dd HH:mm')` in both actions, so disagreements show when the row last moved.

## Common failures

- **Update a row fails with 'No row was found':** the Key Value from the SharePoint item does not exist in the Key Column of the table. Check for leading zeros stripped on one side, trailing spaces, and plain typos in the ID. If the item is genuinely new, the Add a row fallback from Step 4 handles it; if the row should already exist, fix the ID mismatch rather than letting the flow add a duplicate.
- **The flow updates the wrong row:** the key column contains duplicates, and Update a row writes to only one of the matching rows. Sort the Excel table by the key column and look for repeated IDs. The fix is to clean the data, not to change the flow: make the ID unique in both the list and the table, and consider enforcing unique values on the SharePoint column in list settings so duplicates cannot be created again.
- **The Status cell is blank after the update:** you used the Status object instead of Status Value. The dynamic content picker offers Status Value, not the whole Status object, and the cell needs that Value entry, the plain text of the choice. The same applies if you write an expression manually: `triggerBody()?['Status']` returns an object, `triggerBody()?['Status']?['Value']` returns the text. Person columns follow the same rule: pick Email or DisplayName, not the whole person object.
- **The Excel date shows a long timestamp or a number:** a raw SharePoint date arrives as a full timestamp, so format it with the formatDateTime expression from Step 3. A plain number such as 46023 means a date serial value reached a cell formatted as General; format the column as Date in the workbook so it displays as a date. If DueDate carries a time as well as a date, wrap the value in convertTimeZone first, because SharePoint stores date-times in UTC and formatting the raw value can shift the date by a day.
- **The change takes several minutes to reach Excel:** the SharePoint trigger polls the list instead of reacting instantly, and on standard plans the interval is a few minutes. The run history shows when the flow actually started. If edits routinely take much longer, check that the flow is turned on and that no earlier run is stuck retrying against a locked workbook.
- **The run fails saying the file is locked:** the Excel connector locks the workbook while it writes, and the file can stay locked for several minutes after the last connector use. Simultaneous manual editing is not supported alongside connector writes. Close the workbook, wait a few minutes, and resubmit the run. If locks recur on a busy list, set the trigger concurrency control to 1 as described under Going further.
