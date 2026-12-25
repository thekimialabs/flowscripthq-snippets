# Snippets — Power Automate: Send an Email When a New Excel Row Is Added

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-send-email-new-excel-row.html

Power Automate has no importable code files — this file collects the exact expressions and action settings from the tutorial so you can copy them into the right action.

## The core rule

There is no Excel row trigger in Power Automate. The Excel Online (Business) connector has actions only, no triggers at all. Tutorials that tell you to pick an Excel "When a row is added, modified or deleted" trigger are describing the Microsoft Dataverse connector, not Excel.

The working pattern: trigger on the file changing in SharePoint, read the table, email only the rows that have not been emailed yet, then stamp those rows so they are never emailed twice.

## The flow at a glance

1. Trigger: SharePoint, **When a file is created or modified (properties only)**, with a trigger condition so it fires only for your workbook.
2. **List rows present in a table** (Excel Online (Business)) with Filter Query `EmailSent eq ''`, so only rows not yet emailed come back.
3. **Apply to each** row: **Send an email (V2)** from Office 365 Outlook to the address in the row.
4. **Update a row** writes the current time into EmailSent, removing the row from the next run.

Step 4 changes the file, which fires the trigger again. That second run finds no blank EmailSent rows and ends without sending anything. The self-limiting loop is normal; concurrency control (Step 2) serializes the runs so they cannot read the same blank rows at the same time.

## Setup

- A Microsoft 365 account with Power Automate, SharePoint, and Outlook. Connections run as the flow owner, so that account needs edit access to the workbook and library, and emails send from that account's mailbox unless you use a shared mailbox action.
- An .xlsx workbook (25 MB or smaller, the connector limit) in a SharePoint document library or OneDrive for Business. A desktop file cannot be read.
- Data formatted as an Excel table. The connector reads tables only, never plain ranges.
- Two control columns: a unique **ID** column and an **EmailSent** column that starts blank. Use names with no spaces for control columns, because the Filter Query only supports alphanumeric column names.
- Standard connectors only; no premium licence required. Tenant policy can still change this (a Managed Environment can require qualifying Power Automate coverage even for standard connectors).

## Step 1 — Prepare the table

Columns at minimum: ID (unique per row), Customer, Email, EmailSent, plus your business columns. Select the data including headers, **Insert > Table**, tick **My table has headers**, then rename the table on **Table Design** (for example Orders). The flow selects the table by this name. Leave EmailSent blank on rows you still want emailed; type `Skip` in EmailSent for rows that must never be emailed. Save in the SharePoint library.

First-run warning: the flow emails every row with a blank EmailSent, including rows already in the table before you built the flow. A tracker with 200 historical rows sends 200 emails on the first save. Stamp or type Skip for every existing row that must not be emailed before turning the flow on, then test with one new row.

ID warnings: IDs must be unique, because Update a row updates only the first matching row; a duplicated ID stamps the wrong row and the real row gets emailed again. Do not generate IDs with a formula that recalculates when rows are added; a shifting ID breaks the update step. Type the IDs, or paste them as values.

## Step 2 — Trigger on the file

**Create > Automated cloud flow**, trigger **When a file is created or modified (properties only)**. Depending on designer version the related trigger may appear as "When an item or file is modified". Pick the version that watches a library or folder, not "When a file is created (properties only)", which ignores later edits. Set Site Address, Library Name, and Folder if the workbook sits in one.

Restrict the trigger to your one workbook. On the trigger card open **Settings**, under **Trigger Conditions** add (using your file name):

```
@equals(triggerBody()?['{FilenameWithExtension}'], 'Orders.xlsx')
```

In the same Settings panel, turn on **Concurrency Control** and set **Degree of Parallelism** to 1. This is the first duplicate-email guard: if two people save rows a minute apart, two runs could otherwise read the same blank EmailSent rows simultaneously and both send. With parallelism 1, runs queue and the second run finds nothing left to send.

One limit to note before saving: Microsoft states trigger concurrency for a SharePoint trigger cannot be switched off again in the designer; trying returns a `CannotDisableTriggerConcurrency` error. Removing it later means exporting the flow and editing its JSON, or rebuilding the trigger.

## Step 3 — Read only un-emailed rows

**List rows present in a table** (Excel Online (Business)): Location SharePoint Site, the library in Document Library, File Orders.xlsx, Table Orders. In **Advanced parameters**:

- Filter Query:

```
EmailSent eq ''
```

- **DateTime Format**: ISO 8601. Without this, date columns arrive as serial numbers such as 46016 and your email shows the number.

In the action **Settings**, turn on **Pagination** with a threshold above your expected waiting rows, for example 500. Without pagination the action returns at most 256 rows; if someone pastes 400 rows at once, the rest wait for the next file change.

Limitation: Microsoft notes data may not be up to date when filtering or sorting is used in List rows, so a brand-new row can occasionally be missed on the first run and picked up on the next file change. The scheduled variant below re-checks on a timer and catches anything missed.

## Step 4 — Email each row, then stamp it

**Apply to each** over the value output of List rows. Inside the loop, a **Condition** to skip rows with no usable email address (blank, missing, or spaces only, including half-typed rows; they keep a blank EmailSent and are emailed once the address is filled in):

- Left value: `empty(trim(coalesce(items('Apply_to_each')?['Email'], '')))`
- Operator: is equal to
- Right value: the expression `false`

The expression assumes the loop kept its default name, Apply to each.

In the **If yes** branch, **Send an email (V2)** from Office 365 Outlook (not the generic Mail connector). To: the Email dynamic content. Subject from row values, for example:

```
New order @{items('Apply_to_each')?['ID']} for @{items('Apply_to_each')?['Customer']}
```

Body starting point (replace fields with your columns):

```
Hello @{items('Apply_to_each')?['Customer']},
A new row was added for order @{items('Apply_to_each')?['ID']}.
Order total: @{items('Apply_to_each')?['OrderTotal']}
Status: @{items('Apply_to_each')?['Status']}
Open the tracker: paste the SharePoint link to Orders.xlsx here
```

Column names with spaces keep the space inside the brackets, for example `items('Apply_to_each')?['Order Total']`; spaces only break the Filter Query, not expressions. Format date columns instead of printing the raw ISO 8601 value, for example `@{formatDateTime(items('Apply_to_each')?['DueDate'],'MM/dd/yyyy')}`, only when the date cell is always filled, because formatting a blank value fails the run.

Variants: if every new row goes to the same person or team, type that fixed address in To and remove the blank-Email check. To send from a shared mailbox, use **Send an email from a shared mailbox (V2)** and set Original Mailbox Address.

Still in the If yes branch, after the email, **Update a row** (Excel Online (Business)), same location, library, file, table. Key Column `ID`, Key Value the ID dynamic content from the loop item. The Key Column name is case-sensitive and must match the table header exactly; keep ID values one consistent type. In the EmailSent field, use the expression editor (fx) and enter:

```
utcNow()
```

Confirm so it is stored as an expression token, not plain text. Leave every other field blank; blank fields are not updated.

Order matters: send first, stamp second. If the stamp ran first and the email then failed, the row would look emailed and never be retried. Send-then-stamp leaves EmailSent blank on failure so the next run tries again. The stamp is a timestamp, not the word Yes, so the table answers "was this emailed, and when?".

## Step 5 — Test

1. Save the flow, add one test row with your own email and blank EmailSent, save the workbook.
2. Wait a few minutes. The SharePoint file trigger polls, and Microsoft states an Excel file may be locked for update or delete for up to 6 minutes after the connector last used it. Simultaneous manual edits and connector writes are not supported, and Update a row can fail while someone is editing.
3. Check the inbox, then the table: EmailSent should hold a timestamp.
4. Run history: expect at least two runs. The first sends and stamps; a later run starts because the stamp modified the file, finds zero waiting rows, and ends. Autosave and multiple stamp updates can create extra no-op runs. Extra runs with only one email sent are correct.
5. Edit an unrelated cell and save: a run starts, finds no blank EmailSent rows, sends nothing. Old rows are never re-emailed.
6. If the first test sends nothing, read the run history before changing anything: the List rows output separates a trigger problem (no run) from a filter problem (run, zero rows) from an email problem (rows returned, email action failed).

## Variations

Microsoft Forms intake: skip the file trigger. Trigger **When a new response is submitted**, **Get response details**, then **Add a row into a table** and **Send an email (V2)** from the response values; near-instant because the submission is the trigger. If you also keep the file-triggered flow, write the current time into EmailSent in the Add a row step, or the file flow emails the same row again.

Scheduled safety net: copy the flow, replace the trigger with **Recurrence** every 15 minutes, keep everything else. It catches rows the file trigger missed. But trigger concurrency serializes runs within one flow only, not the scheduled copy against the file-triggered flow, so both can read the same blank row and both send before either stamps. For strict safety run only one design, or accept a small duplicate risk.

OneDrive instead of SharePoint: trigger **When a file is modified (properties only)** (OneDrive for Business), select the folder holding the workbook, set Location to OneDrive for Business in both Excel actions. That trigger is folder-based, so other file edits in the folder can start no-op runs, and it does not fire when the workbook is first created. Filter, loop, and stamp stay identical.

Status-gated alerts: keep the Filter Query to the single EmailSent condition and add a Condition inside the loop, for example Status equals Approved. Excel filtering supports only eq, ne, contains, startswith, endswith, one function per column.

One summary email instead of per-row: pass the filtered rows to **Create HTML table**, send one email with that table, then run a second Apply to each over the same rows to stamp EmailSent. Keep send before the stamp loop, for the same retry reason.

Failure alerts: add a parallel branch after the loop with **Configure run after** set to failed, sending yourself the run link.

## Common failures

- **Same row emailed twice:** four usual causes. Concurrency control off, so two runs read the same blank rows (set Degree of Parallelism to 1). ID not unique, so Update a row stamped a different row. Someone cleared the EmailSent cell, correctly making the row eligible again. Email sent but Update a row failed afterwards (for example file locked), so the row stayed blank and was emailed again later. Check run history timestamps to see which case you have.
- **Flow runs but List rows returns zero rows:** Filter Query must be `EmailSent eq ''` with two single quotes and the exact column name (alphanumeric only, hence EmailSent not Email Sent). Confirm EmailSent is really blank (a space is not blank) and List rows points at the same file and table you edited. Check no filter is applied inside the workbook, because a Filter Query stacks on top of existing Excel filters. Filtered reads can lag; save again or wait for the next change.
- **Speed:** minutes, not seconds. The file trigger polls, the connector may lock the file for up to 6 minutes after use, and Add a row / Update a row / Delete a row changes can take up to 30 seconds to take effect after a successful response. For near-instant per-record notification, move the data to a SharePoint list, which has real item triggers.
- **Edited rows:** emailed only if EmailSent is blank. Once stamped, edits never re-send, by design. Excel gives the flow no record of what changed, so an email-on-every-edit requirement belongs on a SharePoint list with When an item is created or modified.
