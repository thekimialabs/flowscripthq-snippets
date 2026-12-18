# Snippets — Power Automate: Filter Excel Rows by Date (List Rows Present in a Table)

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-filter-excel-rows-by-date.html

Power Automate has no importable code files — this file collects the exact expressions and action settings from the tutorial so you can copy them into the right action.

## The core rule

Do not put a date comparison in the Filter Query of **List rows present in a table**. Microsoft documents only five filter functions for this action: `eq`, `ne`, `contains`, `startswith`, and `endswith`, with one filter function per column. There is no supported `ge` or `lt` date filter in that box, so `DueDate ge '2026-12-01'` fails or returns nothing. If a date comparison appears to work in one tenant or one test, do not build a production flow on it: it is outside the documented behaviour.

The working combination: set **DateTime Format** to **ISO 8601**, turn on **pagination**, use the Filter Query only for a text column such as Status, and apply the date rule in a **Filter array** action.

## Setup

- A Microsoft 365 account with Power Automate; standard connectors only.
- An .xlsx workbook in OneDrive for Business or a SharePoint document library. The Excel Online (Business) connector cannot read a file on your local computer.
- Data formatted as a real Excel table (**Insert > Table**), for example TasksTable. A plain range is invisible to the connector.
- Headers with no spaces or symbols if you plan to use Filter Query, Order By, or Select Query: those parameters support only alphanumeric column names, so `DueDate` works and `Due Date` does not.
- A date column holding real Excel dates, not text that looks like a date. Check a populated cell with `=ISNUMBER(cell)` in a spare cell: a real Excel date returns TRUE. Text dates are a common cause of empty results or a Filter array failure, because `formatDateTime` may not parse them.

## Step 1 — Read the table

Create a **Scheduled cloud flow** (or an instant flow for testing; everything after the trigger is identical), add **List rows present in a table** (Excel Online (Business)), and fill in Location, Document Library, File, and Table from the dropdowns where possible, so a renamed file does not break the flow silently later.

## Step 2 — DateTime Format, pagination, text filter

- In **Advanced parameters**, set **DateTime Format** to **ISO 8601**. Dates now arrive as values such as `2026-12-01T00:00:00.000Z`. Without this, Excel dates come back as serial numbers (for example `46000`), and comparing a serial with an ISO date string can never match.
- Filter Query for the text part only, for example `Status eq 'Open'`. Keep the date rule out of this box. No text condition: leave it empty.
- Optionally **Order By** `DueDate asc`. Only one column can be used for sorting.
- Leave **Top Count** empty. A Top Count is applied before Filter array sees the rows, so a small Top Count cuts off rows that would have matched the date rule.
- In the action's **Settings**, turn on **Pagination** and set the threshold above your expected row count, for example 5000. Without pagination the action returns up to 256 rows by default and does not warn you. Keep the threshold at or below your licence cap: 5,000 on the Low profile (which includes Microsoft 365 plans), 100,000 on higher profiles. A value above your cap may stop the flow from saving.
- Filter Query, Order By, Select Query, and Top Count are OData parameters, and Microsoft does not support them on a table with hidden columns. Unhide every table column before using those settings; if a column must stay hidden, leave those parameters empty and filter in Filter array.
- A filter applied in this action is added on top of any filter already saved in the workbook; if you apply none, workbook filters are ignored. If results look like an unexplained subset, check the file for a saved table filter. Microsoft also notes filtered or sorted data may not be fully up to date, so allow a short delay after editing the workbook before judging a test run.

## Step 3 — Filter array date expressions

Add **Filter array** (Data Operations), rename it **Rows in date range**, set **From** to the value output of List rows:

```
body('List_rows_present_in_a_table')?['value']
```

Select **Edit in advanced mode** and paste ONE of the three expressions below. Replace `DueDate` with your date column's header.

Last 30 days through today, inclusive (31 calendar dates):

```
@and(
greaterOrEquals(
if(empty(item()?['DueDate']), '1900-01-01', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')),
formatDateTime(addDays(utcNow(), -30), 'yyyy-MM-dd')
),
lessOrEquals(
if(empty(item()?['DueDate']), '1900-01-01', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')),
formatDateTime(utcNow(), 'yyyy-MM-dd')
)
)
```

Due today through 7 days ahead, inclusive (8 calendar dates):

```
@and(
greaterOrEquals(
if(empty(item()?['DueDate']), '1900-01-01', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')),
formatDateTime(utcNow(), 'yyyy-MM-dd')
),
lessOrEquals(
if(empty(item()?['DueDate']), '1900-01-01', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')),
formatDateTime(addDays(utcNow(), 7), 'yyyy-MM-dd')
)
)
```

Overdue (DueDate before today):

```
@less(
if(empty(item()?['DueDate']), '9999-12-31', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')),
formatDateTime(utcNow(), 'yyyy-MM-dd')
)
```

How to read these: `item()?['DueDate']` is the date value of the row being tested; the `?` means a missing value returns empty instead of failing the run. The `if(empty(...), ...)` guard replaces a missing, null, or empty-string date with a sentinel far outside the range, so blank rows fall out instead of breaking `formatDateTime`. Do not use `coalesce()` alone: it replaces null values, but an empty string is not null and would still reach `formatDateTime`. The overdue version uses `9999-12-31` because a blank date is missing data, not overdue. `formatDateTime(..., 'yyyy-MM-dd')` trims both sides to a plain date, so a row due today at 9 a.m. and a run at 6 a.m. still count as the same day, and `yyyy-MM-dd` strings sort in calendar order, so the comparisons work.

Time zone note: `utcNow()` is UTC. If your team is far from UTC and the flow runs near midnight, "today" can differ from the wall calendar by one day. Run the flow mid-working-day, or convert first with `convertFromUtc(utcNow(), 'Eastern Standard Time')` (Windows time zone ID, not an IANA name such as America/New_York) and use that value everywhere `utcNow()` appears.

## Step 4 — Count, check, use

- **Compose** named Match count: `length(body('Rows_in_date_range'))`. Filter array returns the array directly, so its output is `body('Rows_in_date_range')`, not a value property inside it. The wrong shape is a common cause of the "property doesn't exist" error.
- **Condition**: `length(body('Rows_in_date_range'))` is greater than 0. Email steps go in the True branch so an empty match does not send an empty report every day.
- **Create HTML table**: From `body('Rows_in_date_range')`, Columns set to Custom, map only the columns the reader needs. In each Value box use the expression editor (fx) without a leading `@`, for example Task to `item()?['Task']` and DueDate to `formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')`. Typed as plain text, those expressions appear literally in the email. The date expression is safe here because Filter array already excluded blank dates. Custom columns also keep internal fields such as ItemInternalId out of the email.
- **Send an email (V2)**: subject something countable, for example `Tasks due from 30 days ago through today: @{length(body('Rows_in_date_range'))} rows`, body set to the Create HTML table output.
- Test once, then check three numbers in the run history: rows returned by List rows, the Match count, and the rows you expect. Exactly 256 rows from a bigger table means pagination is still off; exactly 5,000 means the threshold or licence cap is the limit.
- The same Filter array output feeds an **Apply to each** loop (`body('Rows_in_date_range')`, read rows with `items('Apply_to_each')?['DueDate']`). If the source is a SharePoint list instead, the date rule belongs in the Get items Filter Query, because that connector does support date comparisons.

## Test cases (last-30-days window)

- DueDate today: included (upper bound is lessOrEquals today).
- DueDate exactly 30 days ago: included (lower bound is greaterOrEquals).
- DueDate 31 days ago: excluded.
- DueDate tomorrow: excluded from the 30-day window; included in the today-through-7-days window.
- DueDate blank: excluded, and the run does not fail.
- Status Closed, DueDate today: excluded if Filter Query is `Status eq 'Open'`.

Build these six rows in a test copy first. Boundary days are exactly where date filters go wrong.

## Going further

Exact timestamps instead of days (complete 30-day version; keep both bounds or future rows pass the lower-bound test):

```
@and(greaterOrEquals(ticks(if(empty(item()?['DueDate']), '1900-01-01T00:00:00Z', item()?['DueDate'])), ticks(addDays(utcNow(), -30))), lessOrEquals(ticks(if(empty(item()?['DueDate']), '1900-01-01T00:00:00Z', item()?['DueDate'])), ticks(utcNow())))
```

Excel does not store a time zone: the connector appends Z to the typed Excel date and time without converting from your local zone. The day-level expressions compare calendar dates, which is what you want. The ticks version compares the typed Excel time as if it were UTC, so use it only when Excel times are recorded in UTC, or convert `utcNow()` to local wall-clock time first.

Due today only:

```
@equals(if(empty(item()?['DueDate']), '1900-01-01', formatDateTime(item()?['DueDate'], 'yyyy-MM-dd')), formatDateTime(utcNow(), 'yyyy-MM-dd'))
```

Fixed reporting period: keep the greaterOrEquals/lessOrEquals structure and replace the two `utcNow()` expressions with plain dates in single quotes, for example `'2026-12-01'` and `'2026-12-31'`.

Large tables: Filter array runs inside the flow, so List rows first pulls every row that survives the text Filter Query; there is no delegation of a date rule to Excel. If the table is large and the window fixed, add a helper column, for example DueSoon with `=IF(AND([@DueDate]>=TODAY(),[@DueDate]<=TODAY()+7),"Yes","No")`, then set Filter Query to `DueSoon eq 'Yes'`. Cautions: `TODAY()` recalculates when the workbook is calculated, so test that the connector reads fresh values in your tenant, and filtered results may not immediately reflect the latest data. If either caution bites, keep the Filter array pattern, pre-filter on a text column, archive old rows, or move the data to a SharePoint list or Dataverse.

## Common failures

- **`DueDate ge '2026-12-01'` in Filter Query returns nothing:** `ge` is not one of the five documented filter functions. Move the date rule into Filter array; keep Filter Query for text conditions only.
- **Date arrives as a number like 46000:** DateTime Format is not ISO 8601, so the connector returns Excel's serial number. Set it in Advanced parameters and confirm in the raw outputs that DueDate looks like `2026-12-01T00:00:00.000Z`. If you cannot change the setting, convert instead: `if(empty(item()?['DueDate']), '', addDays('1899-12-30', int(float(item()?['DueDate'])), 'yyyy-MM-dd'))`. The `float()` step handles serials that arrive as text or carry a time fraction; `int()` keeps the whole-day part. Prefer the ISO 8601 setting.
- **Flow only sees 256 rows:** the default return size. Turn on Pagination with a threshold above your table size, and check Top Count is empty.
- **Filter array returns zero rows when matches exist:** check in order: header in the expression matches the table header exactly including capitalisation; date cells are real Excel dates, not text; DateTime Format is ISO 8601 in the raw outputs; no saved workbook filter or text Filter Query is removing rows first. Test by widening the range to 3650 days: if rows appear, the structure is correct and the range logic is the problem.
- **`Date eq today` in Filter Query:** treat as unreliable. `eq` compares text, and what the connector holds changes with the DateTime Format setting (serial `46000` by default, full timestamp with ISO 8601); a plain `2026-12-01` matches neither. Use the exact-date Filter array expression above.
- **Header with a space, like Due Date:** fine in Filter array (`item()?['Due Date']`), not allowed in Filter Query, Order By, or Select Query. Renaming the header to DueDate is the cleaner fix.
