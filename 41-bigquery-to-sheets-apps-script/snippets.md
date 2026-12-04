# Snippets — Apps Script: Run a BigQuery Query and Write Results to Sheets

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-run-bigquery-query-and.html

Copy `Code.gs` into the Apps Script editor bound to your spreadsheet (Extensions > Apps Script). The script runs a BigQuery query, polls the job until it completes, and writes the column headers and all result rows to a sheet with one `setValues` call. Change only the `PROJECT_ID` value in `CONFIG` to your Google Cloud project ID.

## Setup

A Google Cloud project to run the query in. If you already have one, use it; if not, create one at console.cloud.google.com (New Project, no billing account needed for the public-data query in this guide). Link that project to your script: in the Apps Script editor, open Project Settings, and under Google Cloud Platform (GCP) Project click **Change project** and paste the project number. Use the same Google account in the console as the one that owns the sheet.

Add the BigQuery service: in the editor, click **+** next to **Services**, select **BigQuery API**, and click **Add**. This makes the `BigQuery` object available in your code and enables the BigQuery API in the project. If you skip this step, the script fails at the `BigQuery.Jobs.query` call with `ReferenceError: BigQuery is not defined`.

The full script is in `Code.gs`. Its parts:

- `CONFIG` — project ID, the query, the results sheet name (`BigQuery Results`), and the log sheet name (`Run Log`).
- `onOpen()` — adds a **BigQuery** menu with a "Run query now" item.
- `runBigQueryToSheet()` — runs the query as an asynchronous BigQuery job and polls for completion with exponential backoff (up to about four minutes), throws if the job fails or does not finish in time, collects all result pages, then writes and logs.
- `collectRows(queryResults, out)` — appends each row's cell values to the output array. BigQuery omits the value entirely for NULLs, so it tests for undefined as well as null and writes an empty string.
- `writeResults(headers, rows)` — creates the results tab if needed, clears it, writes headers plus rows in a single `setValues` call, bolds the header row, and freezes row 1. Note `sheet.clear()` also wipes formatting, so any manual formatting you add to the results tab disappears on the next run; put formatting that must survive in the code, or format a separate tab that reads from this one.
- `logRun(rowCount)` — appends one row (time, rows written) to the Run Log tab.

## The example query

```sql
SELECT word, SUM(word_count) AS total
FROM `bigquery-public-data.samples.shakespeare`
GROUP BY word ORDER BY total DESC LIMIT 50
```

It counts words in Google's free public Shakespeare dataset and returns the 50 most common words, so the guide needs no billing account. The first five rows should read `the`, `I`, `and`, `to`, `of`, in that order, and the total for `the` should be a five-figure number.

## Limits

- An Apps Script run stops after 6 minutes, so this pattern fits result sets you can write in one batch, not million-row dumps. Aggregate in SQL and use `LIMIT` so the script writes hundreds or thousands of rows, not hundreds of thousands.
- The BigQuery sandbox does not support DML statements (`INSERT`, `UPDATE`, `DELETE`), streaming inserts, or scheduled queries through the Data Transfer Service. It only reads data with `SELECT` and schedules through an Apps Script trigger.
- The free tier covers 1 TiB of query data processed per month. The Shakespeare sample is a few megabytes.
- The script only handles flat columns of text and numbers: if a column is a STRUCT or an ARRAY, the API returns a nested object and the sheet gets `[object Object]`, so flatten those columns in SQL with UNNEST or by selecting the nested field directly.

## Variants from the tutorial

**Point the query at your own table:** replace the `FROM` clause with your dataset and table, in backticks, as `` `your-project.your_dataset.your_table` ``. If the table lives in a different project, that project must grant your account the BigQuery Data Viewer role on the dataset. If your dataset lives outside the US multi-region, for example in the EU, the job must run in that region, or BigQuery fails with a location error. Check the dataset's location in the BigQuery console and run the job in that same region. When you move to your own data, enable billing on the project; the same 1 TiB per month stays free.

**Make the query date-aware:** build the query string from a date in the sheet instead of hard-coding it. Read a start date from a **Settings** tab and filter with `WHERE DATE(event_date) >= DATE_SUB(CURRENT_DATE(), INTERVAL 7 DAY)`.

**Numbers come back as text:** the BigQuery API returns field values as strings in its JSON response, including numbers and dates. Sheets usually coerces numeric strings back to numbers on display, but formulas that depend on the type can behave oddly. If a column must be numeric, convert it while collecting rows, for example with `Number(cell.v)` on a known numeric column, and leave dates as ISO strings unless you parse them with `new Date(cell.v)`.

**Send the refreshed numbers instead of waiting for people to open the sheet:** once the results land, the same sheet can be emailed as a PDF on the same schedule; the guide to emailing a Google Sheet as a PDF with Apps Script works on this spreadsheet unchanged.

**Alert on a threshold instead of a schedule:** if one number in the results matters more than the rest, add an `onEdit` check that emails you when a cell crosses it; the pattern in the guide to sending an email when a cell changes in Google Sheets works on the results tab too.

**Combine several query outputs into one report:** run two or three queries into separate tabs, then merge them into one master view with the method in the guide to combining multiple sheets into one master sheet.

**Schedule:** in the editor, click the clock icon (Triggers), then Add Trigger. Set the function to `runBigQueryToSheet`, the event source to Time-driven, the trigger type to Day timer, and pick an hour before the team opens the sheet, such as 6 am to 7 am. A time-driven trigger runs under your account whether or not anyone opens the sheet, so the BigQuery usage counts against your project. Before you schedule anything, paste the query into the BigQuery console first: the validator shows how many bytes the query will process before you run it.

## Connected Sheets vs Apps Script

Connected Sheets is the no-code way to get BigQuery data into Google Sheets: Data > Data connectors > Connect to BigQuery pulls a table or query result into a sheet and refreshes it on demand. Use it when one person needs a live view and your account has a Workspace plan with billing enabled. Use the Apps Script method in this guide when the refresh must run on a schedule without anyone opening the sheet, when the results feed another automation such as an email, or when you are on a free account and only need public data.

## Common failures

- **"ReferenceError: BigQuery is not defined":** the BigQuery advanced service is not added to this script. Open the editor, click **+** next to **Services**, select **BigQuery API**, and click **Add**.
- **"User does not have bigquery.jobs.create permission":** your account cannot create jobs in the project named in `CONFIG`. The most common cause is a wrong `PROJECT_ID`: a project ID that does not exist, or one from another account, produces this same permission error, so first confirm the ID is the project you linked to the script. If the ID is right and the project is one you do not own, ask an admin of that project to grant your account the BigQuery Job User role. Also check that the BigQuery API is enabled in that project.
- **"Billing is not enabled":** the sandbox covers queries against public datasets only. The moment your query touches a dataset in your own project, BigQuery needs a billing account on that project, even if the query stays inside the 1 TiB free tier.
- **"Exceeded maximum execution time":** the result set is too big to write inside the 6-minute Apps Script limit, or the query itself scans so much data that the polling loop runs out of time. Fix it in SQL first: add a `WHERE` clause, aggregate with `GROUP BY`, and add a `LIMIT`.
- **Only the first few hundred rows:** you are reading only the first page of results. The script already loops on `pageToken` until there are no more pages, so if you copied it exactly this does not happen. If you wrote your own version, add the `while (queryResults.pageToken)` loop from Step 3.
