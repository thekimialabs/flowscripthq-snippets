# Snippets — Power Automate: Archive Old SharePoint List Items

Tutorial: https://flowscripthq.blogspot.com/2026/11/power-automate-archive-old-sharepoint.html

Power Automate has no importable code files — this file collects the exact expressions, trigger settings, and action settings from the tutorial so you can copy them into the right action.

## Setup

A SharePoint list called **Requests** (columns Title single line of text, Status choice: New, In Progress, Completed, DueDate date, AssignedTo person) and an archive list called **Requests Archive** with the same columns plus two extra columns: **Original Created By** (single line of text) and **Original Created** (date). SharePoint will not let a flow write to the system Created By or Created fields, so the originals are stored in normal columns. No premium licence needed: the Recurrence trigger, the SharePoint connector, the Compose action, and the Outlook Send an email action are all standard.

## Step 1 — Create the archive list from the source list

Site contents > New > List > **From existing list**, select the source list (**Requests**), name the copy **Requests Archive**. Open the new list, check the columns match, and add the **Original Created By** and **Original Created** columns. Do not copy the items themselves; the archive list starts empty and the flow fills it.

## Step 2 — Scheduled flow

Create a **Scheduled cloud flow** named `Archive Old Requests`. Recurrence: Interval 1, Frequency Week, Sunday, 2:00 AM. Set the trigger's **Time zone** to your local time zone and set a **Start time** (for example, the coming Sunday at 2:00 AM). The Recurrence trigger runs in UTC by default, and the time zone setting only takes effect when a start time is also set. Pick a quiet hour: the flow deletes items, so do not run it while the team is editing the list.

For the first test run, set the schedule to every 1 Day instead, and change it back to weekly once the flow works.

## Step 3 — Cutoff date (Compose)

Add a Data Operation **Compose** action, renamed **CutoffDate**. In the Inputs field, switch to the **Expression** tab and enter:

```
formatDateTime(addDays(utcNow(), -90), 'yyyy-MM-ddTHH:mm:ssZ')
```

This returns a date 90 days ago in the format SharePoint expects, for example `2026-09-01T02:00:00Z`. Change `-90` to the number of days you need. The `formatDateTime` wrapper matters: `addDays(utcNow(), -90)` on its own returns fractional seconds that the SharePoint filter query rejects.

## Step 4 — Get the old items (Filter Query)

SharePoint **Get items**: Site Address = your site, List Name = `Requests`. Under Show advanced options, set **Filter Query** to:

```
Status eq 'Completed' and Created lt '@{outputs('CutoffDate')}'
```

Set **Top Count** to `5000` and **Order By** to `Created asc` so the oldest items archive first when the cap is hit. Get items returns only 100 items by default.

Notes:
- The filter value for Status must match the choice value exactly, including capitalisation: `Completed`, not `completed`.
- `Created` is the internal name of the Created column and works in filter queries. If a column was renamed after it was created, its internal name is still the original name.
- If "old" means untouched rather than created long ago, filter on `Modified` instead of `Created`: replace `Created` with `Modified` in the Filter Query.
- If the source list holds more than 5,000 items in total, index the columns the filter uses first (List settings > Indexed columns: add Created and Status), or the filter can fail at the SharePoint list view threshold. To go past 5,000 in one run, click the three dots on Get items, open Settings, turn on Pagination, and set the Threshold above 5,000.

## Step 5 — Copy each item to the archive list

Add **Apply to each** with the input set to **value** from the Get items dynamic content (Power Automate usually adds this loop for you when you add an action that uses Get items output). Inside the loop, add SharePoint **Create item**: Site Address = your site, List Name = `Requests Archive`. Map the columns from the Get items dynamic content:

| Archive column | Dynamic content |
|---|---|
| Title | Title |
| Status | Status Value |
| DueDate | DueDate |
| AssignedTo | AssignedTo Email (use the Email, not the DisplayName: the person column needs an identity it can resolve) |
| Original Created By | Created By DisplayName |
| Original Created | Created |

Column mapping rules:
- **Choice columns:** map the **Value** dynamic content, and the value must already exist as a choice in the archive list. Copying the list in Step 1 guarantees this.
- **Person columns:** map the **Email** (or Claims). Mapping DisplayName alone fails because SharePoint cannot resolve a name to a user.
- **Date columns:** map the date value directly. Do not reformat it; Create item accepts the ISO date Get items returns.
- **Lookup and multi-value columns:** a lookup needs the item ID from the lookup list, and a multi-select choice or person field needs an array. Test one item first; if a column will not map, store a text summary of it in a plain text column instead of letting Create item fail.

Create item copies column values only: it does not copy attachments, version history, or list comments.

**Speed up the loop:** click the three dots on Apply to each, open **Settings**, turn on **Concurrency Control**, and set **Degree of Parallelism** to 20. The default runs one item at a time. Do not go above 20 on a first run: high parallelism can trigger SharePoint throttling.

## Step 6 — Delete the source item, only after the copy succeeds

Still inside the Apply to each loop, after Create item, add SharePoint **Delete item**. Set Site Address and List Name to the source list (**Requests**). Set **Id** to **ID** from the Get items dynamic content. This is the ID of the source item, not the ID of the item Create item just made.

Verify the run-after setting before you save: click the three dots on Delete item, choose **Configure run after**, and confirm only **is successful** is checked for Create item. By default an action only runs if the previous action succeeded, so a failed Create item means its Delete item never runs.

Deleted items go to the SharePoint recycle bin and stay recoverable for 93 days.

## Step 7 — Test on a small batch, then add a summary email

1. Test on copies, not the live lists: point Get items and Delete item at a small test source list with three Completed items titled `FlowScriptHQ test`, point Create item at a test archive list, and temporarily change the Compose expression from `-90` to `0`, so the cutoff is today and every Completed item qualifies. Do not test by adding a Title filter to the live list's query: it would archive only items with that exact title and hide filter mistakes.
2. Click **Test**, choose **Manually**, and run the flow.
3. Open the run history, confirm the loop ran three times, then check the archive list has the three items with the right values and the source list no longer has them.
4. Restore the Compose expression to `-90` and point Get items, Create item, and Delete item back to the live Requests and Requests Archive lists.

**Optional summary email:** after the loop, add an Office 365 Outlook **Send an email (V2)** action addressed to yourself. In the body, use this expression to report how many items qualified for archiving (not how many were archived: if a Create item fails, its Delete item never runs, so this count can overstate the move):

```
length(body('Get_items')?['value'])
```

Write it as: "The weekly archive found X items to move from Requests to Requests Archive." If the count is 0 when you expected hundreds, check the filter before the next run.

**Add a failure alert, not just a success summary:** duplicate the Send an email action, open its Configure run after settings, and set it to run only if Apply to each has failed or timed out. Word it "The weekly archive flow failed; check the run history before the next run."

## Going further

- **Archive attachments too.** Inside the loop, after Create item, add SharePoint **Get attachments** (using the source item ID), then a nested Apply to each over the attachments: **Get attachment content** (set its File identifier to the attachment Id from Get attachments), then **Add attachment** to the new archive item using the ID that Create item returned. Set File Name to the attachment DisplayName and File Content to the output of Get attachment content.
- **Archive on status instead of age.** Drop the Created condition and use only `Status eq 'Completed'`, with a Recurrence trigger of every day. Items move to the archive the night they are completed.
- **Keep an audit trail.** Add a single line of text column called **Archived On** to the archive list and map it to the expression `utcNow()` in Create item.
- **Archive across sites.** Set the Site Address on Create item to the archive site. The account running the flow needs edit access on both sites.
- **Archive, do not just delete.** If your organisation must keep records for a fixed period, use this flow for the move and apply a Microsoft 365 retention label to the archive list instead of relying on the recycle bin.

## Common failures

- **Get items returns 0 items when old Completed items exist:** the Status value in the filter does not match exactly (including capitalisation); the cutoff date expression is wrong (open a test run, expand the Compose action, and check the output is a date 90 days ago, not today); or the Created comparison uses the wrong column (use that column's internal name).
- **"Column does not exist" on Create item:** the archive list is missing a column, or a column has a different internal name from its display name.
- **Create item fails on the AssignedTo person column:** the person value was mapped from DisplayName instead of Email.
- **Delete item deletes the wrong item:** the Id field was mapped to the ID from Create item instead of the ID from Get items.
- **Flow is slow on a large list:** confirm the Filter Query is actually filtering; if the list is over 5,000 items, Top Count and pagination matter (see the Get items over 5,000 guide linked from the tutorial).
