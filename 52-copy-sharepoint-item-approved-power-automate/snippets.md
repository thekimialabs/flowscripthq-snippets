# Snippets — Power Automate: Copy a SharePoint List Item to Another List When Status Is Approved

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-copy-sharepoint-list.html

Power Automate has no importable code files — this file collects the exact expressions and action settings from the tutorial so you can copy them into the right action.

## The core rule

SharePoint list items have no Copy to or Move to command in the modern interface. The working pattern: trigger on **When an item is created or modified** with a trigger condition so the flow only runs when Status equals Approved, check the destination list for an existing copy first, then **Create item** and map each field, then copy attachments with **Get attachments** and **Add attachment**. The duplicate check is what makes the flow safe, because a modified-item trigger fires on every later edit.

Status here is a custom single-select choice column, not SharePoint content approval or an Approvals connector outcome. Multi-select columns return arrays and need array mapping, which this flow does not cover.

## The flow at a glance

When an item is created or modified (Status = Approved), then **Get items** on the destination filtered by SourceItemID, then **Condition** length = 0, then **Create item**, then **Get attachments**, then an **Apply to each** loop with **Get attachment content** and **Add attachment**. Everything after the Condition goes in the True branch (If yes in the classic designer); leave the False branch empty.

One limit: Create item makes a new item, with a new ID, a new Created date, and the SharePoint connection account as author. Version history and item-level permissions do not carry over.

## Setup

- A source list with a Status single-select choice column that includes an Approved value.
- A destination list with matching columns for the fields you want to copy. Column names do not have to match, but the data types should.
- One extra column in the destination list: **SourceItemID**, type Number, named without spaces so its internal name stays simple. The flow writes the source item's ID here and the duplicate check searches on it.
- Permission to edit both lists, and a Power Automate account in the same Microsoft 365 tenant. Standard connectors only; no premium licence required.

If the destination list does not exist yet, create it from the source list so the columns match: on the destination site choose **New > List > From existing list** and pick the source. That copies the columns, not the items. Then add the SourceItemID column.

After creation, check every lookup column. Especially across sites, the destination lookup may point to a newly copied parent list whose item IDs do not match the source lookup IDs. In that case, map the lookup display text into a text column instead of mapping the source lookup Id.

## Step 1 — Trigger

**Create > Automated cloud flow**, trigger **When an item is created or modified** (SharePoint). Set Site Address to the source site and List Name to the source list. Use "created or modified", not "created" alone: most requests become Approved only after an edit.

## Step 2 — Trigger condition

Select the trigger card, open **Settings** (in the classic designer, the ... menu, then Settings). Under **Trigger Conditions**, choose **Add** and paste (replacing Status with your status column's internal name if it differs):

```
@equals(triggerOutputs()?['body/Status/Value'], 'Approved')
```

Two details matter. First, a choice column's value sits under `/Value` in the trigger output, so `body/Status` alone will not match the text Approved. Second, the expression uses the column's internal name, fixed when the column is first created. If the column was created as "Request Status" and later renamed to "Status", the internal name is still `Request_x0020_Status`. To check, open List settings, click the column, and read the `Field=` value at the end of the URL.

No-expression alternative: a **Condition** action, Status Value is equal to Approved. The trigger condition is better: it stops non-approved edits before they start, keeping run history clean and action count down.

## Step 3 — Duplicate check

**Get items** (SharePoint) on the destination list. In **Advanced parameters** (Show advanced options in the classic designer), set Filter Query by typing `SourceItemID eq ` and then inserting the trigger's ID dynamic content token. Do not paste the whole expression as literal text:

```
SourceItemID eq @{triggerOutputs()?['body/ID']}
```

Then a **Condition** action. On the left, use the fx expression editor to enter (not plain text), operator is equal to, and enter 0 through the expression editor so it is compared as a number:

```
length(body('Get_items')?['value'])
```

If your action was renamed, the expression must use the new name with underscores, for example `body('Get_items_from_register')`.

Scale and race guards:

- On a large destination list, create an index on SourceItemID (List settings, then Indexed columns) **before** the destination reaches 5,000 items. Without an index, the filtered Get items query can fail at the list view threshold, and adding the index afterwards may be blocked.
- Two near-simultaneous runs can both pass the Get items check before either creates the copy. For a hard guard, turn on **Enforce unique values** in the SourceItemID column settings: the second Create item then fails instead of duplicating, so check the destination before retrying. Concurrency Control set to 1 in the trigger Settings also serializes runs, at the cost of queueing.
- If Create item succeeds but an attachment action fails, the duplicate check prevents a later run from completing that copy automatically. Fix the destination item by hand, or delete it and edit the source again.

## Step 4 — Field mapping in Create item

Inside the True branch, **Create item** on the destination site and list, map each destination field to the matching trigger value:

- **Title:** map the trigger Title value. Title is required in most lists; leaving it blank can make Create item fail.
- **Text, number, date:** insert the same-named dynamic content value directly.
- **Choice:** if the destination choice field shows a drop-down, choose **Enter custom value** first, then insert the value ending in Value, for example Status Value. The text must match one of the destination's choices exactly, including capitalisation.
- **Person:** the destination field appears with Claims in its name, for example Assigned To Claims. Insert the source person's **email** dynamic content, for example Assigned To Email. Do not insert the display name; SharePoint resolves people by email or claims token, not by name.
- **Lookup:** insert the source value ending in Id, for example Department Id, not the display text. Only works if the destination lookup points at the same list, so the ID still refers to the right row.
- **SourceItemID:** insert the trigger's ID. Do not skip it; Step 3 searches for it.

Leave a destination field blank if there is no matching source field. Required destination columns must be mapped, or Create item fails and the run history shows which column SharePoint rejected.

## Step 5 — Attachments

Create item copies field values only. Still inside the True branch, after Create item:

1. **Get attachments** (SharePoint): source site and list, Id = the trigger's ID.
2. **Apply to each** over the body output of Get attachments.
3. Inside the loop, **Get attachment content**: source site and list, Id = the trigger's ID, File Identifier = the Id from the current loop item.
4. Still inside the loop, **Add attachment**: destination site and list, Id = the **ID output of Create item** (the new item, not the source), File Name = the loop item's DisplayName, File Content = the Attachment Content token from Get attachment content.

The most common mistake is using the source ID in Add attachment. Check that its Id comes from Create item. If the source item has no attachments, Get attachments returns an empty list and the loop simply does not run, so the flow still succeeds.

## Step 6 — Test

1. Save the flow.
2. In the source list, create a test item with Status Pending, add an attachment, then edit it and set Status to Approved.
3. Confirm the copy exists in the destination with the right field values, the attachment opens, and SourceItemID matches the source item's ID.
4. Edit the source item again, changing any field, and wait for the flow to run. Confirm no second copy appears. This tests the duplicate check, the part most likely to be misconfigured.
5. Delete the test items from both lists.

If the flow does not start at all, check the run history first: a trigger condition that never matches produces no runs, which usually means the internal column name or the Approved spelling is wrong.

## Variations

- **Turn the copy into a move:** add **Delete item** for the source item at the end of the True branch, after the attachments loop. Deleted items sit in the site Recycle Bin for 93 days.
- **Update the copy when the source changes:** in the False branch, add **Update item** with Id set through the expression editor to `first(body('Get_items')?['value'])?['ID']`. Map Title, SourceItemID, and every other field you want preserved, because fields left blank in Update item can be cleared or cause required-field errors. Decide whether your team wants the register to change after approval before enabling this.
- **One-time backfill of existing approved items:** this flow only handles items approved after it is switched on. Build a separate manually triggered flow with **Get items** filtered on `Status eq 'Approved'`, with **Pagination** turned on in the Get items Settings or a sufficient Top Count (the default Get items result is limited to 100 items, so a large backfill would otherwise stop early), and the same duplicate check inside an Apply to each loop.
- **Different sites:** yes, every SharePoint action takes its own Site Address, as long as the connection accounts can edit both lists. Lookup columns are the exception: map the display text into a text column instead of the lookup Id.

## Common failures

- **Duplicate on every edit:** the duplicate check is missing or not matching. Confirm Create item writes the source ID into SourceItemID, the Get items Filter Query uses that exact internal column name, and the Condition tests length(...) equal to 0 with the copy actions in the True branch. A space in the column name changes its internal name, which silently breaks the filter.
- **Flow never runs on Approved:** almost always the trigger condition. Check the status column's internal name in List settings and confirm the choice value is spelled Approved with no trailing space. To debug, temporarily remove the trigger condition; the run history then shows the actual Status value received.
- **Person column blank or erroring:** the Claims field received a display name instead of an email. Map the source person's Email dynamic content into the destination field whose name ends in Claims. If the person is external to the tenant, SharePoint may not resolve them at all; store their email in a text column as a fallback.
- **Created, Modified, version history:** they do not carry over. If you need the original dates for reporting, add destination date columns such as SourceCreated and map the trigger's Created and Modified values into them.
