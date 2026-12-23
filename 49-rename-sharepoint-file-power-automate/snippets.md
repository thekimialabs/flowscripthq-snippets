# Snippets — How to Rename a SharePoint File in Power Automate with FileLeafRef

Tutorial: https://flowscripthq.blogspot.com/2026/12/how-to-rename-sharepoint-file-in-power.html

Power Automate has no importable code files — this file collects the exact request, expressions, and action settings from the tutorial so you can copy them into the right action.

## The core rule

Power Automate has no native rename action for SharePoint files, and **Update file properties** cannot change the file name, because the name is not a normal metadata column. The file name is the system field **FileLeafRef** on the file's underlying list item. You rename in place by sending one **Send an HTTP request to SharePoint** action with method PATCH that sets FileLeafRef to the new name. That keeps the same item ID, version history, and permissions. Sharing links that resolve through the item keep working; a copied path-based link containing the old name breaks because the URL changes. The rename still updates Modified and Modified By, and may create a new version depending on the library's versioning settings.

Avoid the copy-and-delete workaround (Get file content, Create file with the new name, Delete file): the copy is a new item with a new ID, new created date, the flow account as creator, no version history, and none of the original item-level permissions.

## The rename request at a glance

If you already have the file's list item ID, this is the whole rename:

- Action: **Send an HTTP request to SharePoint**
- Method: `PATCH`
- Uri: `_api/web/lists/getbytitle('Invoices')/items(@{triggerOutputs()?['body/ID']})`
- Headers: `Content-Type: application/json;odata=nometadata` and `IF-MATCH: *`
- Body: `{"FileLeafRef": "@{outputs('Compose_NewName')}"}`

Keep the original extension in the new name. A request that changes only the extension can return 204 while SharePoint leaves the old name and file type in place, so 204 means the request was accepted; it does not by itself prove the final name equals your composed name. Read the file back with Get file metadata and confirm `{FilenameWithExtension}` exactly equals the composed name.

## Setup

- A Microsoft 365 account with Power Automate and permission to edit items in the target library. Read-only access is not enough; a rename is an edit.
- A test library or test folder first, not the live library your team depends on.
- The library's display name exactly as SharePoint shows it, for example Documents or Invoices. The request addresses the library by that title; a typo here is the most common cause of a 404.
- Optional: one metadata column to build names from, such as InvoiceNumber or Customer.
- Standard connectors only. Send an HTTP request to SharePoint is a standard SharePoint action; no premium licence is required.

## Step 1 — Trigger

**Create > Automated cloud flow**, trigger **When a file is created (properties only)**. Prefer the properties-only version: it returns metadata, including ID and name, without downloading content. Set Site Address and Library Name; set Folder if the flow should watch only one folder.

Two trigger outputs matter: `ID` (the list item ID) and `{FilenameWithExtension}` (current name with extension). If your naming rule uses a metadata column, insert it from dynamic content rather than typing the expression, because expressions use the column's internal name, which can differ from its display name.

The trigger polls SharePoint rather than firing instantly, so on standard plans a new file can take a few minutes to start the flow. That delay is normal.

## Step 2 — Guard so already-renamed files are skipped

Renaming modifies the item. With the file-created trigger that does not re-fire the flow, but with a created-or-modified trigger an unguarded rename can loop or keep prepending dates. Add a **Condition** after the trigger; put the rename steps in the **If no** branch (name does not yet match your finished pattern) and leave If yes empty.

For a fixed prefix, the guard is simple. This condition is true when the file already has the finished prefix:

```
startsWith(triggerOutputs()?['body/{FilenameWithExtension}'], 'Invoice-')
```

For a date-prefix rule, test the full `yyyy-MM-dd - ` pattern. Set the left side to the expression below, operator **is equal to**, right side the expression `true` inserted from the Expression tab so it is stored as a boolean, not text:

```
and(greaterOrEquals(length(triggerOutputs()?['body/{FilenameWithExtension}']), 13), isInteger(take(triggerOutputs()?['body/{FilenameWithExtension}'], 4)), equals(take(skip(triggerOutputs()?['body/{FilenameWithExtension}'], 4), 1), '-'), isInteger(take(skip(triggerOutputs()?['body/{FilenameWithExtension}'], 5), 2)), equals(take(skip(triggerOutputs()?['body/{FilenameWithExtension}'], 7), 1), '-'), isInteger(take(skip(triggerOutputs()?['body/{FilenameWithExtension}'], 8), 2)), equals(take(skip(triggerOutputs()?['body/{FilenameWithExtension}'], 10), 3), ' - '))
```

Adapt the test to your own naming rule. The principle: the flow must recognize its own finished work and do nothing.

## Step 3 — Compose the new name

Inside the If no branch, add **Compose**, rename it to **Compose_NewName** (later expressions reference it by name), and enter the naming expression.

Date prefix plus original name (extension survives because the whole original name is kept):

```
concat(formatDateTime(utcNow(), 'yyyy-MM-dd'), ' - ', triggerOutputs()?['body/{FilenameWithExtension}'])
```

`utcNow()` is UTC, so the prefix can be a day ahead of your local date. If the local date matters, replace it with `convertFromUtc(utcNow(), 'Eastern Standard Time')` using your own time zone ID.

Name from a metadata column, re-attaching the extension explicitly:

```
concat('Invoice-', triggerOutputs()?['body/InvoiceNumber'], '.', last(split(triggerOutputs()?['body/{FilenameWithExtension}'], '.')))
```

`last(split(...))` takes everything after the final dot, so `archive.tar.gz` keeps only the last extension segment. With no extension at all it returns the whole name and the result gains a false extension; if extensionless files are possible, test for a dot first with `contains(triggerOutputs()?['body/{FilenameWithExtension}'], '.')` and use a no-extension expression in the other branch.

Naming rules: SharePoint rejects `" * : < > ? / \ |` in file names, and a name cannot start or end with a dot or a space. Clean metadata values before composing. For an InvoiceNumber value, this replaces each forbidden character with a hyphen:

```
replace(replace(replace(replace(replace(replace(replace(replace(replace(trim(triggerOutputs()?['body/InvoiceNumber']), '"', '-'), '*', '-'), ':', '-'), '<', '-'), '>', '-'), '?', '-'), '/', '-'), '\', '-'), '|', '-')
```

Use the cleaned value in the Compose expression instead of the raw column, and decide what happens when the metadata value is empty (fall back to the item ID, skip the file, or notify). Composing `Invoice-.pdf` is rarely the intended result.

The new name must be unique in the folder; if it already exists, the rename fails. Adding the item ID makes collisions practically impossible:

```
concat('Invoice-', triggerOutputs()?['body/InvoiceNumber'], '-', triggerOutputs()?['body/ID'], '.', last(split(triggerOutputs()?['body/{FilenameWithExtension}'], '.')))
```

## Step 4 — The HTTP request

Still inside the If no branch, after Compose, add **Send an HTTP request to SharePoint**:

- Site Address: the same site as the trigger.
- Method: `PATCH`
- Uri: `_api/web/lists/getbytitle('Invoices')/items(@{triggerOutputs()?['body/ID']})` — type the fixed text, then insert the ID from dynamic content.
- Headers: `Content-Type` = `application/json;odata=nometadata`, and `IF-MATCH` = `*`.
- Body:

```json
{
"FileLeafRef": "@{outputs('Compose_NewName')}",
"Title": "@{outputs('Compose_NewName')}"
}
```

FileLeafRef performs the rename. Title is optional; setting it to the same value keeps the Title column consistent with the name. If your library uses Title for something else, remove that line and send FileLeafRef alone.

`IF-MATCH: *` tells SharePoint to apply the change without checking the item's current version tag. SharePoint requires this header for item updates; `*` makes the update unconditional. Omit it and the update can be rejected even when nothing else touched the item. `odata=nometadata` keeps the body simple: no `__metadata` type block needed.

Older tutorials show the same update as POST with `X-HTTP-Method: MERGE`, `odata=verbose` headers, and a `__metadata` type in the body. That is the older spelling of the same list-item update. Do not mix the two forms: a body without `__metadata` sent with `odata=verbose` headers can fail with a 400 saying an entry without a type name was found.

A successful rename returns **204** with an empty body; that is normal, not a failure. 404 means the library title or item ID is wrong. 400 usually means the new name is invalid or already taken in that folder.

Rename plus change extension, or rename while moving folders: use **MoveTo** instead. Send an HTTP request to SharePoint, method POST, no body, header `Accept: application/json;odata=nometadata`, Uri:

```
_api/web/GetFileByServerRelativeUrl('/sites/Invoices/Shared Documents/SCAN_0001.txt')/MoveTo(newurl='/sites/Invoices/Shared Documents/Invoice-1042.csv',flags=0)
```

Replace both server-relative paths with your real paths. `flags=0` fails if the target exists; `flags=1` only when overwriting is intentional. A successful MoveTo returns 200, not 204.

## Step 5 — Handle the failure

A failed HTTP action stops the flow by default, so configure the check to run either way:

1. Add a **Condition** after the HTTP action.
2. Open the condition's **Settings > Configure run after** and tick both **is successful** and **has failed** for the HTTP action.
3. Test `outputs('Send_an_HTTP_request_to_SharePoint')?['statusCode']` is equal to 204, entered as a number or expression, not text. Use your action's exact name if you renamed it, spaces replaced by underscores.
4. In the If no branch, **Send an email (V2)** to whoever owns the library, with the original name, the attempted new name from Compose_NewName, the status code, and the error body from `outputs('Send_an_HTTP_request_to_SharePoint')?['body']`. The status code alone does not say whether the cause was a duplicate name, an invalid name, a checked-out file, or missing required metadata.

## Step 6 — Test

1. Upload one test file with an unhelpful name, for example SCAN_0001.pdf.
2. In the run history, confirm the Compose output is the expected name and the HTTP action returned 204. Then read the file back with **Get file metadata** (same site, library, item ID) and confirm `{FilenameWithExtension}` exactly equals Compose_NewName. Do not rely on 204 alone.
3. Refresh the library; the file shows the new name.
4. Check version history and the details pane: version history, created date, and created-by should still be the originals, proving an in-place rename rather than a copy.
5. Upload a second file that would produce the same target name. Confirm the flow fails at the HTTP step and the failure email arrives.
6. Delete the test files.

## Variations

Rename when you only have the file path (no list item ID): send the same PATCH, headers, and FileLeafRef body to the file's list item through its path:

```
_api/web/GetFileByServerRelativeUrl('/sites/Invoices/Shared Documents/SCAN_0001.pdf')/ListItemAllFields
```

The path must be server-relative, beginning with `/sites/` for a typical site collection, not a full browser URL. If the path can contain an apostrophe, double that apostrophe inside the quoted path.

Bulk rename existing files: swap the trigger for a manual or scheduled trigger, add **Get files (properties only)**, and put the guard, Compose, and HTTP steps inside an **Apply to each** loop over the returned value. Inside the loop, replace the trigger name with `items('Apply_to_each')?['{FilenameWithExtension}']` and the trigger ID in the Uri with `@{items('Apply_to_each')?['ID']}`. Add a condition `items('Apply_to_each')?['{IsFolder}']` equal to false if the result can include folders. Turn on pagination in Get files settings with a threshold above the expected item count, start with loop concurrency 1 while testing, and run on a copied library first.

Rename a folder: the same request works, because a folder is also a list item with a FileLeafRef. Use the folder item's ID in the Uri. Test carefully: renaming a folder changes the path of everything inside it.

## Common failures

- **Update file properties does not show the file name:** the name is the system field FileLeafRef, not an editable metadata column. The HTTP request is the supported way to change it from a flow.
- **404:** almost always the library title in `getbytitle('...')` does not match the display name, or the ID is not the file's list item ID. Check the title in Library settings including spaces, and confirm you inserted the trigger's ID, not the file identifier GUID. If the library was renamed after creation, display title and URL segment differ; `getbytitle` wants the current display title. Double an apostrophe in the title, for example `getbytitle('Supplier''s Invoices')`.
- **400, file keeps its old name:** the new name is invalid or already exists in that folder. Look for forbidden characters, a leading or trailing dot or space, a missing extension, or a duplicate. Add the item ID to the composed name to rule out duplicates, and clean metadata values with replace before composing.
- **Checked-out file:** not reliably renameable. If the file is checked out to another user, or required metadata columns are still empty, SharePoint can reject the update. That is why the failure email includes the error body, not just the status code. Fix the checkout or metadata, then rename again.
- **Links, permissions, version history:** renaming in place keeps the same item, so version history, item-level permissions, created date, and creator stay. The URL path changes, so a copied path-based link to the old name stops working, while sharing links that resolve through the item continue to work.
- **Flow renames the same file again and again:** a created-or-modified trigger counts the rename itself as a modification. Switch back to When a file is created (properties only), or keep the Step 2 guard so a matching name is skipped. Use both if the flow must react to modifications for other reasons.
- **Premium licence:** not needed. Send an HTTP request to SharePoint is a standard connector action.
