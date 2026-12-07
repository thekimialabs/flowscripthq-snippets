# Snippets — Power Automate: Create a SharePoint Folder When a List Item Is Created (With Subfolders and a Link Back)

Tutorial: https://flowscripthq.blogspot.com/2026/12/power-automate-create-sharepoint-folder.html

Power Automate has no importable code files — this file collects the exact expressions, trigger settings, and action settings from the tutorial so you can copy them into the right action.

## Setup

A SharePoint list called **Projects** (default **Title** column, used as the project name) and the site's default **Documents** library. Add a **Hyperlink** column to the list named **ProjectFolder** with no space, then rename the display label to **Project Folder** (column settings > rename): renaming changes only the display label, while the internal name stays **ProjectFolder**. That no-space name matters: SharePoint encodes a space in a column's internal name as `_x0020_`, so a column created as "Project Folder" would have the internal name `Project_x0020_Folder`, and the REST call in Step 6 would fail with a 400 error. If you named the column anything else, find its internal name in List settings (the column's settings page URL ends with `Field=<internal name>`) and use that instead.

No premium licence needed: every connector in this flow is standard.

## Step 2 — Trigger

Create an **Automated cloud flow** named `Create project folder on new item` with the trigger **When an item is created** (SharePoint). Pick your site and the **Projects** list.

Use **When an item is created**, not **When an item is created or modified**. The folder only needs creating once, when the project is first added. The created-or-modified trigger fires on every later edit too, and Step 6 edits the same item to store the link, which would fire the flow again.

For bulk adds: open the trigger card, choose **Settings**, turn on **Concurrency Control** and set **Degree of Parallelism** to **1**. That runs one item at a time, so two items created in the same second cannot race on the same folder path and fail one run with an "already exists" error.

## Step 3 — Clean the project name into a safe folder name

Add a **Compose** action from the Data Operation connector, name it **Compose - Folder Name**, and set its Inputs to this expression. Type it in the expression editor, not as plain text, and insert **Title** from the dynamic content panel where the expression needs it:

```
trim(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(replace(triggerOutputs()?['body/Title'], '/', '-'), ':', '-'), '"', ''), '#', ''), '%', ''), '&', 'and'), '*', '-'), '<', '-'), '>', '-'), '?', ''), '{', '-'), '|', '-'), '}', '-'), '~', '-'), '\', '-'))
```

SharePoint Online refuses only a short list in a folder name: `"`, `*`, `:`, `<`, `>`, `?`, `/`, `\` and `|`, plus leading or trailing spaces and full stops. The expression also strips `#`, `%`, `{`, `}` and `~`, and replaces `&` with 'and', not because SharePoint rejects them, but because path-based lookups such as Get folder metadata using path cannot address a folder containing `#` or `%` reliably. "Q3: Budget/Review" becomes "Q3- Budget-Review". Keep names short: the full decoded path including the site and library must stay under 400 characters, and avoid reserved names such as CON, PRN and AUX.

A title ending in a full stop, such as "Project v2.", is also rejected, and `replace()` cannot strip only a trailing full stop without deleting every full stop in the name. Add a second **Compose** action right after the first, name it **Compose - Folder Name Final**, and set its Inputs to this expression, inserting the first Compose output from the dynamic content panel where the expression needs it:

```
if(endsWith(outputs('Compose_-_Folder_Name'), '.'), substring(outputs('Compose_-_Folder_Name'), 0, sub(length(outputs('Compose_-_Folder_Name')), 1)), outputs('Compose_-_Folder_Name'))
```

It strips one trailing full stop and leaves the name untouched otherwise. From here on, every step uses this Final Compose output, never the raw Title and never the first Compose output.

## Step 4 — Create the project folder

Add the SharePoint action **Create new folder**. Set **Site Address** to your site, **List or Library Name** to **Documents**, and **Folder Path** to:

```
Projects/@{outputs('Compose_-_Folder_Name_Final')}
```

Insert the Final Compose output from the dynamic content panel; do not type the folder name by hand. The Folder Path accepts nested levels separated by slashes, so this one action creates both the **Projects** folder and the project folder inside it, even if neither exists yet. To create the folder in a different document library, change only the List or Library Name. To put the library on a different site from the list, change the Site Address in this action only and leave Step 6 exactly as it is: Step 6 updates the list item, so it must stay on the list's site.

Running the flow twice for the same project does not create a duplicate folder: Create new folder succeeds on a path that already exists and leaves the single folder in place. Two runs creating the same folder path at the same moment can race and one run fails with "A file or folder with the name already exists"; the concurrency control setting in Step 2 prevents that race. If you still want a check-first build, add **Get folder metadata using path** before Create new folder, with the same site and the same folder path, then open Create new folder, choose **Configure run after**, clear **is successful** and tick **has failed**, so the folder is created only when the check fails to find it.

## Step 5 — Create the five subfolders with one loop

Before the loop, add an **Initialize variable** action, name it **Subfolders**, set the type to **Array**, and paste this as the value:

```
["01 Drawings", "02 Contracts", "03 Correspondence", "04 Photos", "05 Handover"]
```

Then add an **Apply to each** control and set its input to the **Subfolders** variable from the dynamic content panel. Inside the loop, add a **Create new folder** action with the same site and library, and set **Folder Path** to:

```
Projects/@{outputs('Compose_-_Folder_Name_Final')}/@{items('Apply_to_each')}
```

`items('Apply_to_each')` is the current subfolder name in this pass of the loop. If you renamed the loop, the name inside `items()` changes to match; hover over the loop to see its name, or insert the value from the dynamic content panel so Power Automate fills in the right name. To change the structure later, edit the array in the Initialize variable action. Nothing else in the flow changes.

## Step 6 — Write the folder link into the item's hyperlink column

The standard **Update item** action can write a hyperlink column, but it only sets the address and copies that same URL into the display text, so the list shows a long raw address instead of the folder name. A hyperlink column is a `{Url, Description}` object, and only a REST call sets both parts.

Add the SharePoint action **Send an HTTP request to SharePoint** and set it like this:

- **Site Address:** your site.
- **Method:** POST.
- **Uri:** `_api/web/lists/GetByTitle('Projects')/items(@{triggerOutputs()?['body/ID']})`. Insert the **ID** from the trigger; do not type an item number by hand.
- **Headers:** switch to text view and paste:

```json
{
  "Content-Type": "application/json;odata=nometadata",
  "X-HTTP-Method": "MERGE",
  "IF-MATCH": "*"
}
```

- **Body:**

```json
{
  "ProjectFolder": {
    "Url": "@{outputs('Create_new_folder')?['body/{Link}']}",
    "Description": "@{outputs('Compose_-_Folder_Name_Final')}"
  }
}
```

Three details matter. First, the **Url** comes from the Create new folder action's **{Link}** output, which is the real address of the folder that was just created. Do not build the URL by hand. Second, **ProjectFolder** is the column's internal name from Step 1, not its display name. Third, **X-HTTP-Method: MERGE** with **IF-MATCH: \*** updates only this one column and leaves every other value on the item untouched. A plain POST to an existing item's endpoint without MERGE is rejected.

**Failure email:** under the HTTP action, add a **Send an email (V2)** action addressed to yourself, open its **Configure run after** settings, clear **is successful** and tick **has failed** and **has timed out**, then set the subject to **Project folder flow failed** and the body to the project title from the trigger plus the words "check the run history". That email fires only when the link step fails.

## Step 7 — Test with three projects

| Project title you type | Expected result |
|---|---|
| Northgate Transit Hub | Folder **Projects/Northgate Transit Hub** with all five subfolders, and the Project Folder link filled in on the item. |
| Q3: Budget/Review | Folder **Projects/Q3- Budget-Review**. The colon and slash are replaced, and the flow succeeds instead of failing. |
| Northgate Transit Hub | No duplicate folder: Create new folder succeeds on the existing path without making a second copy. But note the consequence: both items now link to the same folder, which is only correct if the two items really are the same project. If two different projects can share a title, use the item-ID variant in Going further so each item gets its own folder. |

Then edit the first item's Title to fix a typo, and confirm no second folder appears and no second flow run creates anything new. The trigger fires only on creation, so an edit should produce no run at all. Allow a few minutes per test: the SharePoint trigger polls rather than firing instantly.

## Going further

- **Move the item's attachments into its folder.** Add the steps after Step 5, before the link step in Step 6. First add **Get attachments** (SharePoint): Site Address your site, List Name **Projects**, Id the trigger **ID**. Then add an **Apply to each** over the attachments it returns, and inside the loop add **Get attachment content** (same site and list, Id the trigger **ID**, File Identifier `items('Apply_to_each')?['Id']`), followed by **Create file** with Folder Path `Projects/@{outputs('Compose_-_Folder_Name_Final')}`, File Name `@{items('Apply_to_each')?['DisplayName']}`, and File Content the body output of Get attachment content from the dynamic content panel. If Power Automate names this second loop "Apply to each 2", use `items('Apply_to_each_2')` in place of `items('Apply_to_each')` inside it.
- **Backfill folders for projects already in the list.** This flow only fires when an item is created, so existing projects get nothing. Build a second flow for the one-time catch-up: a **Manually trigger a flow** trigger, then **Get items** on the Projects list with no filter, then an **Apply to each** over the returned items containing the same Steps 3 to 6, reading the title from `items('Apply_to_each')?['Title']` and the ID from `items('Apply_to_each')?['ID']` instead of the trigger outputs. Run it once and turn it off. If you would rather do it in one command per project, PnP PowerShell does the same thing: `Resolve-PnPFolder -SiteRelativePath "Documents/Projects/<project name>/01 Drawings"` creates the whole path and all missing levels, and does nothing if it already exists.
- **Name the folder from a different column, or add the item ID.** Point the Compose expression at another column instead, for example a Project Code column, or append the item ID so two projects with the same name never share one folder path: change the Folder Path in Step 4 to `Projects/@{outputs('Compose_-_Folder_Name_Final')}-@{triggerOutputs()?['body/ID']}`, make the same change inside the Step 5 loop path, and set the Step 6 Description to the same suffixed value.
- **Create the folder only for some items.** Add a trigger condition on the **When an item is created** trigger, for example only when Status equals Approved, or add a Condition action after the trigger that ends the run when the item does not qualify.
- **Give each project folder its own permissions.** Add a second **Send an HTTP request to SharePoint** action after Step 6, method POST, Uri `_api/web/GetFolderByServerRelativeUrl('/sites/<your site>/Documents/Projects/<final folder name>')/ListItemAllFields/breakroleinheritance(copyRoleAssignments=false, clearSubscopes=true)`, with the site path and the Final Compose output filled in. That stops inheritance; the folder is then visible only to site owners until you grant access with a second call to the same folder path ending in `/ListItemAllFields/roleassignments/addroleassignment(principalid=<ID>, roledefid=1073741827)`, where 1073741827 is Edit and the principal ID comes from `_api/web/siteusers/getbyemail('person@example.com')`. Build this only when a real privacy requirement demands it, not by default.
- **Create the folder with Send an HTTP request to SharePoint instead.** Only when you need something the Create new folder action cannot do, such as creating a folder with a custom content type. The call is a POST to `_api/web/folders` with the body `{"__metadata":{"type":"SP.Folder"},"ServerRelativeUrl":"/sites/<your site>/Documents/Projects/<folder name>"}`, and it creates only that one folder, not missing parent levels. For this flow, stay with Create new folder.

## Common failures

- **Invalid-character error at Create new folder:** the title reached the folder step uncleaned. Check that the Folder Path uses the **Compose - Folder Name Final** output, not the raw Title and not the first Compose output.
- **Path-too-long error:** SharePoint allows a full decoded path of 400 characters. Shorten the project name, shorten the subfolder names, or move the library to a site with a shorter URL.
- **The flow runs twice for one project:** the trigger is almost certainly **When an item is created or modified**. Step 6 edits the item, and that edit re-triggers the flow. Change the trigger to **When an item is created**. If the trigger is already correct, check whether two flows watch the same list.
- **The Project Folder column stays empty after a successful run:** open the run history and read the Send an HTTP request step. A 400 error about the field name means the body uses the wrong internal name. A 404 means the list title in `GetByTitle('Projects')` does not match the list's actual title. If the column is filled in but the display text is a raw URL, the step was replaced at some point with a standard Update item action.
- **The link is stored but opens the wrong place:** the Url in the body must come from the Create new folder action's **{Link}** output. If the Url was typed by hand, replace it with that dynamic content.
- **The project folder appears but the subfolders do not:** open the Apply to each step in the run history. If it ran zero times, its input is not the Subfolders array. If it ran five times but no subfolders exist, check the Folder Path inside the loop: it must contain both the Compose output and `items('Apply_to_each')`, and the loop name inside `items()` must match the loop's actual name.
- **The folder takes minutes to appear:** that is normal. The SharePoint trigger polls on a schedule. If a run has not started after ten minutes, check the flow is turned on and the list name in the trigger is the right list.
