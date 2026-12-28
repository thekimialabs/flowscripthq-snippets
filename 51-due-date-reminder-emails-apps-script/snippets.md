# Snippets — Apps Script: Send Reminder Emails Before a Due Date in Google Sheets

Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-send-reminder-emails-before.html

The full script is in [Code.gs](Code.gs). This file collects the setup steps and the fixes for the common errors.

## How the logic works

Google Sheets has notification rules for edits and form submissions, but no rule that watches a date column. The script runs daily on a time-driven trigger, in your spreadsheet time zone. For each open row it calculates whole days left using date-only values, picks the most urgent reminder point that applies today (7, 3, 1, or 0 days before, or overdue), checks a **Reminders sent** column, and skips the row if that point was already sent. After sending, it writes the sent points back to the row, for example `7,3`.

That column is central to the design. A script that only checks "is the due date exactly 3 days away" fails quietly whenever the trigger is paused, the sheet is edited late, or a task is added inside the window. Recording what was sent makes every run safe to repeat, and a row added 2 days before its deadline still gets one catch-up reminder stating the true days left.

Rows marked Done, Complete, Completed, Cancelled, or Canceled are ignored (matching is not case-sensitive). Every other status is treated as open.

## Setup

Tab named **Tasks**, six columns in row 1, in this order (the script reads by position; if your order differs, change the `row[...]` indexes and the column number in `sheet.getRange(i + 1, 6)`):

- A: Task
- B: Owner (name, used in the greeting)
- C: Email (one address per row; a comma-separated list is treated as invalid and skipped)
- D: Due date (a real date value)
- E: Status
- F: Reminders sent (leave blank; the script writes here)

Select column D, then **Format > Number > Date**, and re-enter any dates typed as text. A date stored as text sits on the left of its cell and the script skips it; a real date sits on the right. Set **File > Settings > Time zone** to your own; the script reads it for every date calculation and the trigger schedule.

Test rows first, all with your own email: one due in 7 days, one due tomorrow, one due yesterday with Status Open, and a fourth due tomorrow with Status Done.

## Install and dry run

1. **Extensions > Apps Script**, delete the placeholder, paste [Code.gs](Code.gs), save with a clear name such as "Due date reminders".
2. Leave `DRY_RUN = true`. Select `sendDueDateReminders` and click **Run**. The first run asks for authorization (read/write this spreadsheet, send email as you). If Google shows an unverified app warning for your own script, choose **Advanced**, then **Go to [your project name]**, then Continue.
3. Check the execution log. "Stage" means reminder point. For the test rows you should see three dry-run lines: stage 7, stage 1, stage overdue. The Done row produces no line. No email sent, nothing written to column F.
4. Set `DRY_RUN = false`, save, run again. Three emails arrive; column F shows `7`, `7,3,1`, and `7,3,1,0,overdue` on the test rows.
5. Run a third time. Nothing is sent. That is the duplicate protection working.
6. Delete the test rows, or replace them with real tasks and clear column F.

Do not skip the dry run on a live tracker. The first real run emails every open row inside a reminder window, including old rows never marked Done. Use the dry-run log to find outdated tasks and wrong addresses first.

## Schedule it

Select `installDailyTrigger` and click **Run**. Confirm under **Triggers** (clock icon): `sendDueDateReminders`, time-driven, day timer, around 8 a.m. in your spreadsheet time zone. Triggers fire within the chosen hour, not at an exact minute: 8 a.m. means some time between 8:00 and 9:00.

Running the installer again is safe: it deletes any existing trigger for the same function before creating a new one. To change reminder points, edit `REMINDER_DAYS` (for example `[14, 7, 1, 0]` for contract renewals, `[3, 0]` for short tasks). To change the send hour, edit `atHour(8)` and run the installer again.

## Three details that make the code reliable

- **Date-only math in the sheet time zone.** `dateOnly` converts both today and the due date to calendar dates in the spreadsheet time zone before subtracting, so a due date stored with a time component, or a trigger running at 11 p.m. UTC, cannot shift a reminder to the wrong day.
- **The due date check tests for a `getTime` function, not `instanceof Date`**, because date values returned by `getValues()` do not reliably pass an instanceof test in Apps Script. This was caught in live testing: the instanceof version rejected real date cells.
- **Catch-up plus sent-marking.** `reminderStage` returns the most urgent point that applies, and after sending the script marks that stage and every earlier stage as sent, so an outdated 7-day reminder cannot be sent after the 3-day one.

The lock at the top matters once a trigger exists. A manual run during the morning trigger waits up to 30 seconds for the lock and exits if the first run is still going; if the first run finishes inside that window, the second proceeds but the sent column makes it skip rows already emailed.

## Going further

- **Weekdays only:** skip Saturday and Sunday using `Utilities.formatDate(new Date(), tz, 'u')`, where 6 and 7 are the weekend. Catch-up logic sends a weekend reminder point on Monday with correct days-left wording; if the deadline passed during the weekend, Monday's email is the overdue notice.
- **Copy a manager:** add `cc: 'manager@example.com'` to the `MailApp.sendEmail` options. The daily quota counts recipients, so copied addresses use quota too; increase the per-row quota check to the total recipients per row.
- **Repeat the overdue notice daily:** by default it is sent once. Change `REMINDER_DAYS.map(String).concat('overdue')` to `REMINDER_DAYS.map(String)` so the overdue stage is never recorded as sent.
- **Escalate overdue tasks:** when the stage is overdue, send a second email to a manager address, with the same sent-marking so the escalation is also sent once.
- **Different windows per task type:** add a reminder-days column and read it per row instead of one global list.
- **Reset when a date moves:** clear column F for that row so the new date gets its own reminder cycle, or automate the reset with an installable on-edit trigger when column D changes.

## Common failures

- **No reminder for a row due soon:** check in order. Due date must be a real date, not text (the log prints a skipped-row message for text dates). Status must not be a closed value. Column F must not already contain the stage that applies. Confirm the trigger exists and `DRY_RUN` is false. The Executions page shows every run, its time, and any error.
- **Reminder a day early or late:** usually the time zone. The script uses the spreadsheet time zone for date math and the trigger. Set **File > Settings > Time zone** to your zone, then run `installDailyTrigger` again so the schedule matches.
- **Two reminders for one task in a day:** not from repeated runs; the sent column and lock prevent that. Two different tasks for the same owner produce two emails, each subject naming its task. For one combined email per owner, group rows by email address before sending and keep the per-row sent marking as is.
- **Due date changed after reminders sent:** column F governs. If a deadline moves later and column F already contains `7,3`, those points will not fire again for the new date; clear column F. If a deadline moves earlier, catch-up sends the most urgent applicable stage on the next run, provided it is not already recorded.
- **Daily email limit:** Apps Script counts recipients per day, not messages. Published MailApp quota: 100 recipients per day on consumer Gmail, 1,500 on Google Workspace, and Google states quotas can change. The script checks `MailApp.getRemainingDailyQuota()` before each send and stops before the remaining rows instead of failing partway; unreached rows are not marked sent, so the next day's run processes them with catch-up wording. If you regularly approach the limit, move the tracker to a Workspace account.
- **Owner access:** owners do not need edit access. The trigger runs as you and emails go out from your address; owners only need a valid email in column C. The body links to the spreadsheet, so remove that line or link to a filtered view if owners should not see the full tracker.
