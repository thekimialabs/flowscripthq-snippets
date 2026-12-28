// Apps Script: Send Reminder Emails Before a Due Date in Google Sheets
// Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-send-reminder-emails-before.html

/**
 * Due date reminder emails from Google Sheets.
 * Sheet "Tasks": A Task | B Owner | C Email | D Due date | E Status | F Reminders sent
 * Sends at 7, 3, 1 and 0 days before the due date, plus one overdue notice.
 * Start with DRY_RUN = true. Check the execution log. Then set it to false.
 */
const SHEET_NAME = 'Tasks';
const REMINDER_DAYS = [7, 3, 1, 0];
const DRY_RUN = true;

function sendDueDateReminders() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    Logger.log('Another run is in progress. Exiting.');
    return;
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) throw new Error('Sheet not found: ' + SHEET_NAME);
    const tz = ss.getSpreadsheetTimeZone();
    const today = dateOnly(new Date(), tz);
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const task = String(row[0] || '').trim();
      const owner = String(row[1] || '').trim();
      const email = String(row[2] || '').trim();
      const due = row[3];
      const status = String(row[4] || '').trim().toLowerCase();
      const sentRaw = String(row[5] || '').trim();

      if (!task || !email) continue;
      if (status === 'done' || status === 'complete' ||
          status === 'completed' || status === 'cancelled' || status === 'canceled') continue;
      if (!due || typeof due.getTime !== 'function' || isNaN(due.getTime())) {
        Logger.log('Row ' + (i + 1) + ' skipped: due date is not a real date.');
        continue;
      }
      if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
        Logger.log('Row ' + (i + 1) + ' skipped: invalid email "' + email + '".');
        continue;
      }

      const daysLeft = Math.round((dateOnly(due, tz) - today) / 86400000);
      const stage = reminderStage(daysLeft);
      if (stage === null) continue;

      const sent = sentRaw ? sentRaw.split(',').map(function (s) { return s.trim(); }) : [];
      if (sent.indexOf(String(stage)) !== -1) continue;

      const dueText = Utilities.formatDate(due, tz, 'EEEE, MMMM d, yyyy');
      const when = stage === 'overdue'
        ? 'was due on ' + dueText + ' and is now overdue'
        : stage === 0
          ? 'is due today, ' + dueText
          : 'is due in ' + daysLeft + (daysLeft === 1 ? ' day' : ' days') +
            ', on ' + dueText;
      const subject = (stage === 'overdue' ? 'Overdue: ' : 'Reminder: ') + task;
      const body = 'Hi ' + (owner || 'there') + ',\n\n' +
        '"' + task + '" ' + when + '.\n\n' +
        'Open the tracker: ' + ss.getUrl() + '\n';

      if (DRY_RUN) {
        Logger.log('DRY RUN row ' + (i + 1) + ': would email ' + email +
          ' | ' + subject + ' | stage ' + stage);
      } else {
        if (MailApp.getRemainingDailyQuota() < 1) {
          Logger.log('Daily email quota reached. Stopping at row ' + (i + 1) + '.');
          break;
        }
        MailApp.sendEmail({ to: email, subject: subject, body: body });
        // Mark this stage and every earlier stage as sent, so a late-added
        // row never receives a stale "7 days before" mail after the 3-day one.
        const toMark = stage === 'overdue'
          ? REMINDER_DAYS.map(String).concat('overdue')
          : REMINDER_DAYS.filter(function (d) { return d >= stage; }).map(String);
        toMark.forEach(function (s) {
          if (sent.indexOf(s) === -1) sent.push(s);
        });
        sheet.getRange(i + 1, 6).setValue(sent.join(','));
        Logger.log('Row ' + (i + 1) + ': emailed ' + email + ' | stage ' + stage);
      }
    }
  } finally {
    lock.releaseLock();
  }
}

/** Most urgent reminder point that applies, or null if none is due yet. */
function reminderStage(daysLeft) {
  if (daysLeft < 0) return 'overdue';
  let stage = null;
  REMINDER_DAYS.forEach(function (d) {
    if (daysLeft <= d && (stage === null || d < stage)) stage = d;
  });
  return stage;
}

/** Midnight UTC for the calendar date of `date` in time zone `tz`. */
function dateOnly(date, tz) {
  const parts = Utilities.formatDate(date, tz, 'yyyy-MM-dd').split('-');
  return Date.UTC(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
}

/** Run once to install the daily 8am trigger. Safe to run again. */
function installDailyTrigger() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ScriptApp.getProjectTriggers().forEach(function (trigger) {
    if (trigger.getHandlerFunction() === 'sendDueDateReminders') {
      ScriptApp.deleteTrigger(trigger);
    }
  });
  ScriptApp.newTrigger('sendDueDateReminders')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .inTimezone(ss.getSpreadsheetTimeZone())
    .create();
  Logger.log('Daily trigger installed for about 8am ' +
    ss.getSpreadsheetTimeZone() + '.');
}
