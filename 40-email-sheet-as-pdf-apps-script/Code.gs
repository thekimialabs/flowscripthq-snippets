const CONFIG = {
  SHEET_NAME: 'Weekly Report',
  LOG_SHEET_NAME: 'Sent Log',
  RECIPIENTS: 'manager@example.com, finance@example.com',
  CC: '',
  BCC: '',
  SUBJECT_PREFIX: 'Weekly Sales Report',
  FILE_NAME: 'Weekly Sales Report',
  PAGE_SIZE: 'A4',
  LANDSCAPE: false,
  FIT_TO_WIDTH: true,
  SHOW_GRIDLINES: false,
  REPEAT_FROZEN_ROWS: true
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Email PDF')
    .addItem('Send report now', 'sendReportPdf')
    .addToUi();
}

function sendReportPdf() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) {
    throw new Error('Sheet not found: ' + CONFIG.SHEET_NAME);
  }

  const dateStamp = Utilities.formatDate(
    new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
  if (alreadySentToday_(dateStamp)) {
    Logger.log('Report for ' + dateStamp + ' was already sent. Skipping.');
    return;
  }
  const pdfBlob = exportSheetAsPdf_(ss, sheet);
  pdfBlob.setName(CONFIG.FILE_NAME + ' ' + dateStamp + '.pdf');

  const subject = CONFIG.SUBJECT_PREFIX + ' - ' + dateStamp;
  const body = 'Hi,\n\nAttached is the ' + CONFIG.SHEET_NAME +
    ' report for ' + dateStamp + '.\n\n' +
    'This email was sent automatically from Google Sheets.';

  try {
    MailApp.sendEmail({
      to: CONFIG.RECIPIENTS,
      cc: CONFIG.CC || undefined,
      bcc: CONFIG.BCC || undefined,
      subject: subject,
      body: body,
      htmlBody: '<p>Hi,</p><p>Attached is the ' + CONFIG.SHEET_NAME +
        ' report for ' + dateStamp + '.</p>' +
        '<p>This email was sent automatically from Google Sheets.</p>',
      attachments: [pdfBlob]
    });
  } catch (e) {
    logSend_(dateStamp + ' FAILED: ' + e.message,
      CONFIG.RECIPIENTS, pdfBlob.getName());
    throw e;
  }

  logSend_(dateStamp, CONFIG.RECIPIENTS, pdfBlob.getName());
}

function exportSheetAsPdf_(ss, sheet) {
  const params = [
    'format=pdf',
    'gid=' + sheet.getSheetId(),
    'size=' + CONFIG.PAGE_SIZE,
    'portrait=' + (!CONFIG.LANDSCAPE),
    'fitw=' + CONFIG.FIT_TO_WIDTH,
    'sheetnames=false',
    'printtitle=false',
    'pagenum=UNDEFINED',
    'gridlines=' + CONFIG.SHOW_GRIDLINES,
    'fzr=' + CONFIG.REPEAT_FROZEN_ROWS
  ].join('&');

  const url = 'https://docs.google.com/spreadsheets/d/' +
    ss.getId() + '/export?' + params;

  const response = UrlFetchApp.fetch(url, {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true
  });

  if (response.getResponseCode() !== 200) {
    throw new Error('PDF export failed with HTTP ' +
      response.getResponseCode() +
      '. Check that the script has Drive access.');
  }
  return response.getBlob();
}

function logSend_(dateStamp, recipients, fileName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let log = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!log) {
    log = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    log.appendRow(['Date sent', 'Recipients', 'File']);
  }
  log.appendRow([dateStamp, recipients, fileName]);
}

function alreadySentToday_(dateStamp) {
  const log = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!log || log.getLastRow() < 2) return false;
  const dates = log.getRange(2, 1, log.getLastRow() - 1, 1)
    .getValues().flat();
  return dates.some(function(d) {
    if (d instanceof Date) {
      return Utilities.formatDate(d, Session.getScriptTimeZone(),
        'yyyy-MM-dd') === dateStamp;
    }
    return d === dateStamp;
  });
}

function createWeeklyTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  for (const t of triggers) {
    if (t.getHandlerFunction() === 'sendReportPdf') {
      ScriptApp.deleteTrigger(t);
    }
  }
  ScriptApp.newTrigger('sendReportPdf')
    .timeBased()
    .everyWeeks(1)
    .onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(7)
    .create();
}