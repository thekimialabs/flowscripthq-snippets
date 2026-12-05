// How to Send an Automatic Email from Google Sheets When a Cell Changes (Apps Script Trigger Guide)
// Tutorial: https://flowscripthq.blogspot.com/2026/10/how-to-send-automatic-email-from-google.html
// From FlowScriptHQ — https://flowscripthq.blogspot.com

// ===== CONFIG — one entry per watched sheet =====
// Each entry names the sheet, the status column, the trigger values, and the recipient.
// The sheet name match is exact, including case: "tickets" does not match "Tickets".
const WATCHED_SHEETS = [
  { name: "Tickets", column: 3, values: ["Escalated", "Blocked"], recipient: "support@example.com" },
  { name: "Bugs", column: 4, values: ["Critical"], recipient: "engineering@example.com" },
  { name: "Requests", column: 3, values: ["Overdue"], recipient: "manager@example.com" }
];
// ==============================================

function onStatusChange(e) {
  // Attach this as an INSTALLABLE onEdit trigger (Step 3).
  // Do NOT name it onEdit, or it will fire twice.
  if (!e || !e.range) return;

  const range = e.range;
  // Only react to single-cell edits (ignores multi-cell pastes)
  if (range.getWidth() !== 1 || range.getHeight() !== 1) return;

  const sheet = range.getSheet();
  const config = WATCHED_SHEETS.filter(function (entry) {
    return entry.name === sheet.getName();
  })[0];
  if (!config) return;
  if (range.getRow() === 1) return;                 // skip the header row
  if (range.getColumn() !== config.column) return;

  if (config.values.indexOf(e.value) === -1) return; // wrong value — do nothing

  const row = range.getRow();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const data = sheet.getRange(row, 1, 1, sheet.getLastColumn()).getValues()[0];

  sendStatusEmail_(config.recipient, sheet.getName(), data[0], headers, data, row);
  // Mark this row Sent so the daily digest (sendDailyDigest) does not email it again.
  // The Emailed column is found by its header, not by position, so a column
  // added after it is never overwritten. No Emailed header means no marking.
  const emailedCol = headers.indexOf("Emailed") + 1;
  if (emailedCol > 0) sheet.getRange(row, emailedCol).setValue("Sent");
}

function formatCellValue_(value) {
  // Dates arrive from the sheet as Date objects; without this they print as
  // a long JavaScript date string in the email. "18 Nov 2026" stays readable.
  if (value instanceof Date) {
    return Utilities.formatDate(value, Session.getScriptTimeZone(), "d MMM yyyy");
  }
  return value === undefined || value === null ? "" : String(value);
}

function sendStatusEmail_(recipient, sheetName, title, headers, data, rowNumber) {
  const rows = headers.map(function (header, i) {
    const value = formatCellValue_(data[i]);
    const safe = value.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
    return "<tr><td><strong>" + header + "</strong></td><td>" + safe + "</td></tr>";
  }).join("");
  const htmlBody = "<p>A row was just marked in the <strong>" + sheetName + "</strong> sheet.</p>" +
    "<table border='1' cellpadding='6' cellspacing='0'><tbody>" + rows + "</tbody></table>" +
    "<p>Row number: " + rowNumber + "</p>";
  const plainBody = "A row was just marked in the '" + sheetName + "' sheet.\n\n" +
    headers.map(function (header, i) { return header + ": " + formatCellValue_(data[i]); }).join("\n") +
    "\n\nRow number: " + rowNumber;
  MailApp.sendEmail({
    to: recipient,
    subject: sheetName + ": " + title,
    body: plainBody,
    htmlBody: htmlBody
  });
}

function sendDailyDigest() {
  WATCHED_SHEETS.forEach(function (config) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(config.name);
    if (!sheet) return;
    const values = sheet.getDataRange().getValues();
    const headers = values[0];
    // Find the Sent column by its header, never by position. The reader adds
    // a column headed exactly "Emailed" in row 1. If that header is missing,
    // skip the sheet rather than writing "Sent" into the wrong column.
    const sentCol = headers.indexOf("Emailed") + 1;
    if (sentCol === 0) return;
    const rowsToSend = [];
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (config.values.indexOf(row[config.column - 1]) === -1) continue;
      if (row[sentCol - 1] === "Sent") continue;
      rowsToSend.push({ index: i + 1, data: row });
    }
    if (!rowsToSend.length) return;
    const lines = rowsToSend.map(function (item) {
      return item.data[0] + " (" + item.data[config.column - 1] + ")";
    }).join("\n");
    MailApp.sendEmail(config.recipient, "Daily digest: " + config.name, "Rows needing attention in " + config.name + ":\n\n" + lines);
    rowsToSend.forEach(function (item) {
      sheet.getRange(item.index, sentCol).setValue("Sent");
    });
  });
}

function createStatusTrigger() {
  // Run this function ONCE manually to install the trigger.
  // Running it five times creates five triggers and five emails per edit.
  ScriptApp.newTrigger('onStatusChange')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
}
