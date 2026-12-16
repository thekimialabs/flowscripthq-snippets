// Apps Script: Record Who Edited a Cell or Row in Google Sheets (Last Edited By)
// Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-record-who-edited-cell-or.html
//
// stampEdit(e) is the main function: point an installable On edit trigger at it.
// logEdit(e) is the optional full change log from Step 5 of the tutorial;
// give it its own installable On edit trigger if you want both.

// ===== Settings: change these five values for your sheet =====
const SHEET_NAME = 'Tracker';   // Tab to watch
const FIRST_DATA_COL = 1;       // A: first data column
const LAST_DATA_COL = 6;        // F: last data column
const FIRST_DATA_ROW = 2;       // Row 1 is the header
const STAMP_COL = 7;            // G: Last edited by (H = Last edited at)

function stampEdit(e) {
  if (!e || !e.range) return;

  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;

  const firstRow = Math.max(e.range.getRow(), FIRST_DATA_ROW);
  const lastRow = e.range.getLastRow();
  if (lastRow < firstRow) return;               // Header-only edit

  // Ignore edits that fall entirely outside the data columns
  if (e.range.getColumn() > LAST_DATA_COL) return;
  if (e.range.getLastColumn() < FIRST_DATA_COL) return;

  const editor = (e.user && e.user.getEmail())
    ? e.user.getEmail()
    : 'Unknown editor';
  const now = new Date();
  const rowCount = lastRow - firstRow + 1;

  const stamps = [];
  for (let i = 0; i < rowCount; i++) {
    stamps.push([editor, now]);
  }

  const stampRange = sheet.getRange(firstRow, STAMP_COL, rowCount, 2);
  stampRange.setValues(stamps);
  stampRange.offset(0, 1, rowCount, 1)
    .setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

// ===== Optional: full change log (Step 5) =====

function logEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== SHEET_NAME) return;
  if (e.range.getLastRow() < FIRST_DATA_ROW) return;
  if (e.range.getColumn() > LAST_DATA_COL) return;
  if (e.range.getLastColumn() < FIRST_DATA_COL) return;

  const ss = e.source;
  let log = ss.getSheetByName('Change Log');
  if (!log) {
    log = ss.insertSheet('Change Log');
    log.appendRow(['Timestamp', 'Editor', 'Sheet', 'Cell', 'Old value', 'New value']);
    log.setFrozenRows(1);
  }

  const editor = (e.user && e.user.getEmail())
    ? e.user.getEmail()
    : 'Unknown editor';

  log.appendRow([
    new Date(),
    editor,
    sheet.getName(),
    e.range.getA1Notation(),
    e.oldValue !== undefined ? e.oldValue : '',
    e.value !== undefined ? e.value : ''
  ]);
}
