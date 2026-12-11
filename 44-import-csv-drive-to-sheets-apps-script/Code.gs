/**
 * Import CSV From Google Drive to Google Sheets
 * Tutorial: https://flowscripthq.blogspot.com/2026/12/apps-script-import-csv-from-google.html
 *
 * Paste into Code.gs of a script bound to your spreadsheet, then replace the
 * two folder IDs and check the sheet name and mode in CONFIG.
 */
// ===== Configuration =====
const CONFIG = {
  inboxFolderId: 'PASTE_CSV_INBOX_FOLDER_ID',
  archiveFolderId: 'PASTE_CSV_ARCHIVE_FOLDER_ID', // '' to skip archiving
  sheetName: 'Import',
  mode: 'replace',   // 'replace' clears the tab, 'append' adds rows
  delimiter: ',',    // use ';' for European Excel exports
  keyColumn: 0       // append only: 0 = off, 1 = column A, 2 = column B
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('CSV Import')
    .addItem('Import newest CSV', 'importNewestCsv')
    .addToUi();
}

function importNewestCsv() {
  const file = getNewestCsvFile_(CONFIG.inboxFolderId);
  if (!file) {
    Logger.log('No CSV file found in the inbox folder.');
    return;
  }
  importFile_(file);
}

function importFile_(file) {
  let text = file.getBlob().getDataAsString('UTF-8');
  text = text.replace(/^\uFEFF/, ''); // strip byte order mark

  const rows = Utilities.parseCsv(text, CONFIG.delimiter)
    .filter(row => row.some(cell => cell !== ''));
  if (rows.length === 0) {
    Logger.log('File %s is empty. Nothing imported.', file.getName());
    return;
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.sheetName);
  if (!sheet) throw new Error('No tab named ' + CONFIG.sheetName);

  const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
  const padded = rows.map(row => {
    const copy = row.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });

  if (CONFIG.mode === 'replace') {
    sheet.clearContents();
    sheet.getRange(1, 1, padded.length, width).setValues(padded);
  } else {
    const hasData = sheet.getLastRow() > 0;
    let toWrite = hasData ? padded.slice(1) : padded; // skip header
    if (hasData && CONFIG.keyColumn > 0) {
      const existing = sheet.getLastRow() > 1
        ? new Set(sheet.getRange(2, CONFIG.keyColumn, sheet.getLastRow() - 1, 1)
            .getValues().flat().map(String))
        : new Set();
      toWrite = toWrite.filter(
        row => !existing.has(String(row[CONFIG.keyColumn - 1])));
    }
    if (toWrite.length > 0) {
      sheet.getRange(sheet.getLastRow() + 1, 1, toWrite.length, width)
        .setValues(toWrite);
    }
  }

  if (CONFIG.archiveFolderId) {
    file.moveTo(DriveApp.getFolderById(CONFIG.archiveFolderId));
  }
  Logger.log('Processed %s rows including the header from %s', padded.length, file.getName());
}

function getNewestCsvFile_(folderId) {
  const files = DriveApp.getFolderById(folderId).getFiles();
  let newest = null;
  while (files.hasNext()) {
    const file = files.next();
    if (file.isTrashed() || !/\.csv$/i.test(file.getName())) continue;
    if (!newest || file.getLastUpdated() > newest.getLastUpdated()) {
      newest = file;
    }
  }
  return newest;
}

function importAllCsvs() {
  const iterator = DriveApp.getFolderById(CONFIG.inboxFolderId).getFiles();
  const files = [];
  while (iterator.hasNext()) {
    const file = iterator.next();
    if (!file.isTrashed() && /\.csv$/i.test(file.getName())) files.push(file);
  }
  files.sort((a, b) => a.getLastUpdated() - b.getLastUpdated());
  files.forEach(file => importFile_(file));
}

function importCsvFromUrl() {
  const url = 'https://example.com/export.csv';
  const text = UrlFetchApp.fetch(url).getContentText('UTF-8')
    .replace(/^\uFEFF/, '');
  const rows = Utilities.parseCsv(text, CONFIG.delimiter)
    .filter(row => row.some(cell => cell !== ''));
  if (rows.length === 0) return;
  const width = rows.reduce((max, row) => Math.max(max, row.length), 0);
  const padded = rows.map(row => {
    const copy = row.slice();
    while (copy.length < width) copy.push('');
    return copy;
  });
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName(CONFIG.sheetName);
  if (!sheet) throw new Error('No tab named ' + CONFIG.sheetName);
  sheet.clearContents();
  sheet.getRange(1, 1, padded.length, width).setValues(padded);
}
