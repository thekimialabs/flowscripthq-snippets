// Delete Rows Based on a Cell Value in Google Sheets with Apps Script
// Tutorial: https://flowscripthq.blogspot.com/2026/12/delete-rows-based-on-cell-value-in.html

function deleteRowsByValue() {
  // ----- Settings: change these four lines -----
  var SHEET_NAME = 'Orders';        // Sheet tab name
  var COLUMN_LETTER = 'D';          // Column to check (D = Status here)
  var TARGET_VALUE = 'Cancelled';   // Delete rows where the column equals this
  var DRY_RUN = true;               // true = log only, false = delete rows
  // ---------------------------------------------

  var lock = LockService.getDocumentLock();
  if (!lock) {
    throw new Error('This script must be bound to the spreadsheet. Open it from Extensions, then Apps Script.');
  }
  if (!lock.tryLock(30000)) {
    throw new Error('Another run is still in progress. Wait for it to finish, then try again.');
  }

  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sheet) {
      throw new Error('No sheet tab named "' + SHEET_NAME + '"');
    }

    var columnIndex = columnLetterToIndex_(COLUMN_LETTER);
    if (columnIndex > sheet.getMaxColumns()) {
      throw new Error('Column ' + COLUMN_LETTER + ' is outside this sheet.');
    }
    var lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      Logger.log('No data rows. Nothing to do.');
      return;
    }

    // Read the check column in one call, rows 2 to the end.
    var values = sheet.getRange(2, columnIndex, lastRow - 1, 1).getValues();
    var target = String(TARGET_VALUE).trim().toLowerCase();

    var matchingRows = [];
    for (var i = 0; i < values.length; i++) {
      var cellText = String(values[i][0]).trim().toLowerCase();
      if (cellText === target) {
        matchingRows.push(i + 2); // +2: array starts at row 2
      }
    }

    if (matchingRows.length === 0) {
      Logger.log('No rows matched "' + TARGET_VALUE + '".');
      return;
    }

    if (DRY_RUN) {
      Logger.log('DRY RUN: would delete ' + matchingRows.length +
        ' row(s): ' + matchingRows.join(', '));
      return;
    }

    // Delete from the bottom up, grouping neighbouring rows
    // into one deleteRows call each.
    var deleted = 0;
    var blockEnd = null;
    var blockStart = null;
    for (var j = matchingRows.length - 1; j >= 0; j--) {
      var row = matchingRows[j];
      if (blockEnd === null) {
        blockEnd = row;
        blockStart = row;
      } else if (row === blockStart - 1) {
        blockStart = row;
      } else {
        sheet.deleteRows(blockStart, blockEnd - blockStart + 1);
        deleted += blockEnd - blockStart + 1;
        blockEnd = row;
        blockStart = row;
      }
    }
    if (blockEnd !== null) {
      sheet.deleteRows(blockStart, blockEnd - blockStart + 1);
      deleted += blockEnd - blockStart + 1;
    }

    SpreadsheetApp.flush();
    Logger.log('Deleted ' + deleted + ' row(s) where column ' +
      COLUMN_LETTER + ' equalled "' + TARGET_VALUE + '".');
  } finally {
    lock.releaseLock();
  }
}

function columnLetterToIndex_(letter) {
  var index = 0;
  var upper = String(letter).trim().toUpperCase();
  if (!/^[A-Z]+$/.test(upper)) {
    throw new Error('COLUMN_LETTER must contain letters only, for example D or AA.');
  }
  for (var i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64);
  }
  return index;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Cleanup')
    .addItem('Delete cancelled rows', 'deleteRowsByValue')
    .addToUi();
}

function deleteRowsByValueFast() {
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Orders');
  var data = sheet.getDataRange().getValues();
  var kept = data.filter(function (row, index) {
    return index === 0 || String(row[3]).trim().toLowerCase() !== 'cancelled';
  });
  Logger.log('Keeping ' + kept.length + ' of ' + data.length + ' rows.');
  sheet.getRange(1, 1, data.length, data[0].length).clearContent();
  if (kept.length > 0) {
    sheet.getRange(1, 1, kept.length, data[0].length).setValues(kept);
  }
}
