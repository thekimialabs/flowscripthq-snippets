const CONFIG = {
  PROJECT_ID: 'your-project-id',
  QUERY: 'SELECT word, SUM(word_count) AS total ' +
         'FROM `bigquery-public-data.samples.shakespeare` ' +
         'GROUP BY word ORDER BY total DESC LIMIT 50',
  SHEET_NAME: 'BigQuery Results',
  LOG_SHEET_NAME: 'Run Log'
};

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('BigQuery')
    .addItem('Run query now', 'runBigQueryToSheet')
    .addToUi();
}

function runBigQueryToSheet() {
  const request = { query: CONFIG.QUERY, useLegacySql: false };
  let queryResults = BigQuery.Jobs.query(request, CONFIG.PROJECT_ID);
  const jobId = queryResults.jobReference.jobId;

  // Wait for the job to finish, backing off between checks.
  let sleepMs = 500;
  let polls = 0;
  while (!queryResults.jobComplete && polls < 30) {
    Utilities.sleep(sleepMs);
    sleepMs = Math.min(sleepMs * 2, 10000);
    polls++;
    queryResults = BigQuery.Jobs.getQueryResults(CONFIG.PROJECT_ID, jobId);
  }
  if (!queryResults.jobComplete) {
    throw new Error('BigQuery job ' + jobId + ' did not finish in time.');
  }
  if (queryResults.errors) {
    throw new Error('BigQuery job failed: ' + JSON.stringify(queryResults.errors));
  }

  const headers = queryResults.schema.fields.map(function (field) {
    return field.name;
  });
  const rows = [];
  collectRows(queryResults, rows);
  while (queryResults.pageToken) {
    queryResults = BigQuery.Jobs.getQueryResults(CONFIG.PROJECT_ID, jobId, {
      pageToken: queryResults.pageToken
    });
    collectRows(queryResults, rows);
  }

  writeResults(headers, rows);
  logRun(rows.length);
}

function collectRows(queryResults, out) {
  if (!queryResults.rows) return;
  queryResults.rows.forEach(function (row) {
    out.push(row.f.map(function (cell) {
      return cell.v == null ? '' : cell.v; // BigQuery omits the value entirely for NULLs, so test for undefined as well as null
    }));
  });
}

function writeResults(headers, rows) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(CONFIG.SHEET_NAME);
  sheet.clear();
  const values = [headers].concat(rows);
  sheet.getRange(1, 1, values.length, headers.length).setValues(values);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function logRun(rowCount) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(CONFIG.LOG_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(CONFIG.LOG_SHEET_NAME);
    sheet.appendRow(['Run at', 'Rows written']);
  }
  sheet.appendRow([new Date(), rowCount]);
}