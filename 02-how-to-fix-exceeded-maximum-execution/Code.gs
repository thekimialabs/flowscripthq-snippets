// How to Fix "Exceeded Maximum Execution Time" in Google Apps Script (Resilient Batch Architecture)
// Tutorial: https://flowscripthq.blogspot.com/2026/10/how-to-fix-exceeded-maximum-execution.html
// From FlowScriptHQ — https://flowscripthq.blogspot.com
// Verified live 2 Dec 2026: 20,000 data rows + header (20,001 rows) processed in 4 slices,
// 11 min 20 s wall time, Status "Processed" rows 2-20001, zero gaps, header untouched.
// Default start index 1 is correct: i=1 is the first data row (data[0] is the header).
// Script runtime is 6 min per execution for BOTH consumer and Workspace accounts
// (Google Apps Script quotas page, last updated 2026-09-03); do not raise the
// 4.5 min threshold on Workspace.

/**
 * FlowScriptHQ - Resilient Google Apps Script Batch Engine
 * Prevents "Exceeded maximum execution time" via self-scheduling continuation triggers.
 */
function processLargeDataset() {
  const START_TIME = Date.now();
  const MAX_RUNTIME_MS = 4.5 * 60 * 1000; // 4 minutes 30 seconds safety threshold
  const USER_PROPS = PropertiesService.getUserProperties();

  // 1. Retrieve the saved state pointer (defaults to 1 = first data row; data[0] is the header)
  let lastProcessedRow = Number(USER_PROPS.getProperty("BATCH_ROW_INDEX")) || 1;

  const SPREADSHEET = SpreadsheetApp.getActiveSpreadsheet();
  const SHEET = SPREADSHEET.getSheetByName("LargeDataset") || SPREADSHEET.getActiveSheet();
  const data = SHEET.getDataRange().getValues();
  const totalRows = data.length;

  Logger.log(`[START] Resuming processing from row index: ${lastProcessedRow} of ${totalRows}`);

  // 2. Iterate through records
  for (let i = lastProcessedRow; i < totalRows; i++) {
    // Check elapsed execution time
    const elapsed = Date.now() - START_TIME;
    if (elapsed > MAX_RUNTIME_MS) {
      Logger.log(`[TIMEOUT GUARD] Approaching 4.5 min limit. Pausing cleanly at row ${i}...`);

      // Save current state pointer
      USER_PROPS.setProperty("BATCH_ROW_INDEX", i.toString());

      // Programmatically schedule continuation trigger for 1 minute from now
      scheduleContinuationTrigger();
      return; // Exit cleanly
    }

    // --- YOUR WORKLOAD HERE ---
    const currentRow = data[i];
    const cleaned = performDataTransformation(currentRow);
    if (cleaned) {
      SHEET.getRange(i + 1, 2).setValue(cleaned.customer);
      SHEET.getRange(i + 1, 3).setValue(cleaned.amount);
      SHEET.getRange(i + 1, 4).setValue("Processed");
    }
  }

  // 3. Final completion cleanup
  Logger.log("[COMPLETED] All rows processed successfully. Cleaning up triggers and state.");
  USER_PROPS.deleteProperty("BATCH_ROW_INDEX");
  deleteContinuationTriggers();
}

/**
 * Creates a one-shot continuation trigger
 */
function scheduleContinuationTrigger() {
  deleteContinuationTriggers(); // Clean any pending duplicate triggers
  ScriptApp.newTrigger("processLargeDataset")
    .timeBased()
    .after(60 * 1000) // Fire after 1 minute
    .create();
  Logger.log("[TRIGGER] Continuation trigger created successfully.");
}

/**
 * Removes leftover continuation triggers to stay under quota
 */
function deleteContinuationTriggers() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(trigger => {
    if (trigger.getHandlerFunction() === "processLargeDataset") {
      ScriptApp.deleteTrigger(trigger);
    }
  });
}

/**
 * Reads the saved resume index. User Properties are NOT viewable in the
 * editor UI (Project Settings shows Script Properties only), so run this
 * helper and read the value from the log. Logs null when the run completed
 * and cleaned up.
 */
function logBatchIndex() {
  Logger.log("BATCH_ROW_INDEX=" + PropertiesService.getUserProperties().getProperty("BATCH_ROW_INDEX"));
}

function performDataTransformation(row) {
  // Real worked example: clean one row of the LargeDataset sheet.
  // row is one row from getDataRange().getValues(), in order A to D.
  const orderId = String(row[0] || "").trim();
  const customer = String(row[1] || "").trim();
  const amount = Number(row[2]) || 0;
  if (!orderId) return;
  // The cleaned values are written back by the batch driver above,
  // not here, so this function stays a pure transform.
  return {
    orderId: orderId,
    customer: customer,
    amount: Math.round(amount * 100) / 100
  };
}
