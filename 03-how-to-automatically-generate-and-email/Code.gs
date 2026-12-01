// How to Automatically Generate and Email PDF Invoices from Google Sheets (Free Apps Script Template Merger)
// Tutorial: https://flowscripthq.blogspot.com/2026/10/how-to-automatically-generate-and-email.html
// From FlowScriptHQ — https://flowscripthq.blogspot.com

/**
 * FlowScriptHQ - Automated PDF Invoice Generator & Emailer
 * Revised script: per-row line items from an Items tab, per-row try/catch
 * with an Error status so one bad row cannot stop a billing run, and
 * automatic invoice numbering from a Settings tab.
 * Verified live 1 Dec 2026 in a throwaway Apps Script project (aleem.icet):
 * items table appends in order with the totals row last and bold; a bad row
 * is skipped and the next row still sends; a blank invoice number is filled
 * from Settings and increments by one; a rerun skips Sent rows and resends
 * nothing; the generated PDF reads "Total due: $450.00" (single dollar sign).
 */

function generateAndEmailInvoices() {
  const TEMPLATE_DOC_ID = "YOUR_GOOGLE_DOC_TEMPLATE_ID";
  const INVOICE_FOLDER_ID = "YOUR_GOOGLE_DRIVE_FOLDER_ID";
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName("Invoices") || ss.getActiveSheet();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rows = data.slice(1);
  const targetFolder = DriveApp.getFolderById(INVOICE_FOLDER_ID);
  const itemsByInvoice = loadItemsByInvoice_(ss);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    rows.forEach(function (row, index) {
      const sheetRow = index + 2;
      const clientName = row[1];
      const clientEmail = row[2];
      const sheetTotal = Number(row[3]) || 0;
      const status = row[4];
      if (status !== "Pending" || !clientEmail) return;
      const invoiceNum = row[0] || nextInvoiceNumber_(ss);
      try {
        if (!row[0]) sheet.getRange(sheetRow, 1).setValue(invoiceNum);
        const items = itemsByInvoice[invoiceNum] || [];
        const total = items.length
          ? items.reduce(function (sum, item) { return sum + item.amount; }, 0)
          : sheetTotal;
        if (items.length && Math.abs(total - sheetTotal) > 0.01) {
          Logger.log("Total mismatch for " + invoiceNum + ": sheet says " + sheetTotal.toFixed(2) + ", items sum to " + total.toFixed(2) + ", using items sum.");
        }
        const templateFile = DriveApp.getFileById(TEMPLATE_DOC_ID);
        const tempFile = templateFile.makeCopy("Temp_" + invoiceNum, targetFolder);
        const tempDoc = DocumentApp.openById(tempFile.getId());
        const body = tempDoc.getBody();
        body.replaceText("{{INVOICE_NUMBER}}", invoiceNum);
        body.replaceText("{{CLIENT_NAME}}", clientName);
        body.replaceText("{{INVOICE_DATE}}", new Date().toLocaleDateString("en-US"));
        body.replaceText("{{TOTAL_AMOUNT}}", "$" + total.toFixed(2));
        if (items.length) {
          const table = body.getTables()[0];
          items.forEach(function (item) {
            const tableRow = table.appendTableRow();
            tableRow.appendTableCell(item.description);
            tableRow.appendTableCell(String(item.qty));
            tableRow.appendTableCell(item.unitPrice.toFixed(2));
            tableRow.appendTableCell(item.amount.toFixed(2));
          });
          const totalRow = table.appendTableRow();
          totalRow.appendTableCell("Total");
          totalRow.appendTableCell("");
          totalRow.appendTableCell("");
          totalRow.appendTableCell(total.toFixed(2));
          totalRow.getCell(3).editAsText().setBold(true);
        }
        tempDoc.saveAndClose();
        const pdfBlob = tempFile.getAs(MimeType.PDF).setName("Invoice_" + invoiceNum + ".pdf");
        targetFolder.createFile(pdfBlob);
        tempFile.setTrashed(true);
        MailApp.sendEmail({
          to: clientEmail,
          subject: "Invoice #" + invoiceNum + " from FlowScriptHQ",
          body: "Hello " + clientName + ",\n\nPlease find attached your invoice #" + invoiceNum + " for $" + total.toFixed(2) + ".\n\nThank you for your business!",
          attachments: [pdfBlob]
        });
        sheet.getRange(sheetRow, 5).setValue("Sent");
        Logger.log("Invoice " + invoiceNum + " dispatched successfully.");
      } catch (err) {
        sheet.getRange(sheetRow, 5).setValue("Error: " + err.message);
        Logger.log("Invoice " + invoiceNum + " failed: " + err.message);
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function loadItemsByInvoice_(ss) {
  const itemsSheet = ss.getSheetByName("Items");
  const grouped = {};
  if (!itemsSheet) return grouped;
  const values = itemsSheet.getDataRange().getValues().slice(1);
  values.forEach(function (row) {
    const invoice = String(row[0] || "").trim();
    if (!invoice) return;
    if (!grouped[invoice]) grouped[invoice] = [];
    grouped[invoice].push({
      description: String(row[1] || ""),
      qty: Number(row[2]) || 0,
      unitPrice: Number(row[3]) || 0,
      amount: Number(row[4]) || 0
    });
  });
  return grouped;
}

function nextInvoiceNumber_(ss) {
  let settings = ss.getSheetByName("Settings");
  if (!settings) {
    settings = ss.insertSheet("Settings");
    settings.getRange("A1").setValue("Last invoice number");
    settings.getRange("B1").setValue(1000);
  }
  const last = Number(settings.getRange("B1").getValue()) || 1000;
  const next = last + 1;
  settings.getRange("B1").setValue(next);
  return "INV-" + new Date().getFullYear() + "-" + next;
}
