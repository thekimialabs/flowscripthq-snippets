// How to Connect Webhooks to Google Sheets Without Third-Party Tools (Zero-Cost Web App Endpoint)
// Tutorial: https://flowscripthq.blogspot.com/2026/10/how-to-connect-webhooks-to-google.html
// From FlowScriptHQ — https://flowscripthq.blogspot.com

/**
 * FlowScriptHQ - Serverless Webhook Endpoint for Google Sheets
 * Revised receiver: shared-secret check, JSON and form-encoded branches,
 * duplicate (idempotency) check, formula-injection guard, and an error log.
 * Replaces the original receiver (Webhook_Log tab) with a Webhook Logs tab
 * carrying Timestamp, Source, Event, ID, Amount, Payload.
 * Verified live 1 Dec 2026 in a throwaway Apps Script project (aleem.icet):
 * 302 on no-follow with the row still landing; {"status":"ok"} on first
 * delivery, {"status":"duplicate"} on a repeat; form-encoded repeated fields
 * join to "apps, sheets, api"; wrong key writes one error-log row and no
 * main-log row; malformed JSON writes one error-log row with the raw payload;
 * safeCell_ stores " =1+1" with a leading space.
 */

function setWebhookSecret() {
  PropertiesService.getScriptProperties().setProperty('WEBHOOK_SECRET', 'paste-a-long-random-secret-here');
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  let locked = false;
  try {
    lock.waitLock(10000);
    locked = true;
  } catch (err) {
    return jsonReply_({ status: 'error', error: 'busy_retry' });
  }
  try {
    const secret = PropertiesService.getScriptProperties().getProperty('WEBHOOK_SECRET');
    if (secret && e.parameter.key !== secret) {
      logError_('', '', '', e.postData ? e.postData.contents : '', 'unauthorized: wrong key');
      return jsonReply_({ status: 'error', error: 'unauthorized' });
    }
    if (!e.postData || !e.postData.contents) {
      logError_('', '', '', '', 'empty_body');
      return jsonReply_({ status: 'error', error: 'empty_body' });
    }
    let data;
    const type = String(e.postData.type || '').toLowerCase();
    if (type.indexOf('application/json') !== -1) {
      data = JSON.parse(e.postData.contents);
    } else if (type.indexOf('application/x-www-form-urlencoded') !== -1) {
      data = flattenParams_(e.parameters);
    } else {
      data = { raw: e.postData.contents };
    }
    const source = safeCell_(data.source || '');
    const event = safeCell_(data.event || data.type || '');
    const eventId = String(data.id || data.event_id || '');
    const amount = safeCell_(data.amount === undefined ? '' : data.amount);
    const sheet = getOrCreateLogSheet_();
    if (eventId && isDuplicate_(sheet, eventId)) {
      return jsonReply_({ status: 'duplicate', id: eventId });
    }
    sheet.appendRow([new Date(), source, event, eventId, amount, JSON.stringify(data)]);
    return jsonReply_({ status: 'ok', id: eventId });
  } catch (err) {
    logError_('', '', '', e.postData ? e.postData.contents : '', err.message);
    return jsonReply_({ status: 'error', message: err.message });
  } finally {
    if (locked) lock.releaseLock();
  }
}

function jsonReply_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function flattenParams_(params) {
  const out = {};
  Object.keys(params || {}).forEach(function (key) {
    if (key === 'key') return; // Never store the secret in the sheet.
    const values = params[key] || [];
    out[key] = values.length === 1 ? values[0] : values.join(', ');
  });
  return out;
}

function safeCell_(value) {
  const text = String(value === undefined || value === null ? '' : value);
  if (/^[=+\-@]/.test(text)) return ' ' + text;
  return text;
}

function getOrCreateLogSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName('Webhook Logs');
  if (!sheet) {
    sheet = ss.insertSheet('Webhook Logs');
    sheet.appendRow(['Timestamp', 'Source', 'Event', 'ID', 'Amount', 'Payload']);
  }
  return sheet;
}

function isDuplicate_(sheet, eventId) {
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return false;
  const ids = sheet.getRange(2, 4, lastRow - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === eventId) return true;
  }
  return false;
}

function logError_(source, event, eventId, raw, message) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('Webhook Errors');
    if (!sheet) {
      sheet = ss.insertSheet('Webhook Errors');
      sheet.appendRow(['Timestamp', 'Source', 'Event', 'ID', 'Raw payload', 'Error']);
    }
    sheet.appendRow([new Date(), source || '', event || '', eventId || '', String(raw || '').slice(0, 5000), String(message || '')]);
  } catch (err) {
    Logger.log('Error log failed: ' + err.message);
  }
}
