/****************************************************
 * DigitalDas × Bolna.ai — Calls + Webhook + Recordings + Dashboard
 * FILE: Code.gs
 ****************************************************/

// === CONFIG — change to your values =================
const API_KEY = 'bn-c21f7fd008eb4da497af505f2be37dd7';
const AGENT_ID = '3a9203c0-061c-4f34-8398-0dd552b10be5';
const FROM_PHONE_NUMBER = '+918031273295';
const SHEET_NAME = 'Sheet1';
const API_BASE = 'https://api.bolna.ai';
const BATCH_SIZE = 5;
const TRIGGER_INTERVAL_MINUTES = 1;

// === COLUMN MAP (1-based) ===========================
const COL_EXECUTION_ID     = 3;  // C
const COL_STATUS           = 4;  // D
const COL_CALL_RESULTS     = 5;  // E
const COL_PROCESSED        = 6;  // F (TRUE after we trigger)
const COL_INTEREST         = 7;  // G
const COL_MEETING_BOOKED   = 8;  // H
const COL_MEETING_ADDRESS  = 9;  // I
const COL_MEETING_DATETIME = 10; // J
const COL_RECORDING_URL    = 11; // K
const COL_PLAY_LINK        = 12; // L

// === UTIL: ensure sheet exists ======================
function _sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const s = ss.getSheetByName(SHEET_NAME);
  if (!s) throw new Error('Sheet "' + SHEET_NAME + '" not found.');
  return s;
}

// === EXTRACTOR: parse extracted data / summary ======
function extractCallData_(cellValue) {
  if (!cellValue) return { interest: '', booked: '', address: '', dt: '' };
  const text = String(cellValue).trim();
  let interest = '', booked = '', address = '', dt = '';

  try {
    const obj = JSON.parse(text);
    const extracted = obj.extracted_data || obj || {};

    if (extracted.intent_detection) {
      const lc = String(extracted.intent_detection).toLowerCase();
      interest = lc.includes('not interested') ? 'Not Interested'
               : lc.includes('interested')     ? 'Interested'
               : '';
    }

    if (extracted.meeting_booked_or_not) {
      const lc = String(extracted.meeting_booked_or_not).toLowerCase();
      booked = lc.includes('yes') ? 'Yes'
             : lc.includes('no')  ? 'No'
             : extracted.meeting_booked_or_not;
    }

    if (extracted.meeting_address) address = extracted.meeting_address;

    if (extracted.meeting_date_and_time) {
      dt = String(extracted.meeting_date_and_time).trim();
    } else {
      const d = extracted.meeting_date ? String(extracted.meeting_date).trim() : '';
      const t = extracted.meeting_time ? String(extracted.meeting_time).trim() : '';
      if (d || t) dt = [d, t].filter(Boolean).join(' ');
    }

  } catch (e) {
    const lc = text.toLowerCase();
    if (lc.includes('"intent_detection":"not interested"')) interest = 'Not Interested';
    else if (lc.includes('"intent_detection":"interested"')) interest = 'Interested';

    if (lc.includes('"meeting_booked_or_not":"yes"')) booked = 'Yes';
    else if (lc.includes('"meeting_booked_or_not":"no"')) booked = 'No';

    const addrMatch = text.match(/"meeting_address":"(.*?)"/);
    if (addrMatch) address = addrMatch[1];

    const dtCombined = text.match(/"meeting_date_and_time":"(.*?)"/);
    if (dtCombined) {
      dt = dtCombined[1];
    } else {
      const d1 = text.match(/"meeting_date":"(.*?)"/);
      const t1 = text.match(/"meeting_time":"(.*?)"/);
      const d2 = text.match(/meeting\s*date\s*=\s*([^",]+)[",]?/i);
      const t2 = text.match(/meeting\s*time\s*=\s*([^",]+)[",]?/i);
      const d = d1 ? d1[1] : (d2 ? d2[1] : '');
      const t = t1 ? t1[1] : (t2 ? t2[1] : '');
      if (d || t) dt = [d, t].filter(Boolean).join(' ');
    }
  }

  return { interest, booked, address, dt };
}

function updateCallResultsColumns_(sheet, row, callResultsText) {
  const { interest, booked, address, dt } = extractCallData_(callResultsText);
  sheet.getRange(row, COL_INTEREST).setValue(interest);
  sheet.getRange(row, COL_MEETING_BOOKED).setValue(booked);
  sheet.getRange(row, COL_MEETING_ADDRESS).setValue(address);
  sheet.getRange(row, COL_MEETING_DATETIME).setValue(dt);
}

// === RECORDINGS =====================================
function setRecordingCells_(sheet, row, recordingUrl) {
  if (!recordingUrl) return;
  sheet.getRange(row, COL_RECORDING_URL).setValue(recordingUrl);
  sheet.getRange(row, COL_PLAY_LINK).setFormula(
    `=HYPERLINK("${recordingUrl}", "🎧 Play Recording")`
  );
}

function fetchExecutionRecordingUrl_(executionId) {
  try {
    const resp = UrlFetchApp.fetch(`${API_BASE}/executions/${executionId}`, {
      method: 'get',
      headers: { Authorization: `Bearer ${API_KEY}` },
      muteHttpExceptions: true,
    });
    const res = JSON.parse(resp.getContentText() || '{}');
    const td = res.telephony_data || {};
    const tr = res.transfer_call_data || {};
    return td.recording_url || tr.recording_url || '';
  } catch (e) {
    Logger.log('fetchExecutionRecordingUrl_ error: ' + e);
    return '';
  }
}

// === WEBHOOK (POST) from Bolna ======================
function doPost(e) {
  try {
    const raw = e && e.postData ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    const id = payload.id;
    const status = payload.status;
    if (!id || !status) throw new Error('Invalid payload: Missing id or status');

    const errorMessage = payload.error_message || '';
    const recipientName = payload.context_details?.recipient_data?.name || '';
    const callResults = {};
    if (payload.extracted_data) callResults.extracted_data = payload.extracted_data;
    if (payload.summary)        callResults.summary        = payload.summary;
    if (errorMessage)           callResults.error_message  = errorMessage;
    if (recipientName)          callResults.recipient_name = recipientName;
    const callResultsStr = JSON.stringify(callResults || {});

    const sheet = _sheet();
    const data = sheet.getDataRange().getValues();

    for (let i = 1; i < data.length; i++) {
      if (data[i][COL_EXECUTION_ID - 1] === id) {
        const row = i + 1;
        const updatedStatus = errorMessage ? `${status} (${errorMessage})` : status;
        sheet.getRange(row, COL_STATUS).setValue(updatedStatus);

        const finals = ['completed','failed','error','canceled','stopped','balance-low','busy','no-answer'];
        if (finals.includes(status)) {
          sheet.getRange(row, COL_CALL_RESULTS).setValue(callResultsStr);
          updateCallResultsColumns_(sheet, row, callResultsStr);
          const recUrl = fetchExecutionRecordingUrl_(id);
          if (recUrl) setRecordingCells_(sheet, row, recUrl);
        }
        break;
      }
    }

    return ContentService.createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    Logger.log('Webhook error: ' + error);
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: error.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// === OUTBOUND: trigger calls for valid rows =========
function triggerBolnaCalls() {
  const sheet = _sheet();
  const data = sheet.getDataRange().getValues();
  const phonePattern = /^[6-9]\d{9}$/; // Indian 10-digit
  let processedCount = 0;

  for (let i = 1; i < data.length && processedCount < BATCH_SIZE; i++) {
    const name = data[i][0];
    const rawPhone = String(data[i][1] || '').trim();
    const alreadyProcessed = data[i][COL_PROCESSED - 1];

    if (!phonePattern.test(rawPhone) || alreadyProcessed === true) continue;

    const phoneNumber = '+91' + rawPhone;
    const payload = {
      agent_id: AGENT_ID,
      recipient_phone_number: phoneNumber,
      from_phone_number: FROM_PHONE_NUMBER,
      user_data: { name: name || 'Unknown' }
    };

    try {
      const response = UrlFetchApp.fetch(`${API_BASE}/call`, {
        method: 'post',
        contentType: 'application/json',
        headers: { Authorization: `Bearer ${API_KEY}` },
        payload: JSON.stringify(payload),
        muteHttpExceptions: true,
      });
      const result = JSON.parse(response.getContentText() || '{}');
      const executionId = result.execution_id;

      if (executionId) {
        sheet.getRange(i + 1, COL_EXECUTION_ID).setValue(executionId);
        sheet.getRange(i + 1, COL_PROCESSED).setValue(true);
        processedCount++;
      } else {
        throw new Error('No execution_id in response');
      }
    } catch (error) {
      Logger.log(`Error triggering call for ${rawPhone}: ${error}`);
      sheet.getRange(i + 1, COL_STATUS).setValue('error');
      sheet.getRange(i + 1, COL_PROCESSED).setValue(true);
      processedCount++;
    }
  }

  cleanOldTriggers_(['triggerBolnaCalls']);
  if (hasUnprocessedRows(sheet, data)) {
    ScriptApp.newTrigger('triggerBolnaCalls')
      .timeBased()
      .after(TRIGGER_INTERVAL_MINUTES * 60 * 1000)
      .create();
  }
}

// === POLLING: check executions & fill results =======
function checkPendingCalls() {
  const sheet = _sheet();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const executionId = data[i][COL_EXECUTION_ID - 1];
    const status = data[i][COL_STATUS - 1];
    if (!executionId || ['completed','failed','error','canceled','stopped'].includes(status)) continue;

    try {
      const response = UrlFetchApp.fetch(`${API_BASE}/executions/${executionId}`, {
        method: 'get',
        headers: { Authorization: `Bearer ${API_KEY}` },
        muteHttpExceptions: true,
      });
      const result = JSON.parse(response.getContentText() || '{}');
      const newStatus = result.status || status;

      sheet.getRange(i + 1, COL_STATUS).setValue(newStatus);

      if (['completed','failed','error','canceled','stopped','balance-low','busy','no-answer'].includes(newStatus)) {
        const callResults = JSON.stringify({
          extracted_data: result.extracted_data || null,
          summary: result.summary || null,
          error_message: result.error_message || null
        });
        sheet.getRange(i + 1, COL_CALL_RESULTS).setValue(callResults);
        updateCallResultsColumns_(sheet, i + 1, callResults);

        const td = result.telephony_data || {};
        const tr = result.transfer_call_data || {};
        const recUrl = td.recording_url || tr.recording_url || '';
        if (recUrl) setRecordingCells_(sheet, i + 1, recUrl);
      }
    } catch (error) {
      Logger.log(`Error polling ${executionId}: ${error}`);
      sheet.getRange(i + 1, COL_STATUS).setValue('error');
    }
  }

  cleanOldTriggers_(['checkPendingCalls']);
  if (hasPendingCalls(sheet, data)) {
    ScriptApp.newTrigger('checkPendingCalls')
      .timeBased()
      .after(5 * 60 * 1000)
      .create();
  }
}

// === BACKFILL: recording URLs for old rows ==========
function backfillRecordings() {
  const sheet = _sheet();
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const executionId = data[i][COL_EXECUTION_ID - 1];
    const existingUrl = data[i][COL_RECORDING_URL - 1];
    if (!executionId || existingUrl) continue;

    const recUrl = fetchExecutionRecordingUrl_(executionId);
    if (recUrl) setRecordingCells_(sheet, i + 1, recUrl);
  }
}

// === HELPERS ========================================
function hasUnprocessedRows(sheet, data) {
  for (let i = 1; i < data.length; i++) {
    const phone = String(data[i][1] || '').trim();
    if (phone && /^[6-9]\d{9}$/.test(phone) && data[i][COL_PROCESSED - 1] !== true) return true;
  }
  return false;
}

function hasPendingCalls(sheet, data) {
  for (let i = 1; i < data.length; i++) {
    const executionId = data[i][COL_EXECUTION_ID - 1];
    const status = data[i][COL_STATUS - 1];
    if (executionId && !['completed','failed','error','canceled','stopped'].includes(status)) return true;
  }
  return false;
}

function cleanOldTriggers_(handlers) {
  const all = ScriptApp.getProjectTriggers();
  handlers.forEach(h => {
    const existing = all.filter(t => t.getHandlerFunction() === h);
    for (let i = 0; i < existing.length - 1; i++) {
      try { ScriptApp.deleteTrigger(existing[i]); } catch (e) {}
    }
  });
}

// === MENU ===========================================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Calling Agent by DigitalDas')
    .addItem('Trigger Calls', 'triggerBolnaCalls')
    .addItem('Check Pending Calls', 'checkPendingCalls')
    .addItem('Backfill Recordings', 'backfillRecordings')
    .addSeparator()
    .addItem('Open Dashboard (URL in Logs)', 'logDashboardUrl_')
    .addToUi();
}

function logDashboardUrl_() {
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getActive().toast('Dashboard URL logged (View → Logs)');
  Logger.log('Dashboard URL: ' + url);
}

// === DASHBOARD (GET) — HTML Service =================
// Tip: add ?ping=1 to your web app URL to sanity-check quickly.
function doGet(e) {
  if (e && e.parameter && e.parameter.ping == '1') {
    return ContentService.createTextOutput('OK');
  }
  const html = HtmlService.createTemplateFromFile('dashboard'); // must be named exactly: dashboard
  html.title = 'DigitalDas – Call Dashboard';
  html.rowsJson = JSON.stringify(getDashboardRows_());
  return html.evaluate()
    .setTitle('DigitalDas – Call Dashboard')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getDashboardRows_() {
  const sheet = _sheet();
  const values = sheet.getDataRange().getValues(); // header + rows
  const rows = [];

  const IDX_NAME           = 0;  // A
  const IDX_PHONE          = 1;  // B
  const IDX_EXECUTION_ID   = 2;  // C
  const IDX_STATUS         = 3;  // D
  const IDX_CALL_RESULTS   = 4;  // E
  const IDX_INTEREST       = 6;  // G
  const IDX_MEET_BOOKED    = 7;  // H
  const IDX_MEET_ADDRESS   = 8;  // I
  const IDX_MEET_DATETIME  = 9;  // J
  const IDX_RECORDING_URL  = 10; // K

  for (let r = 1; r < values.length; r++) {
    const row = values[r];
    rows.push({
      name: row[IDX_NAME] || '',
      phone: row[IDX_PHONE] || '',
      executionId: row[IDX_EXECUTION_ID] || '',
      status: row[IDX_STATUS] || '',
      summaryRaw: row[IDX_CALL_RESULTS] || '',
      interest: row[IDX_INTEREST] || '',
      meetingBooked: row[IDX_MEET_BOOKED] || '',
      meetingAddress: row[IDX_MEET_ADDRESS] || '',
      meetingDateTime: row[IDX_MEET_DATETIME] || '',
      recordingUrl: row[IDX_RECORDING_URL] || ''
    });
  }
  return rows;
}
