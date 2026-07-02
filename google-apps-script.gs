/**
 * KiPower Taekwondo Academy - Google Apps Script
 * Handles Google Sheet data storage and retrieval
 * Deploy as Web App: Execute as: Me, Access: Anyone
 */

// ── SHEET CONFIGURATION ──────────────────────────────────────────────────────
const SHEET_ID = 'YOUR_GOOGLE_SHEET_ID_HERE'; // Replace with your Sheet ID
const SHEET_NAME = 'Fees Entries';
const PARENTS_SHEET_NAME = 'Parents Groups';

// Get spreadsheet and sheets
function getSpreadsheet() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function getFeesSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    initializeFeesSheet(sheet);
  }
  return sheet;
}

function getParentsSheet() {
  const ss = getSpreadsheet();
  let sheet = ss.getSheetByName(PARENTS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(PARENTS_SHEET_NAME);
    initializeParentsSheet(sheet);
  }
  return sheet;
}

// ── INITIALIZE SHEETS ───────────────────────────────────────────────────────
function initializeFeesSheet(sheet) {
  const headers = [
    'Receipt No', 'Student Name', 'Branch', "Parent's Name", 'WhatsApp No',
    'Fees Type', 'Amount (₹)', 'Payment Date', 'Payment Method', 'Status',
    'Reference No', 'Submitted By', 'Timestamp'
  ];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(1, 1, 1, headers.length).setBackground('#D72B2B');
  sheet.getRange(1, 1, 1, headers.length).setFontColor('white');
}

function initializeParentsSheet(sheet) {
  const headers = ['Group Name', 'Parent Name', 'WhatsApp No', 'Student Name', 'Branch', 'Added Date'];
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  sheet.getRange(1, 1, 1, headers.length).setBackground('#0F0F0F');
  sheet.getRange(1, 1, 1, headers.length).setFontColor('white');
}

// ── MAIN HANDLER (Web App Entry Point) ───────────────────────────────────
function doGet(e) {
  try {
    const action = e.parameter.action || 'read';
    const callback = e.parameter.callback || 'kipowerReadCallback';

    if (action === 'read') {
      return handleRead(callback);
    } else if (action === 'parents') {
      return handleParentsRead(callback);
    }

    return buildJsonResponse({ success: false, error: 'Invalid action' }, callback);
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

function doPost(e) {
  try {
    const action = e.parameter.action || 'write';
    const callback = e.parameter.callback || 'kipowerCallback';

    if (action === 'write') {
      return handleWrite(e.parameter, callback);
    } else if (action === 'addParent') {
      return handleAddParent(e.parameter, callback);
    }

    return buildJsonResponse({ success: false, error: 'Invalid action' }, callback);
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

// ── READ ALL FEES ENTRIES ────────────────────────────────────────────────────
function handleRead(callback) {
  try {
    const sheet = getFeesSheet();
    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      // Only headers, no data
      return buildJsonResponse({ success: true, rows: [] }, callback);
    }

    // Convert rows to objects
    const headers = data[0];
    const rows = [];

    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      if (row[0]) { // Check if Receipt No exists
        rows.push({
          rno: row[0],
          sName: row[1],
          sBranch: row[2],
          pName: row[3],
          pPhone: row[4],
          feeType: row[5],
          amt: parseFloat(row[6]) || 0,
          dateStr: row[7],
          rawDate: formatDateForInput(row[7]),
          mode: row[8],
          status: row[9],
          txnRef: row[10],
          submittedBy: row[11]
        });
      }
    }

    return buildJsonResponse({ success: true, rows: rows }, callback);
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

// ── WRITE NEW FEE ENTRY ──────────────────────────────────────────────────────
function handleWrite(params, callback) {
  try {
    const sheet = getFeesSheet();
    const row = [
      params.rno,
      params.sName,
      params.sBranch,
      params.pName,
      params.pPhone,
      params.feeType,
      parseFloat(params.amt) || 0,
      params.dateStr,
      params.mode,
      params.status,
      params.txnRef || '',
      params.submittedBy || 'Unknown',
      new Date().toLocaleString('en-IN')
    ];

    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);

    return buildJsonResponse(
      { success: true, savedRow: lastRow + 1, message: 'Entry saved successfully' },
      callback
    );
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

// ── ADD PARENT TO GROUP ──────────────────────────────────────────────────────
function handleAddParent(params, callback) {
  try {
    const sheet = getParentsSheet();
    const row = [
      params.groupName || 'Default Group',
      params.parentName,
      params.whatsappNo,
      params.studentName,
      params.branch,
      new Date().toLocaleDateString('en-IN')
    ];

    const lastRow = sheet.getLastRow();
    sheet.getRange(lastRow + 1, 1, 1, row.length).setValues([row]);

    return buildJsonResponse(
      { success: true, savedRow: lastRow + 1, message: 'Parent added to group' },
      callback
    );
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

// ── READ PARENTS GROUPS ──────────────────────────────────────────────────────
function handleParentsRead(callback) {
  try {
    const sheet = getParentsSheet();
    const data = sheet.getDataRange().getValues();

    if (data.length <= 1) {
      return buildJsonResponse({ success: true, groups: {} }, callback);
    }

    const groups = {};
    for (let i = 1; i < data.length; i++) {
      const row = data[i];
      const groupName = row[0] || 'Default Group';

      if (!groups[groupName]) {
        groups[groupName] = [];
      }

      groups[groupName].push({
        parentName: row[1],
        whatsappNo: row[2],
        studentName: row[3],
        branch: row[4]
      });
    }

    return buildJsonResponse({ success: true, groups: groups }, callback);
  } catch (err) {
    return buildJsonResponse({ success: false, error: err.toString() }, callback);
  }
}

// ── UTILITY FUNCTIONS ────────────────────────────────────────────────────────
function buildJsonResponse(data, callback) {
  const jsonString = JSON.stringify(data);
  return ContentService.createTextOutput(callback + '(' + jsonString + ')')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function formatDateForInput(dateStr) {
  // Convert "02-Jul-2026" to "2026-07-02" for HTML input
  if (!dateStr) return '';

  try {
    const date = new Date(dateStr);
    const year = date.getFullYear();
    const month = String(date.getMonth() + 1).padStart(2, '0');
    const day = String(date.getDate()).padStart(2, '0');
    return year + '-' + month + '-' + day;
  } catch (e) {
    return '';
  }
}

// ── TESTING FUNCTIONS (Run from Script Editor) ──────────────────────────────
function testWrite() {
  const params = {
    rno: 'KTP1234567',
    sName: 'Raj Kumar',
    sBranch: 'Pimpri',
    pName: 'Mr. Kumar',
    pPhone: '919876543210',
    feeType: 'Monthly Fees',
    amt: '5000',
    dateStr: '02-Jul-2026',
    mode: 'Cash',
    status: 'Paid',
    txnRef: 'REF001',
    submittedBy: 'Admin'
  };

  const result = handleWrite(params, 'testCallback');
  Logger.log(result);
}

function testRead() {
  const result = handleRead('testCallback');
  Logger.log(result);
}

// ── DEPLOY INSTRUCTIONS ──────────────────────────────────────────────────────
/*
  HOW TO DEPLOY THIS SCRIPT:

  1. Go to Google Apps Script: https://script.google.com
  2. Create a new project
  3. Replace the default code with this script
  4. Replace 'YOUR_GOOGLE_SHEET_ID_HERE' with your actual Google Sheet ID
     - Find it in the URL: docs.google.com/spreadsheets/d/[SHEET_ID]/edit
  5. Click "Deploy" > "New Deployment"
  6. Select type: "Web app"
  7. Execute as: "Me"
  8. Access: "Anyone"
  9. Click "Deploy"
  10. Copy the deployment URL
  11. Paste it in the HTML file, replacing the SHEET_URL variable

  EXAMPLE DEPLOYMENT URL:
  https://script.google.com/macros/s/AKfycbx.../usercontent

  Your file is now connected to Google Sheets! 🎉
*/
