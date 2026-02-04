// =============================================================
// Google Apps Script — paste this into Extensions > Apps Script
// in your Google Sheet, then Deploy > Web App (access: Anyone)
// =============================================================

const SHEET_NAME = 'Responses';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME)
      || SpreadsheetApp.getActiveSpreadsheet().insertSheet(SHEET_NAME);

    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        'Timestamp', 'Name', 'Role', 'Company',
        'Your Pick (Round 1)', 'Matched Agent', 'Match Count',
        'Total Rounds', 'Surprise', 'Feedback', 'Round Data JSON'
      ]);
    }

    const data = JSON.parse(e.postData.contents);

    sheet.appendRow([
      new Date().toISOString(),
      data.name || '',
      data.role || '',
      data.company || '',
      data.userPick || '',
      data.matchedAgent ? 'Yes' : 'No',
      data.matchCount || 0,
      data.totalRounds || 0,
      data.surprise || '',
      data.feedback || '',
      JSON.stringify(data.rounds || [])
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sheet || sheet.getLastRow() <= 1) {
    return ContentService
      .createTextOutput(JSON.stringify({ responses: [] }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  const rows = sheet.getDataRange().getValues();
  const headers = rows[0];
  const responses = rows.slice(1).map(row => {
    const obj = {};
    headers.forEach((h, i) => obj[h] = row[i]);
    return obj;
  });

  return ContentService
    .createTextOutput(JSON.stringify({ responses }))
    .setMimeType(ContentService.MimeType.JSON);
}
