// BOGS 2027 Subscription - Google Apps Script (paste into Extensions > Apps Script of your Google Sheet)
const SHEET_NAME = 'Subscriptions';
const COLUMNS = [
  ['submittedAt', 'Submitted At'], ['name', 'Member Name'], ['age', 'Age'], ['dob', 'DOB'],
  ['address', 'Address'], ['mobile', 'Mob No'], ['email', 'Email Id'], ['degree', 'Degree'],
  ['regno', 'MCI/MP Reg No'], ['joinyear', 'Year of Joining BOGS'], ['categoryLabel', 'Member Category'],
  ['amount', 'Amount Paid'], ['mode', 'Mode of Payment'], ['paydate', 'Date of Online Payment'],
  ['ref', 'UPI Ref / Bank Ref No']
];

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
    if (sh.getLastRow() === 0) {
      sh.appendRow(COLUMNS.map(c => c[1]));
      sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold').setBackground('#7a2f6b').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    const row = COLUMNS.map(c => {
      const v = data[c[0]] == null ? '' : String(data[c[0]]);
      return /^[=+\-@]/.test(v) ? "'" + v : v;   // block formula injection
    });
    sh.appendRow(row);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return ContentService.createTextOutput('BOGS form endpoint is live.'); }
