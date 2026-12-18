// BOGS 2027 Subscription - Google Apps Script
// Paste into Extensions > Apps Script of your Google Sheet, then Deploy > Manage deployments > edit > New version.
const SHEET_NAME = 'Subscriptions';
const SUMMARY_NAME = 'Summary';
const STATUSES = ['Pending verification', 'Verified', 'Rejected', 'Check: possible duplicate'];
const CATEGORIES = ['Old Life Member', 'New Life Member', 'Old Annual Member', 'New Annual Member', 'Associate Member'];
// [field in form, column heading, plain-text column?]
const COLUMNS = [
  ['submittedAt', 'Submitted At (IST)', true], ['refId', 'Reference ID', true], ['status', 'Status', false],
  ['name', 'Member Name', false], ['age', 'Age', false], ['dob', 'DOB', true], ['address', 'Address', false],
  ['mobile', 'Mob No', true], ['email', 'Email Id', false], ['degree', 'Degree', false],
  ['regno', 'MCI/MP Reg No', true], ['joinyear', 'Year of Joining BOGS', false],
  ['categoryLabel', 'Member Category', false], ['amount', 'Amount Paid', false],
  ['mode', 'Mode of Payment', false], ['paydate', 'Date of Online Payment', true],
  ['ref', 'UPI Ref / Bank Ref No', true], ['remarks', 'Remarks', false]
];
const colIdx = f => COLUMNS.findIndex(c => c[0] === f) + 1;
const colLetter = n => String.fromCharCode(64 + n);

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.website) return out('ignored');                       // spam trap
    if (!d.name || !/^[6-9]\d{9}$/.test(String(d.mobile || '')) || !(Number(d.amount) > 0)) return out('invalid');

    const sh = getSheet();
    const last = sh.getLastRow();
    const data = last > 1 ? sh.getRange(2, 1, last - 1, COLUMNS.length).getValues() : [];
    const iRef = colIdx('refId') - 1, iMob = colIdx('mobile') - 1, iCat = colIdx('categoryLabel') - 1,
          iAmt = colIdx('amount') - 1, iPr = colIdx('ref') - 1;

    if (data.some(r => String(r[iRef]) === String(d.refId))) return out('duplicate');   // double-tap / retry

    let status = STATUSES[0];
    const sameRef = d.ref && data.some(r => String(r[iPr]).toUpperCase() === String(d.ref).toUpperCase());
    const sameMember = data.some(r => String(r[iMob]) === String(d.mobile) && r[iCat] === d.categoryLabel);
    if (sameRef || sameMember) status = STATUSES[3];

    d.status = status;
    d.submittedAt = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    d.amount = Number(d.amount);
    d.age = Number(d.age) || '';
    d.joinyear = Number(d.joinyear) || '';
    const row = COLUMNS.map(c => clean(d[c[0]]));
    const r = last + 1;
    COLUMNS.forEach((c, i) => { if (c[2]) sh.getRange(r, i + 1).setNumberFormat('@'); });
    sh.getRange(r, 1, 1, COLUMNS.length).setValues([row]);
    return out('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() { return out('BOGS form endpoint is live.'); }
function out(t) { return ContentService.createTextOutput(t); }
function clean(v) {                         // block spreadsheet formula injection
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return v;
  v = String(v);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(COLUMNS.map(c => c[1]));
    sh.getRange(1, 1, 1, COLUMNS.length).setFontWeight('bold').setBackground('#7a2f6b').setFontColor('#ffffff').setWrap(true);
    sh.setFrozenRows(1);
    sh.setFrozenColumns(4);
    // Status dropdown + colours
    const sc = colIdx('status');
    const rng = sh.getRange(2, sc, 1000, 1);
    rng.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(STATUSES, true).build());
    sh.setConditionalFormatRules([
      rule(rng, 'Verified', '#d9f2e3'), rule(rng, 'Rejected', '#fbd9d6'),
      rule(rng, 'Check: possible duplicate', '#fff0c2'), rule(rng, 'Pending verification', '#eeeeee')
    ]);
    sh.getRange(1, 1, 1000, COLUMNS.length).createFilter();
    sh.setColumnWidth(colIdx('address'), 260);
    sh.setColumnWidth(colIdx('name'), 180);
    sh.setColumnWidth(colIdx('remarks'), 220);
    ensureSummary(ss);
  }
  return sh;
}
function rule(range, text, color) {
  return SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo(text).setBackground(color).setRanges([range]).build();
}

function ensureSummary(ss) {
  let s = ss.getSheetByName(SUMMARY_NAME);
  if (s) return;
  s = ss.insertSheet(SUMMARY_NAME);
  const T = "'" + SHEET_NAME + "'!";
  const cat = T + colLetter(colIdx('categoryLabel')) + ':' + colLetter(colIdx('categoryLabel'));
  const amt = T + colLetter(colIdx('amount')) + ':' + colLetter(colIdx('amount'));
  const st = T + colLetter(colIdx('status')) + ':' + colLetter(colIdx('status'));
  s.getRange(1, 1, 1, 5).setValues([['Category', 'Members (not rejected)', 'Amount (not rejected)', 'Members (verified)', 'Amount (verified)']])
    .setFontWeight('bold').setBackground('#7a2f6b').setFontColor('#ffffff').setWrap(true);
  CATEGORIES.forEach((c, i) => {
    const r = i + 2;
    s.getRange(r, 1, 1, 5).setFormulas([[c,
      `=COUNTIFS(${cat},A${r},${st},"<>Rejected")`, `=SUMIFS(${amt},${cat},A${r},${st},"<>Rejected")`,
      `=COUNTIFS(${cat},A${r},${st},"Verified")`, `=SUMIFS(${amt},${cat},A${r},${st},"Verified")`]]);
  });
  const t = CATEGORIES.length + 2;
  s.getRange(t, 1, 1, 5).setFormulas([['Total', `=SUM(B2:B${t - 1})`, `=SUM(C2:C${t - 1})`, `=SUM(D2:D${t - 1})`, `=SUM(E2:E${t - 1})`]]).setFontWeight('bold');
  s.getRange(2, 3, t - 1, 1).setNumberFormat('"₹"#,##,##0');
  s.getRange(2, 5, t - 1, 1).setNumberFormat('"₹"#,##,##0');
  s.autoResizeColumns(1, 5);
  ss.setActiveSheet(ss.getSheetByName(SHEET_NAME));
}
