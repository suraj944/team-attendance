/**
 * TEAM ATTENDANCE – Google Sheet backend
 * --------------------------------------
 * 1. Create a NEW blank Google Sheet > Extensions > Apps Script
 * 2. Paste this file into Code.gs, add an HTML file named "Index" and paste Index.html
 * 3. Choose the function "setup" at the top and press Run (only once – builds all sheets)
 * 4. Deploy > New deployment > Web app > Execute as: Me, Who has access: Anyone
 *
 * First admin login:  Login ID "admin"  password "admin123"  (reset it in the admin panel!)
 *
 * SHEETS CREATED
 *  Employees         – one row per employee (master list)
 *  Attendance        – one row per employee per day (login + logout side by side)
 *  Employee Summary  – auto-calculated monthly report per employee (pick the month in B1)
 *  Branch Summary    – auto-calculated monthly report per branch (pick the month in B1)
 *  Branch Transfers  – history of every branch change
 *  Logout Requests   – callers' requests to add a missed logout (admin approves or rejects)
 *  Branches / SMs / Locations – dropdown lists used by the website
 *  Settings          – reminder time, late time, weekly off
 */

const TZ = 'Asia/Kolkata';

// ID of the Google Sheet that stores all data (from its link: /spreadsheets/d/<ID>/edit)
const SHEET_ID = '13NcJsjTp8ECfZ9iocGIQaAXtrkzfF5Ai_STyYir4ADU';
function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(SHEET_ID); }

const COLS = {
  'Employees': ['Employee ID', 'First Name', 'Last Name', 'Full Name', 'Phone', 'Branch', 'Joining Date',
                'Role', 'Status', 'Created On', 'PAN', 'Aadhaar', 'SM', 'CP Firm', 'Location', 'Password'],
  'Attendance': ['Date', 'Day', 'Employee ID', 'Employee Name', 'Branch', 'SM', 'CP Firm', 'Location',
                 'Login Time', 'Late', 'Logout Time', 'Hours Worked', 'Total Calls', 'Connect Calls', 'Connect %',
                 'Lead of the Day', 'Site Visit Done', 'Tomorrow Site Visit', 'Booking', 'Site Visit Confirmed WTD', 'Status',
                 'Login Posted At', 'Logout Posted At', 'Admin Note', 'Login Message', 'Logout Message',
                 'Login GPS', 'GPS Accuracy (m)', 'Login Map'],
  'Branch Transfers': ['Changed On', 'Employee ID', 'Employee Name', 'From Branch', 'To Branch', 'Effective Date', 'Changed By'],
  'Logout Requests': ['Request ID', 'Requested On', 'Employee ID', 'Employee Name', 'Branch', 'Date', 'Login Time', 'Logout Time',
                      'Total Calls', 'Connect Calls', 'Lead of the Day', 'Site Visit Done', 'Tomorrow Site Visit', 'Booking',
                      'Site Visit Confirmed WTD', 'Reason', 'Status', 'Decided On', 'Decided By', 'Admin Note'],
  'Branches': ['Branch'],
  'SMs': ['SM Name'],
  'Locations': ['Location'],
  'CP Firms': ['CP Firm'],
  'Settings': ['Setting', 'Value', 'Description'],
};
const DATE_COLS = ['Date', 'Joining Date', 'Effective Date'];
const NUM_COLS = ['Total Calls', 'Connect Calls', 'Connect %', 'Lead of the Day', 'Site Visit Done', 'Tomorrow Site Visit', 'Site Visit Confirmed WTD', 'Booking'];
const SUMMARY_ROWS = 300;     // employee rows prepared in "Employee Summary"

/* ================= Web page ================= */
function upiConfirm_(utr) {
  const s = upiSheet_(), v = s.getDataRange().getValues();
  for (let i = 1; i < v.length; i++) {
    if (String(v[i][6]).replace(/^'/, '') !== String(utr)) continue;
    const already = v[i][8] === true;
    if (!already) { s.getRange(i + 1, 9).setValue(true); try { CacheService.getScriptCache().remove('pause_v1'); } catch (e) {} }
    const month = v[i][1] instanceof Date ? Utilities.formatDate(v[i][1], TZ, 'yyyy-MM') : String(v[i][1]).replace(/^'/, '');
    const d = new Date(month + '-01T00:00:00');
    let no = String(v[i][10] || '');
    if (!no && !already) { no = nextInvoiceNo_(); s.getRange(i + 1, 11).setValue(no); }
    const x = { no: no || invoiceNo_(month, utr), to: String(v[i][7]), plan: String(v[i][2]), cycle: String(v[i][3]), amount: v[i][5],
      period: String(v[i][3]) === 'Yearly' ? '12 months from ' + Utilities.formatDate(d, TZ, 'MMM yyyy') : Utilities.formatDate(d, TZ, 'MMMM yyyy'),
      method: 'UPI', ref: 'UTR ' + utr, paidOn: Utilities.formatDate(new Date(), TZ, 'dd MMM yyyy') };
    if (!already) {
      const html = invoiceHtml_(x);
      mailSafe_(String(v[i][9] || ''), 'Payment confirmed — invoice ' + x.no, html);
      mailSafe_(PAY_NOTIFY, 'Confirmed: ' + inr_(x.amount) + ' from ' + x.to + ' (' + x.no + ')', html);
    }
    return { ok: true, already: already, inv: x };
  }
  return { ok: false };
}
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (q.confirm) {
    const utr = String(q.confirm).replace(/\D/g, '');
    let msg;
    if (!utr || q.k !== paySign_(utr)) msg = 'This confirm link is not valid.';
    else { const r = upiConfirm_(utr); msg = !r.ok ? 'No payment with UTR ' + utr + ' was found.' : r.already ? 'Payment ' + utr + ' was already confirmed.' : 'Payment confirmed (UTR ' + utr + '). The invoice has been emailed.'; }
    return HtmlService.createHtmlOutput('<div style="font-family:Arial,sans-serif;max-width:420px;margin:60px auto;text-align:center"><h2>Team Attendance</h2><p style="font-size:16px">' + msg + '</p></div>').setTitle('Payment');
  }
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Team Attendance')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* The same backend, reached over plain HTTP, so the page can also be hosted on GitHub Pages.
   The browser posts { action, params } as text/plain (a simple request, so no preflight) and
   gets back the same { ok, data } or { ok:false, error } that google.script.run returns. */
function doPost(e) {
  let out;
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    out = api(body.action, body.params || {});
  } catch (err) {
    out = { ok: false, error: (err && err.message) || 'Something went wrong. Please try again.' };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function appUrl_() {
  try { return String(ScriptApp.getService().getUrl() || ''); } catch (e) { return ''; }
}

/* ================= One-time setup ================= */
function setup() {
  const ss = ss_();
  Object.keys(COLS).forEach(function (name) {
    let s = ss.getSheetByName(name);
    if (!s) s = ss.insertSheet(name);
    s.getRange(1, 1, 1, COLS[name].length).setValues([COLS[name]]);
    s.setFrozenRows(1);
  });
  if (users_().length === 0)
    appendObj_('Employees', { 'Employee ID': 'admin', 'First Name': 'Admin', 'Last Name': '', 'Full Name': 'Admin',
      'Role': 'Admin', 'Status': 'Active', 'Created On': now_('yyyy-MM-dd HH:mm'), 'Password': 'admin123' });
  seed_('Branches', ['Elements Callers', 'Airoli Commercial Calling', 'Eden Garden Airoli Caller',
                     'Upvan Callers', 'Nerul Commercial Callers', 'Juinagar Commercial Calling']);
  seed_('SMs', ['sohail sir', 'Aman sir', 'anand sir', 'Saurabh Khandagale']);
  seed_('Locations', ['on site', 'office', 'field visit']);
  seed_('CP Firms', ['DT', 'H square']);
  [['Logout reminder time', '19:00', 'After this time (24-hour), callers who have not posted the logout see "Kindly post the logout"'],
   ['Late after', '10:00', 'Login after this time (24-hour) is marked Late'],
   ['Weekly off', 'Monday', 'This day is not counted as absent (write None for no weekly off)'],
   ['Tracking start date', todayKey_(), 'Absent days are counted only from this date (yyyy-mm-dd), so days before the website was used are not absent']].forEach(function (r) {
    if (!setting_(r[0], '')) append_('Settings', r);
  });
  buildSummaries_(ss);
  try { format_(ss); } catch (e) { Logger.log('Formatting skipped: ' + e); }
  try { installNightly_(); } catch (e) { Logger.log('Trigger skipped: ' + e); }
  try {
    const s1 = ss.getSheetByName('Sheet1');
    if (s1 && s1.getLastRow() === 0) ss.deleteSheet(s1);
  } catch (e) {}
  return 'Setup done';
}

/* ================= Summary sheets (formulas – update automatically) ================= */
function buildSummaries_(ss) {
  const A = function (c) { return "Attendance!$" + colLetter_('Attendance', c) + ":$" + colLetter_('Attendance', c); };
  const E = function (c) { return "Employees!" + colLetter_('Employees', c) + "2:" + colLetter_('Employees', c); };
  const S = 'DATE(YEAR($B$1),MONTH($B$1),1)', END = 'EOMONTH($B$1,0)', PAST = 'MIN(EOMONTH($B$1,0),TODAY()-1)';
  const first = new Date(); first.setDate(1);

  /* ---- Employee Summary ---- */
  let s = ss.getSheetByName('Employee Summary') || ss.insertSheet('Employee Summary');
  s.clear();
  s.getRange(1, 1, 4, 2).setValues([['Month', first], ['Weekly off', ''], ['Weekend code', ''], ['Tracking start', '']]);
  s.getRange(4, 2).setFormula('=IFERROR(DATEVALUE(VLOOKUP("Tracking start date",Settings!A:B,2,FALSE)),0)');
  s.getRange(2, 2).setFormula('=IFERROR(VLOOKUP("Weekly off",Settings!A:B,2,FALSE),"Monday")');
  // 7-character weekend code for NETWORKDAYS.INTL (Mon..Sun, 1 = off day)
  s.getRange(3, 2).setFormula('=IFERROR(REPT("0",MATCH(B2,{"Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"},0)-1)&"1"&REPT("0",7-MATCH(B2,{"Monday","Tuesday","Wednesday","Thursday","Friday","Saturday","Sunday"},0)),"0000000")');
  s.getRange(1, 4).setValue('Change the month in B1 (any date in that month). Everything below updates automatically.');
  s.getRange(3, 4).setValue('(used by the formulas, do not edit)');
  const eh = ['Employee ID', 'Employee Name', 'Branch', 'Joining Date', 'Working Days', 'Present', 'Absent', 'Attendance %',
              'Late Logins', 'Logout Missed', 'Total Calls', 'Connect Calls', 'Connect %', 'Leads', 'Site Visits', 'Bookings'];
  s.getRange(5, 1, 1, eh.length).setValues([eh]);
  s.getRange(6, 1).setFormula('=IFERROR(SORT(FILTER({' + E('Employee ID') + ',' + E('Full Name') + ',' + E('Branch') + ',' + E('Joining Date') +
    '},' + E('Role') + '="Caller",' + E('Status') + '="Active"),3,TRUE,2,TRUE),"")');
  const id = A('Employee ID'), dt = A('Date');
  const f = [];
  for (let r = 6; r < 6 + SUMMARY_ROWS; r++) {
    const ID = '$A' + r, JOIN = 'IF($D' + r + '="",0,$D' + r + ')', J = 'MAX($B$4,' + JOIN + ')';
    const inMonth = id + ',' + ID + ',' + dt + ',">="&' + S + ',' + dt + ',"<="&' + END;
    // Today is only counted once it is over, EXCEPT for a caller who has already posted today,
    // so that "Present" and "Working Days" always cover the same days.
    const hasToday = 'COUNTIFS(' + id + ',' + ID + ',' + dt + ',">="&TODAY(),' + dt + ',"<="&TODAY())>0';
    const ENDR = 'IF(AND(TODAY()>=' + S + ',TODAY()<=' + END + ',' + hasToday + '),TODAY(),' + PAST + ')';
    const gone = id + ',' + ID + ',' + dt + ',">="&MAX(' + S + ',' + J + '),' + dt + ',"<="&' + ENDR;
    const goneJ = id + ',' + ID + ',' + dt + ',">="&MAX(' + S + ',' + JOIN + '),' + dt + ',"<="&' + PAST;
    const allJ = id + ',' + ID + ',' + dt + ',">="&MAX(' + S + ',' + JOIN + '),' + dt + ',"<="&' + END;
    const W = (x) => '=IF(' + ID + '="","",' + x + ')';
    f.push([
      // working days + any day actually worked on the weekly off, so Present + Absent = Working Days
      W('MAX(0,NETWORKDAYS.INTL(MAX(' + S + ',' + J + '),' + ENDR + ',$B$3))+COUNTIFS(' + gone + ',' + A('Day') + ',LEFT($B$2,3))'),
      W('COUNTIFS(' + inMonth + ')'),
      W('MAX(0,$E' + r + '-COUNTIFS(' + gone + '))'),
      '=IF(OR(' + ID + '="",$F' + r + '+$G' + r + '=0),"",$F' + r + '/($F' + r + '+$G' + r + '))',
      W('COUNTIFS(' + inMonth + ',' + A('Late') + ',"Yes")'),
      W('COUNTIFS(' + goneJ + ',' + A('Status') + ',"Logout pending")+COUNTIFS(' + allJ + ',' + A('Status') + ',"Logout missed")'),
      W('SUMIFS(' + A('Total Calls') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Connect Calls') + ',' + inMonth + ')'),
      '=IF(OR(' + ID + '="",N($K' + r + ')=0),"",$L' + r + '/$K' + r + ')',
      W('SUMIFS(' + A('Lead of the Day') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Site Visit Done') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Booking') + ',' + inMonth + ')'),
    ]);
  }
  s.getRange(6, 5, SUMMARY_ROWS, 12).setFormulas(f);
  s.setFrozenRows(5);

  /* ---- Branch Summary ---- */
  s = ss.getSheetByName('Branch Summary') || ss.insertSheet('Branch Summary');
  s.clear();
  s.getRange(1, 1, 1, 2).setValues([['Month', first]]);
  s.getRange(1, 4).setValue('Change the month in B1. Present days and calls are counted under the branch the caller was in on that day.');
  const bh = ['Branch', 'Active Callers', 'Present Days', 'Late Logins', 'Logout Missed', 'Total Calls', 'Connect Calls',
              'Connect %', 'Leads', 'Site Visits', 'Bookings'];
  s.getRange(3, 1, 1, bh.length).setValues([bh]);
  s.getRange(4, 1).setFormula('=IFERROR(FILTER(Branches!A2:A,Branches!A2:A<>""),"")');
  const br = A('Branch'), g = [];
  for (let r = 4; r < 64; r++) {
    const B = '$A' + r;
    const inMonth = br + ',' + B + ',' + dt + ',">="&' + S + ',' + dt + ',"<="&' + END;
    const past = br + ',' + B + ',' + dt + ',">="&' + S + ',' + dt + ',"<="&' + PAST;
    const W = (x) => '=IF(' + B + '="","",' + x + ')';
    g.push([
      W('COUNTIFS(Employees!$' + colLetter_('Employees', 'Branch') + ':$' + colLetter_('Employees', 'Branch') + ',' + B +
        ',Employees!$' + colLetter_('Employees', 'Role') + ':$' + colLetter_('Employees', 'Role') + ',"Caller",Employees!$' +
        colLetter_('Employees', 'Status') + ':$' + colLetter_('Employees', 'Status') + ',"Active")'),
      W('COUNTIFS(' + inMonth + ')'),
      W('COUNTIFS(' + inMonth + ',' + A('Late') + ',"Yes")'),
      W('COUNTIFS(' + past + ',' + A('Status') + ',"Logout pending")+COUNTIFS(' + inMonth + ',' + A('Status') + ',"Logout missed")'),
      W('SUMIFS(' + A('Total Calls') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Connect Calls') + ',' + inMonth + ')'),
      '=IF(OR(' + B + '="",N($F' + r + ')=0),"",$G' + r + '/$F' + r + ')',
      W('SUMIFS(' + A('Lead of the Day') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Site Visit Done') + ',' + inMonth + ')'),
      W('SUMIFS(' + A('Booking') + ',' + inMonth + ')'),
    ]);
  }
  s.getRange(4, 2, 60, 10).setFormulas(g);
  s.setFrozenRows(3);
}

/* ================= Look & feel of the sheets ================= */
function format_(ss) {
  const GREEN = '#128c7e';
  const order = ['Employees', 'Attendance', 'Logout Requests', 'Employee Summary', 'Branch Summary', 'Branch Transfers', 'Branches', 'SMs', 'Locations', 'CP Firms', 'Settings'];
  order.forEach(function (n, i) {
    const s = ss.getSheetByName(n); if (!s) return;
    ss.setActiveSheet(s); ss.moveActiveSheet(i + 1);
    const lastCol = Math.max(s.getLastColumn(), 1);
    const hr = n === 'Employee Summary' ? 5 : n === 'Branch Summary' ? 3 : 1;
    s.getRange(hr, 1, 1, lastCol).setBackground(GREEN).setFontColor('#ffffff').setFontWeight('bold').setWrap(true).setVerticalAlignment('middle');
    s.setRowHeight(hr, 34);
    s.setTabColor(i < 3 ? GREEN : i < 5 ? '#f0b45a' : '#9aa5a0');
  });
  // Employees
  let s = ss.getSheetByName('Employees');
  s.getRange('G2:G').setNumberFormat('dd-mmm-yyyy');
  s.getRange('F2:F').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName('Branches').getRange('A2:A'), true).setAllowInvalid(true).build());
  s.getRange('H2:H').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Caller', 'Branch Manager', 'Admin'], true).build());
  s.getRange('I2:I').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Active', 'Inactive'], true).build());
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Inactive').setBackground('#fdecea').setFontColor('#8a1f14').setRanges([s.getRange('I2:I')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Active').setBackground('#e7f6ef').setFontColor('#0b6b45').setRanges([s.getRange('I2:I')]).build(),
  ]);
  [130, 110, 110, 160, 130, 190, 110, 80, 80, 130, 120].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  s.getRange('P1').setNote('The password the person signs in with. Change it from the admin panel (Password or Reset password).');
  // Attendance
  s = ss.getSheetByName('Attendance');
  s.getRange('A2:A').setNumberFormat('dd-mmm-yyyy');
  s.getRange('O2:O').setNumberFormat('0%');
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Complete').setBackground('#e7f6ef').setFontColor('#0b6b45').setRanges([s.getRange('U2:U')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Logout pending').setBackground('#fff4e0').setFontColor('#7a4a00').setRanges([s.getRange('U2:U')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Logout missed').setBackground('#fdecea').setFontColor('#8a1f14').setRanges([s.getRange('U2:U')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Yes').setBackground('#fff4e0').setFontColor('#7a4a00').setRanges([s.getRange('J2:J')]).build(),
  ]);
  [100, 50, 130, 160, 190, 140, 90, 100, 85, 50, 85, 80, 70, 75, 70, 75, 75, 85, 90, 75, 120, 160, 160, 200, 60, 60]
    .forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  s.hideColumns(25, 2);                                       // full WhatsApp messages – kept for records
  s.getRange('X1').setNote('Admin can write a note here, e.g. "Logout missed – phone battery dead".');
  // Logout requests
  s = ss.getSheetByName('Logout Requests');
  s.getRange('F2:F').setNumberFormat('dd-mmm-yyyy');
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Pending').setBackground('#fff4e0').setFontColor('#7a4a00').setRanges([s.getRange('Q2:Q')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Approved').setBackground('#e7f6ef').setFontColor('#0b6b45').setRanges([s.getRange('Q2:Q')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextEqualTo('Rejected').setBackground('#fdecea').setFontColor('#8a1f14').setRanges([s.getRange('Q2:Q')]).build(),
  ]);
  [150, 120, 150, 150, 180, 100, 80, 85, 70, 75, 70, 75, 75, 65, 85, 220, 85, 120, 100, 200].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  // Transfers
  s = ss.getSheetByName('Branch Transfers');
  s.getRange('F2:F').setNumberFormat('dd-mmm-yyyy');
  [140, 150, 170, 190, 190, 110, 110].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  // Lists & settings
  ['Branches', 'SMs', 'Locations', 'CP Firms'].forEach(function (n) { const sh = ss.getSheetByName(n); if (sh) sh.setColumnWidth(1, 240); });
  s = ss.getSheetByName('Settings'); s.setColumnWidth(1, 170); s.setColumnWidth(2, 90); s.setColumnWidth(3, 520);
  // Summaries
  s = ss.getSheetByName('Employee Summary');
  s.getRange('B1').setNumberFormat('mmmm yyyy').setBackground('#fff4e0').setFontWeight('bold')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build());
  s.getRange('A1:A4').setFontWeight('bold'); s.getRange('A3:B3').setFontColor('#9aa5a0');
  s.getRange('B4').setNumberFormat('dd-mmm-yyyy');
  s.getRange(4, 4).setValue('(from Settings: absences are counted from this date)');
  s.getRange('D6:D').setNumberFormat('dd-mmm-yyyy');
  s.getRange('H6:H').setNumberFormat('0%'); s.getRange('M6:M').setNumberFormat('0%');
  s.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0.75).setBackground('#fdecea').setFontColor('#8a1f14').setRanges([s.getRange('H6:H')]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#c0392b').setRanges([s.getRange('J6:J')]).build(),
  ]);
  [130, 170, 190, 100, 75, 70, 70, 85, 65, 70, 75, 75, 75, 60, 65, 75].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  s = ss.getSheetByName('Branch Summary');
  s.getRange('B1:C1').merge();                       // room for the full month name
  s.getRange('B1').setNumberFormat('mmmm yyyy').setBackground('#fff4e0').setFontWeight('bold')
    .setDataValidation(SpreadsheetApp.newDataValidation().requireDate().build());
  s.getRange('A1').setFontWeight('bold');
  s.getRange('H4:H').setNumberFormat('0%');
  [220, 80, 80, 75, 75, 80, 80, 75, 60, 70, 75].forEach(function (w, i) { s.setColumnWidth(i + 1, w); });
  ss.setActiveSheet(ss.getSheetByName('Employees'));
}

/* ================= Nightly check (runs every night at 11 PM) ================= */
function installNightly_() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'nightlyCheck') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('nightlyCheck').timeBased().atHour(23).everyDays(1).inTimezone(TZ).create();
}
// Marks every past day that still says "Logout pending" as "Logout missed"
function nightlyCheck() {
  const today = todayKey_(), t = table_('Attendance'), col = t.head.indexOf('Status') + 1;
  if (!col) return;
  t.rows.forEach(function (o) {
    if (o['Status'] === 'Logout pending' && (o['Date'] < today || nowMinutes_() >= 23 * 60))
      t.sheet.getRange(o._row, col, 1, 1).setValues([["'Logout missed"]]);
  });
}

/* ================= Sheet helpers ================= */
// Read a sheet as objects keyed by the header row (columns can be moved or added safely)
function table_(name) {
  const s = sheet_(name), range = s.getDataRange();
  const disp = range.getDisplayValues(), raw = range.getValues();
  const head = (disp[0] || []).map(function (h) { return String(h).trim(); });
  const rows = [];
  for (let i = 1; i < disp.length; i++) {
    const o = { _row: i + 1 }; let any = false;
    head.forEach(function (h, j) {
      if (!h) return;
      let v = disp[i][j];
      const r = raw[i][j];
      if (r instanceof Date) v = Utilities.formatDate(r, ssTz_(), 'yyyy-MM-dd');
      else if (DATE_COLS.indexOf(h) >= 0) v = normDate_(v);
      else if (typeof r === 'number' && NUM_COLS.indexOf(h) >= 0) v = String(r);
      o[h] = String(v == null ? '' : v).trim();
      if (o[h]) any = true;
    });
    if (any) rows.push(o);
  }
  return { sheet: s, head: head, rows: rows };
}
function ssTz_() { try { return ss_().getSpreadsheetTimeZone() || TZ; } catch (e) { return TZ; } }
function normDate_(v) {            // accepts 2026-11-09, 09-11-2026, 09/11/2026
  v = String(v || '').trim();
  let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(v);
  if (m) return m[1] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[3]).slice(-2);
  m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{4})$/.exec(v);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return v;
}
// value for a cell: dates as real dates, numbers as numbers, everything else as plain text
function cell_(col, v) {
  if (v === null || v === undefined || v === '') return '';
  if (DATE_COLS.indexOf(col) >= 0) return normDate_(v);
  if ((NUM_COLS.indexOf(col) >= 0 || col === 'Lead of the Day') && /^\d+(\.\d+)?$/.test(String(v))) return Number(v);
  if (col === 'Connect %' && typeof v === 'number') return v;
  return "'" + String(v);
}
function headOf_(name) { return sheet_(name).getDataRange().getDisplayValues()[0].map(function (h) { return String(h).trim(); }); }
function rowArr_(head, obj) { return head.map(function (h) { return h ? cell_(h, obj[h]) : ''; }); }
function appendObj_(name, obj) {
  const s = sheet_(name), head = headOf_(name);
  s.appendRow(rowArr_(head, obj));
  fixDateFormat_(s, s.getLastRow(), head);
}
function updateObj_(name, rowNum, obj) {
  const s = sheet_(name), head = headOf_(name);
  s.getRange(rowNum, 1, 1, head.length).setValues([rowArr_(head, obj)]);
  fixDateFormat_(s, rowNum, head);
}
// Google Sheets gives a typed date its own style (2026-11-09); keep every date as 09-Nov-2026
function fixDateFormat_(s, rowNum, head) {
  head.forEach(function (h, i) {
    if (DATE_COLS.indexOf(h) >= 0) s.getRange(rowNum, i + 1).setNumberFormat('dd-mmm-yyyy');
  });
}
function colLetter_(name, col) {   // column letter of a header, e.g. ('Attendance','Status') -> 'T'
  let n = COLS[name].indexOf(col) + 1, out = '';
  while (n > 0) { const r = (n - 1) % 26; out = String.fromCharCode(65 + r) + out; n = Math.floor((n - 1) / 26); }
  return out;
}

function sheet_(name) {
  const s = ss_().getSheetByName(name);
  if (!s) throw new Error('Sheet "' + name + '" missing – please run setup once.');
  return s;
}
function rows_(name) { return sheet_(name).getDataRange().getDisplayValues().slice(1); }
// leading ' keeps dates/times as plain text in the sheet
function txt_(v) { return "'" + (v === null || v === undefined ? '' : String(v)); }
function append_(name, arr) { sheet_(name).appendRow(arr.map(txt_)); }
function seed_(name, list) { if (rows_(name).length === 0) list.forEach(function (x) { append_(name, [x]); }); }
function list_(name) { return rows_(name).map(function (r) { return r[0].trim(); }).filter(String); }
function replaceList_(name, values) {
  // clear old values (never delete rows: Sheets refuses to delete every non-frozen row)
  const s = sheet_(name), last = s.getLastRow();
  if (last > 1) s.getRange(2, 1, last - 1, s.getMaxColumns()).clearContent();
  if (!values.length) return;
  if (s.getMaxRows() < values.length + 1) s.insertRowsAfter(s.getMaxRows(), values.length + 1 - s.getMaxRows());
  s.getRange(2, 1, values.length, 1).setValues(values.map(function (v) { return [txt_(v)]; }));
}
function setting_(key, def) {
  const r = rows_('Settings').filter(function (r) { return r[0] === key; })[0];
  return r && r[1] ? r[1] : def;
}
function setSetting_(key, value) {
  const s = sheet_('Settings'), all = rows_('Settings');
  for (let i = 0; i < all.length; i++)
    if (all[i][0] === key) { s.getRange(i + 2, 2, 1, 1).setValues([[txt_(value)]]); return; }
  append_('Settings', [key, value]);
}

/* ================= Time helpers (server time, India) ================= */
function now_(fmt) { return Utilities.formatDate(new Date(), TZ, fmt); }
function todayKey_() { return now_('yyyy-MM-dd'); }
function nowMinutes_() { const p = now_('HH:mm').split(':'); return Number(p[0]) * 60 + Number(p[1]); }
function fmt12_(mins) { let h = Math.floor(mins / 60), m = mins % 60; const ap = h >= 12 ? 'PM' : 'AM'; h = h % 12 || 12; return h + ':' + (m < 10 ? '0' : '') + m + ' ' + ap; }
function msgDate_(key) { const p = key.split('-'); return Number(p[2]) + '-' + Number(p[1]) + '-' + p[0].slice(2); }

function addDays_(key, n) { const d = new Date(key + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
const DAYS_ = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
function dow_(key) { return new Date(key + 'T00:00:00Z').getUTCDay(); }
function parse12_(t) {            // "9:40 AM" -> minutes after midnight
  const m = /^(\d{1,2}):(\d{2})\s*(AM|PM)$/i.exec(String(t || '').trim());
  if (!m) return null;
  return (Number(m[1]) % 12 + (m[3].toUpperCase() === 'PM' ? 12 : 0)) * 60 + Number(m[2]);
}
function num_(v) { const n = parseFloat(String(v || '').replace(/[^\d.]/g, '')); return isNaN(n) ? 0 : n; }

/* ================= Users & sessions ================= */
/* Three roles. A branch manager runs one or more branches: they see, add and edit only the
   people in those branches, and nothing from any other branch. */
function role_(v) {
  const r = String(v || 'Caller').toLowerCase().trim();
  if (r === 'admin') return 'admin';
  if (r === 'branch' || r === 'branch manager' || r === 'manager') return 'branch';
  return 'caller';
}
function roleLabel_(role) { return role === 'admin' ? 'Admin' : role === 'branch' ? 'Branch Manager' : 'Caller'; }

/* What this signed-in person is allowed to see. Admin sees everything. */
function scopeOf_(u) {
  if (u.role === 'admin') return { all: true, branches: [] };
  const set = {};
  (u.branches && u.branches.length ? u.branches : [u.branch]).forEach(function (b) {
    if (String(b || '').trim()) set[String(b).trim().toLowerCase()] = true;
  });
  return { all: false, branches: Object.keys(set), set: set };
}
function inScope_(sc, branch) {
  if (sc.all) return true;
  return !!sc.set[String(branch || '').trim().toLowerCase()];
}
/* A branch manager may touch this person only if they sit in one of their branches,
   and may never touch an admin or another manager. */
function canManage_(me, sc, target) {
  if (sc.all) return true;
  if (target.role !== 'caller') return false;
  return inScope_(sc, target.branch);
}
function branchOf_(username) { const u = findUser_(username); return u ? u.branch : ''; }
function guardScope_(me, sc, target) {
  if (!canManage_(me, sc, target)) throw new Error(target.name + ' is not in your branch, so you cannot change them.');
}

function users_() {
  return table_('Employees').rows.map(function (o) {
    const name = o['Full Name'] || [o['First Name'], o['Last Name']].filter(String).join(' ');
    const role = role_(o['Role']);
    // A branch manager's branches sit in the Branch column, comma separated ("Elements, Upvan").
    // The old separate Branches column is still read if it is there.
    const blist = String((role === 'branch' && o['Branches']) ? o['Branches'] : (o['Branch'] || ''))
      .split(',').map(function (s) { return s.trim(); }).filter(String);
    return { username: String(o['Employee ID'] || '').trim().toLowerCase(), name: name,
             first: o['First Name'], last: o['Last Name'], phone: String(o['Phone'] || '').replace(/^'+/, ''),
             branch: role === 'branch' ? (blist[0] || '') : o['Branch'], joining: o['Joining Date'],
             role: role,
             branches: role === 'branch' ? blist : [],
             active: String(o['Status'] || 'Active').toLowerCase() === 'inactive' ? 'no' : 'yes',
             pan: o['PAN'] || '', aadhaar: o['Aadhaar'] || '', password: o['Password'] || '',
             sm: o['SM'] || '', cp: o['CP Firm'] || '', loc: o['Location'] || '',
             created: o['Created On'], row: o._row, raw: o };
  }).filter(function (u) { return u.username; });
}
function findUser_(username) {
  username = String(username || '').trim().toLowerCase();
  return users_().filter(function (u) { return u.username === username; })[0] || null;
}
/* The optional fields kept with a caller. Blank is always allowed; a wrong-looking value is refused. */
function idFields_(x) {
  const pan = String(x.pan || '').trim().toUpperCase().replace(/\s+/g, '');
  const aadhaar = String(x.aadhaar || '').replace(/\D/g, '');
  if (pan && !/^[A-Z]{5}\d{4}[A-Z]$/.test(pan)) throw new Error('PAN should look like ABCDE1234F. Leave it blank if you do not have it.');
  if (aadhaar && aadhaar.length !== 12) throw new Error('Aadhaar should be 12 digits. Leave it blank if you do not have it.');
  return { 'PAN': pan, 'Aadhaar': aadhaar ? "'" + aadhaar : '', 'SM': String(x.sm || '').trim(),
           'CP Firm': String(x.cp || '').trim(), 'Location': String(x.loc || '').trim() };
}
function publicUser_(u) {
  return { username: u.username, name: u.name, first: u.first, last: u.last,
           phone: u.phone, branch: u.role === 'branch' ? u.branches.join(', ') : u.branch, joining: u.joining, role: u.role,
           active: u.active, created: u.created, pan: u.pan, aadhaar: u.aadhaar, sm: u.sm, cp: u.cp, loc: u.loc,
           password: u.password, branches: u.branches || [] };
}
function newToken_(username) {
  const props = PropertiesService.getScriptProperties(), today = todayKey_(), all = props.getProperties();
  Object.keys(all).forEach(function (k) {                // remove tokens from earlier days
    if (k.indexOf('t_') === 0 && all[k].split('|')[1] !== today) props.deleteProperty(k);
  });
  const token = Utilities.getUuid();
  props.setProperty('t_' + token, username + '|' + today);
  return token;
}
function auth_(token, needAdmin) {
  const v = token ? PropertiesService.getScriptProperties().getProperty('t_' + token) : null;
  if (!v || v.split('|')[1] !== todayKey_()) throw new Error('SESSION_EXPIRED');
  const u = findUser_(v.split('|')[0]);
  if (!u || u.active !== 'yes') throw new Error('SESSION_EXPIRED');
  // needAdmin: true = admin only; 'manage' = admin or branch manager
  if (needAdmin === 'manage') {
    if (u.role !== 'admin' && u.role !== 'branch') throw new Error('Only admin can do this.');
  } else if (needAdmin && u.role !== 'admin') {
    throw new Error('Only the main admin can do this. Ask your admin.');
  }
  return u;
}

// Login ID = first name + last name + last 4 digits of phone, e.g. vivekjadhao3210
function makeUsername_(name, digits, taken) {
  const parts = name.toLowerCase().split(' ').map(function (w) { return w.replace(/[^a-z]/g, ''); }).filter(String);
  let base = parts.length > 1 ? parts[0] + parts[parts.length - 1] : (parts[0] || 'caller');
  base = base.slice(0, 20) + (digits ? digits.slice(-4) : '');
  let u = base, n = 2;
  const used = taken ? function (x) { return !!taken[x]; } : function (x) { return !!findUser_(x); };
  while (used(u)) u = base + (n++);
  return u;
}
// 6-character password without confusing letters (no 0/o, 1/l/i)
function makePassword_() {
  const chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  let out = '';
  for (let i = 0; i < 6; i++) out += chars[Math.floor(Math.random() * chars.length)];
  return out;
}
function appUrl_() { try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; } }

/* ================= Attendance ================= */
function attendance_() {
  const out = [];
  table_('Attendance').rows.forEach(function (o) {
    const base = { date: o['Date'], username: String(o['Employee ID'] || '').toLowerCase(), name: o['Employee Name'],
                   branch: o['Branch'], sm: o['SM'], row: o._row, raw: o };
    if (!base.date || !base.username) return;
    if (o['Login Time']) out.push(Object.assign({}, base, { type: 'login', time: o['Login Time'], cp: o['CP Firm'],
      loc: o['Location'], late: o['Late'], status: o['Status'], message: o['Login Message'] }));
    if (o['Logout Time']) out.push(Object.assign({}, base, { type: 'logout', time: o['Logout Time'], total: o['Total Calls'],
      connect: o['Connect Calls'], lead: o['Lead of the Day'], visitToday: o['Site Visit Done'],
      visitTom: o['Tomorrow Site Visit'], wtd: o['Site Visit Confirmed WTD'], booking: o['Booking'], message: o['Logout Message'] }));
  });
  return out;
}

function buildMessage_(type, dateKey, name, d) {
  if (type === 'login') return [
    'Date : ' + msgDate_(dateKey),
    'Caller name : ' + name,
    'Cp firm : ' + d.cp,
    'SM :  ' + d.sm,
    'Location:  ' + d.loc,
    'Login time :' + d.time,
  ].join('\n');
  return [
    'Date: ' + msgDate_(dateKey),
    'Caller Name :- ' + name,
    'SM Name - ' + d.sm,
    'Total Calls:- ' + d.total,
    'Connect Calls: ' + d.connect,
    'Log out time:- ' + d.time,
    'Lead of the day:- ' + d.lead,
    'Site visit done today- ' + d.visitToday,
    'Tomorrow site visit: ' + d.visitTom,
    'Booking: ' + d.booking,
    'Site visit confirmed WTD: ' + d.wtd,
  ].join('\n');
}

// Validate the logout numbers sent by a caller
function logoutFields_(d) {
  const rec = {};
  ['total', 'connect', 'lead', 'visitToday', 'visitTom', 'booking', 'wtd'].forEach(function (k) {
    rec[k] = String(d[k] === undefined ? '' : d[k]).trim();
    if (!rec[k]) throw new Error('Please fill all logout fields (put 0 if none).');
  });
  if (Number(rec.connect) > Number(rec.total)) throw new Error('Connect calls cannot be more than Total calls.');
  return rec;
}
// Write a logout into the caller's Attendance row for that day
function writeLogout_(loginRec, rec, dateKey, name, postedAt, note) {
  const row = loginRec.raw;
  const lm = parse12_(loginRec.time), om = parse12_(rec.time), tot = Number(rec.total), con = Number(rec.connect);
  const message = buildMessage_('logout', dateKey, name, Object.assign({ sm: loginRec.sm }, rec));
  const upd = {
    'Logout Time': rec.time,
    'Hours Worked': om > lm ? Math.floor((om - lm) / 60) + 'h ' + ((om - lm) % 60) + 'm' : '',
    'Total Calls': rec.total, 'Connect Calls': rec.connect, 'Connect %': tot ? Math.round(con * 1000 / tot) / 1000 : '',
    'Lead of the Day': rec.lead, 'Site Visit Done': rec.visitToday, 'Tomorrow Site Visit': rec.visitTom,
    'Site Visit Confirmed WTD': rec.wtd, 'Booking': rec.booking, 'Status': 'Complete', 'Logout Posted At': postedAt,
    'Logout Message': message };
  if (note) upd['Admin Note'] = (row['Admin Note'] ? row['Admin Note'] + ' | ' : '') + note;
  updateObj_('Attendance', row._row, Object.assign({}, row, upd));
  return message;
}
function requests_() {
  if (!ss_().getSheetByName('Logout Requests')) return [];   // sheet is added by setup
  return table_('Logout Requests').rows.map(function (o) {
    return { id: o['Request ID'], requestedOn: o['Requested On'], username: String(o['Employee ID'] || '').toLowerCase(),
             name: o['Employee Name'], branch: o['Branch'], date: o['Date'], login: o['Login Time'], logout: o['Logout Time'],
             total: o['Total Calls'], connect: o['Connect Calls'], lead: o['Lead of the Day'], visitToday: o['Site Visit Done'],
             visitTom: o['Tomorrow Site Visit'], booking: o['Booking'], wtd: o['Site Visit Confirmed WTD'], reason: o['Reason'],
             status: o['Status'] || 'Pending', decidedOn: o['Decided On'], decidedBy: o['Decided By'], note: o['Admin Note'],
             row: o._row, raw: o };
  });
}

function callerState_(u) {
  const today = todayKey_();
  const mine = attendance_().filter(function (a) { return a.username === u.username; });
  const byDay = {};
  mine.forEach(function (a) { (byDay[a.date] = byDay[a.date] || {})[a.type] = a; });
  const days = Object.keys(byDay).sort().reverse();
  return {
    user: publicUser_(u),
    isAdmin: false,
    today: { date: today, login: (byDay[today] || {}).login || null, logout: (byDay[today] || {}).logout || null },
    missed: days.filter(function (d) { return byDay[d].login && !byDay[d].logout && (d < today || byDay[d].login.status === 'Logout missed'); }).slice(0, 5),
    history: days.slice(0, 10).map(function (d) {
      return { date: d, login: byDay[d].login ? byDay[d].login.time : '', logout: byDay[d].logout ? byDay[d].logout.time : '' };
    }),
    config: { sms: list_('SMs'), locations: list_('Locations'), cpFirms: list_('CP Firms'), reminderAt: setting_('Logout reminder time', '19:00') },
    fixed: { sm: u.sm || '', cp: u.cp || '', loc: u.loc || '' },   // set by the admin; the caller cannot change these
    serverMinutes: nowMinutes_(),
    requestable: requestableDays_(u, byDay, days, today),
    requests: requests_().filter(function (r) { return r.username === u.username; }).slice(-10).reverse().map(function (r) {
      return { id: r.id, date: r.date, logout: r.logout, status: r.status, note: r.note, requestedOn: r.requestedOn };
    }),
  };
}
// Days in the last 30 days with a login but no logout (and the day is over), that a caller may ask the admin to fill
function requestableDays_(u, byDay, days, today) {
  const since = addDays_(today, -30);
  const pending = {};
  requests_().forEach(function (r) { if (r.username === u.username && r.status === 'Pending') pending[r.date] = true; });
  return days.filter(function (d) {
    return d >= since && byDay[d].login && !byDay[d].logout && (d < today || byDay[d].login.status === 'Logout missed');
  }).map(function (d) { return { date: d, login: byDay[d].login.time, pending: !!pending[d] }; });
}
function stateFor_(u) {
  if (u.role === 'admin' || u.role === 'branch') {
    const sc = scopeOf_(u);
    return { user: publicUser_(u), isAdmin: true, isOwner: u.role === 'admin', scope: sc.branches };
  }
  return callerState_(u);
}

/* ================= API (called from the web page) ================= */
function api(action, p) {
  p = p || {};
  try {
    const fn = API[action];
    if (!fn) throw new Error('Unknown action');
    if (PAY_OPEN.indexOf(action) < 0 && pauseInfo_()) throw new Error('SERVICE_PAUSED');
    return JSON.parse(JSON.stringify({ ok: true, data: fn(p) }));
  } catch (e) {
    return { ok: false, error: e.message || String(e) };
  }
}


/* ================= Razorpay payments =================
   Keys live only in Script properties (Apps Script → Project Settings → Script properties):
     RAZORPAY_KEY_ID      rzp_test_... or rzp_live_...
     RAZORPAY_KEY_SECRET  the matching secret (never sent to the browser)
   Prices are worked out here, not taken from the browser, so nobody can change what they pay. */
const PAY_PLANS = { basic: [1999, 2999, 3499], pro: [2999, 4499, 4999], premium: [3999, 5999, 5999] };
const PAY_NAMES = { basic: 'Basic', pro: 'Pro', premium: 'Premium' };
const PAY_UPI = 'spanipatra79@okhdfcbank';   // UPI ID shown to clients
const UPI_COLS = ['Submitted On', 'For Month', 'Plan', 'Cycle', 'Callers', 'Amount', 'UTR', 'Submitted By', 'Confirmed', 'Email', 'Invoice No.'];
const PAY_NOTIFY = 'surajsingh511921@gmail.com';   // every payment is emailed here
function paySign_(utr) {
  const pr = PropertiesService.getScriptProperties();
  let k = pr.getProperty('PAY_SIGN'); if (!k) { k = Utilities.getUuid() + Utilities.getUuid(); pr.setProperty('PAY_SIGN', k); }
  return Utilities.computeHmacSha256Signature(String(utr), k).map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('').slice(0, 32);
}
function emailOf_(username) { return String(PropertiesService.getScriptProperties().getProperty('EMAIL_' + String(username).toLowerCase()) || ''); }
function bizName_() { return String(PropertiesService.getScriptProperties().getProperty('BUSINESS_NAME') || 'Team Attendance'); }
function nextInvoiceNo_() {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const pr = PropertiesService.getScriptProperties(), y = Utilities.formatDate(new Date(), TZ, 'yyyy'), key = 'INV_SEQ_' + y;
    const n = Number(pr.getProperty(key) || 0) + 1; pr.setProperty(key, String(n));
    return 'TA-' + y + '-' + ('00' + n).slice(-3);
  } finally { lock.releaseLock(); }
}
function inr_(n) { return '₹' + Number(n || 0).toLocaleString('en-IN'); }
function invoiceNo_(month, ref) { return 'TA-' + String(month).replace(/\D/g, '') + '-' + String(ref).replace(/\W/g, '').slice(-6).toUpperCase(); }
function invoiceHtml_(x) {
  return mailWith_(MAIL_GREEN, { icon: '✅', kicker: 'PAYMENT CONFIRMED · INVOICE ' + x.no, title: 'Thank you, your payment is confirmed',
    body: 'Hi ' + String(x.to || '').replace(/</g, '&lt;') + ', here is your invoice from <b>' + bizName_().replace(/</g, '&lt;') + '</b>. Keep this email for your records.',
    rows: [['Invoice no.', x.no], ['Billed to', x.to], ['Plan', x.plan + ' (' + x.cycle + ')'], ['For', x.period], ['Paid by', x.method], ['Reference', x.ref], ['Paid on', x.paidOn]],
    amountLabel: 'Total paid', amount: inr_(x.amount), button: { text: 'Open Billing', url: 'https://suraj944.github.io/team-attendance/', color: '#141414' },
    footer: 'Invoice' });
}
function mailSafe_(to, subject, html) { try { if (to) MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'Team Attendance', replyTo: PAY_NOTIFY }); } catch (e) { console.log('mail failed: ' + e); } }
/* One email layout for every mail (design B): colour strip, icon + title, text, optional timeline, rows, amount, button, footer. */
function mailB_(o) {
  const F = 'font-family:Arial,Helvetica,sans-serif;', c = o.color || '#f59e0b', soft = o.soft || '#fef3c7', dark = o.dark || '#b45309';
  const esc = function (t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); };
  let h = '<table width="100%" cellpadding="0" cellspacing="0" style="background:#f4f5f7;padding:28px 0"><tr><td align="center">' +
    '<table width="520" cellpadding="0" cellspacing="0" style="max-width:520px;width:100%;background:#ffffff;border-radius:16px;overflow:hidden;border:1px solid #e3e5e8">' +
    '<tr><td style="height:6px;background:' + c + ';font-size:0;line-height:0">&nbsp;</td></tr>' +
    '<tr><td style="padding:26px 28px 6px;' + F + '"><table cellpadding="0" cellspacing="0"><tr>' +
    '<td style="width:46px;height:46px;background:' + soft + ';border-radius:12px;text-align:center;font-size:22px">' + (o.icon || '🔔') + '</td>' +
    '<td style="padding-left:14px"><div style="font-size:12px;color:' + dark + ';font-weight:bold;letter-spacing:.5px">' + esc(o.kicker) + '</div>' +
    '<div style="font-size:20px;font-weight:bold;color:#141414">' + esc(o.title) + '</div></td></tr></table></td></tr>' +
    '<tr><td style="padding:14px 28px 6px;' + F + 'font-size:14px;color:#3a3a3a;line-height:1.6">' + (o.body || '') + '</td></tr>';
  if (o.timeline) {
    const t = o.timeline, cell = function (i, d, label, red, edge) {
      const on = t.at === i, col = red ? '#b91c1c' : '#92400e';
      return '<td width="33%" style="padding:12px;text-align:center;background:' + (on ? '#fffbeb' : '#ffffff') + ';border:1px solid #fde68a;' + edge + '">' +
        '<div style="font-size:11px;color:' + col + '">' + d + '</div><div style="font-size:12px;font-weight:bold;color:' + (red ? '#b91c1c' : '#141414') + ';margin-top:3px">' + label + (on ? ' ●' : '') + '</div></td>';
    };
    h += '<tr><td style="padding:10px 28px 4px"><table width="100%" cellpadding="0" cellspacing="0" style="' + F + 'border-collapse:separate"><tr>' +
      cell(0, t.d1, 'Reminder', false, 'border-radius:10px 0 0 10px;') + cell(1, t.d2, 'Due date', false, 'border-left:0;border-right:0;') +
      cell(2, t.d3, 'Pause', true, 'border-radius:0 10px 10px 0;') + '</tr></table></td></tr>';
  }
  if (o.rows && o.rows.length) {
    h += '<tr><td style="padding:12px 28px 0;' + F + '"><table width="100%" cellpadding="0" cellspacing="0">' + o.rows.map(function (r) {
      return '<tr><td style="padding:9px 0;color:#6b6b6b;font-size:13px;border-bottom:1px solid #eeeeee">' + esc(r[0]) + '</td>' +
        '<td align="right" style="padding:9px 0;font-size:13px;color:#141414;font-weight:bold;border-bottom:1px solid #eeeeee">' + esc(r[1]) + '</td></tr>';
    }).join('') + '</table></td></tr>';
  }
  h += '<tr><td style="padding:18px 28px 24px;' + F + '">';
  if (o.amount != null) h += '<table width="100%" cellpadding="0" cellspacing="0"><tr><td style="font-size:13px;color:#6b6b6b">' + esc(o.amountLabel || 'Amount due') + '</td>' +
    '<td align="right" style="font-size:26px;font-weight:bold;color:#141414">' + esc(o.amount) + '</td></tr></table>';
  if (o.button && o.button.url) h += '<div style="margin-top:18px"><a href="' + o.button.url + '" style="display:inline-block;background:' + (o.button.color || c) +
    ';color:#ffffff;' + F + 'font-size:14px;font-weight:bold;text-decoration:none;padding:13px 26px;border-radius:10px">' + esc(o.button.text) + '</a></div>';
  if (o.note) h += '<div style="margin-top:12px;font-size:12px;color:#8a8a8a;line-height:1.6">' + o.note + '</div>';
  const ph = String(PropertiesService.getScriptProperties().getProperty('SUPPORT_PHONE') || '').trim();
  h += '</td></tr><tr><td style="padding:16px 28px;border-top:1px solid #eeeeee;' + F + '">' +
    '<div style="font-size:12px;font-weight:bold;color:#141414">Customer support</div>' +
    '<div style="font-size:12px;color:#6b6b6b;line-height:1.7;margin-top:3px">Need help? Reply to this email or write to ' +
    '<a href="mailto:' + PAY_NOTIFY + '" style="color:#141414">' + PAY_NOTIFY + '</a>' +
    (ph ? '<br>Call / WhatsApp: <a href="tel:' + ph.replace(/[^\d+]/g, '') + '" style="color:#141414">' + esc(ph) + '</a>' : '') + '</div></td></tr>' +
    '<tr><td style="padding:14px 28px;background:#fafafa;border-top:1px solid #eeeeee;' + F + 'font-size:11px;color:#9a9a9a;line-height:1.6">' +
    esc(bizName_()) + ' · ' + esc(o.footer || 'Automatic email') + '</td></tr></table></td></tr></table>';
  return h;
}
const MAIL_GREEN = { color: '#16a34a', soft: '#dcfce7', dark: '#15803d' }, MAIL_RED = { color: '#dc2626', soft: '#fee2e2', dark: '#b91c1c' },
      MAIL_BLUE = { color: '#2563eb', soft: '#dbeafe', dark: '#1d4ed8' };
function mailWith_(base, o) { Object.keys(base).forEach(function (k) { if (o[k] == null) o[k] = base[k]; }); return mailB_(o); }
function upiSheet_() {
  const ss = ss_(); let s = ss.getSheetByName('UPI Payments');
  if (!s) {
    s = ss.insertSheet('UPI Payments'); s.getRange(1, 1, 1, UPI_COLS.length).setValues([UPI_COLS]); s.setFrozenRows(1);
    s.getRange(1, 1, 1, UPI_COLS.length).setFontWeight('bold');
    s.getRange(2, 9, 999, 1).insertCheckboxes();
    s.getRange(1, 13).setValue('Tick "Confirmed" after you see the money in your bank. Only confirmed rows count as paid.');
  }
  return s;
}
function upiRows_() {
  return upiSheet_().getDataRange().getValues().slice(1).filter(function (r) { return r[6]; }).map(function (r) {
    const m = r[1] instanceof Date ? Utilities.formatDate(r[1], TZ, 'yyyy-MM') : String(r[1]).replace(/^'/, '');
    return { paidOn: r[0] instanceof Date ? Utilities.formatDate(r[0], TZ, 'dd-MMM-yyyy HH:mm') : String(r[0]), month: m, plan: String(r[2]), cycle: String(r[3]),
      callers: String(r[4]), amount: String(r[5]), utr: String(r[6]), by: String(r[7]), confirmed: r[8] === true, email: String(r[9] || ''), invoiceNo: String(r[10] || '') };
  });
}
const PAY_COLS = ['Paid On', 'For Month', 'Plan', 'Cycle', 'Callers', 'Amount', 'Order ID', 'Payment ID', 'Paid By', 'Invoice No.'];
function payKeys_() {
  const pr = PropertiesService.getScriptProperties();
  return { id: String(pr.getProperty('RAZORPAY_KEY_ID') || '').trim(), secret: String(pr.getProperty('RAZORPAY_KEY_SECRET') || '').trim() };
}
function paySheet_() {
  const ss = ss_(); let s = ss.getSheetByName('Payments');
  if (!s) { s = ss.insertSheet('Payments'); s.getRange(1, 1, 1, PAY_COLS.length).setValues([PAY_COLS]); s.setFrozenRows(1); }
  return s;
}
function payPrice_(plan, cycle) {
  const prices = PAY_PLANS[plan]; if (!prices) throw new Error('Please pick a plan.');
  const n = users_().filter(function (u) { return u.role === 'caller' && u.active === 'yes'; }).length;
  const band = n <= 50 ? 0 : n <= 150 ? 1 : 2, full = prices[band] * (cycle === 'y' ? 10 : 1);
  // Already paid this month? An upgrade only costs the difference for the days that are left.
  const st = paidState_();
  if (st.yearly) throw new Error('Your yearly plan is active. You can change plans when it renews.');
  if (st.paid && cycle === 'm') {
    if (prices[band] <= st.paid) throw new Error('This month is already paid. The new plan starts from next month.');
    return { callers: n, amount: Math.ceil((prices[band] - st.paid) * st.daysLeft / st.days), prorated: true };
  }
  return { callers: n, amount: full };
}
function paidState_() {
  const now = new Date(), thisM = Utilities.formatDate(now, TZ, 'yyyy-MM');
  const idx = function (m) { const a = String(m || '').replace(/^'/, '').split('-'); return Number(a[0]) * 12 + Number(a[1]) - 1; };
  const list = payList_(); let paid = 0, yearly = false;
  list.forEach(function (x) {
    const d = idx(thisM) - idx(x.month);
    if (x.cycle === 'Yearly' && d >= 0 && d < 12) yearly = true;
    else if (String(x.month) === thisM) paid += Number(x.amount) || 0;
  });
  const y = now.getFullYear(), m = now.getMonth(), days = new Date(y, m + 1, 0).getDate(), day = Number(Utilities.formatDate(now, TZ, 'd'));
  return { paid: paid, yearly: yearly, days: days, daysLeft: days - day + 1 };
}
/* Service pause: once the lock is switched on (Script property PAY_LOCK = on), the bill for a month is due on the 5th.
   From the 6th, if that month is not paid (or covered by a yearly payment), everything except signing in
   and paying is paused — for the admin, branch managers and callers. Without PAY_LOCK, nothing is ever paused. */
const PAY_DUE_DAY = 5;
const PAY_OPEN = ['login', 'me', 'adminData', 'payConfig', 'payOrder', 'payVerify', 'payUpi'];
function pauseInfo_() {
  // The lock is switched on by adding Script property PAY_LOCK = on (Apps Script → Project Settings).
  if (String(PropertiesService.getScriptProperties().getProperty('PAY_LOCK') || '').toLowerCase() !== 'on') return null;
  const c = CacheService.getScriptCache(), hit = c.get('pause_v1');
  if (hit) return hit === '0' ? null : JSON.parse(hit);
  const now = new Date(), thisM = Utilities.formatDate(now, TZ, 'yyyy-MM'), day = Number(Utilities.formatDate(now, TZ, 'd'));
  const idx = function (m) { const a = String(m || '').replace(/^'/, '').split('-'); return Number(a[0]) * 12 + Number(a[1]) - 1; };
  const paid = payList_().some(function (x) {
    const d = idx(thisM) - idx(x.month);
    return x.month.replace(/^'/, '') === thisM || (x.cycle === 'Yearly' && d >= 0 && d < 12);
  });
  const out = (paid || day <= PAY_DUE_DAY) ? null : { month: Utilities.formatDate(now, TZ, 'MMMM yyyy'), due: PAY_DUE_DAY + ' ' + Utilities.formatDate(now, TZ, 'MMM') };
  c.put('pause_v1', out ? JSON.stringify(out) : '0', 60);
  return out;
}
/* Run this once from the editor (select allowPaymentEmails, press Run, then Allow): it lets the script send
   payment emails and starts the daily bill reminders (9 AM). */
function allowPaymentEmails() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'billingReminders') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('billingReminders').timeBased().everyDays(1).atHour(9).inTimezone(TZ).create();
  mailSafe_(PAY_NOTIFY, 'Team Attendance — payment emails are on', mailWith_(MAIL_GREEN, { icon: '✅', kicker: 'ALL SET', title: 'Payment emails are on',
    body: 'You will get an email for every payment, with its UTR and a Confirm button. Bill reminders go out on the 3rd (2 days before) and the 5th (due date) at 9 AM. The service pauses on the 6th if the lock is on.', footer: 'Setup' }));
}
/* Daily: remind the account admins before and on the due date if this month is not paid. */
function billingReminders() { sendReminders_(Number(Utilities.formatDate(new Date(), TZ, 'd')), null); }
/* Sends the bill reminder for this day (3rd = 2 days left, 5th = due today, 6th = paused). onlyTo: send just to this address (a sample). */
function sendReminders_(day, onlyTo) {
  if ([PAY_DUE_DAY - 2, PAY_DUE_DAY, PAY_DUE_DAY + 1].indexOf(day) < 0) return;
  const lock = String(PropertiesService.getScriptProperties().getProperty('PAY_LOCK') || '').toLowerCase() === 'on';
  if (!onlyTo) { const st = paidState_(); if (st.paid || st.yearly) return; if (day === PAY_DUE_DAY + 1 && !lock) return; }
  const now = new Date(), mon = Utilities.formatDate(now, TZ, 'MMM'), month = Utilities.formatDate(now, TZ, 'MMMM yyyy');
  // what they are likely to pay: their last plan at today's team size, else "choose a plan"
  let planName = '', amount = null;
  try {
    const last = payList_().filter(function (x) { return x.plan && x.plan !== 'TEST'; })[0];
    const key = last && Object.keys(PAY_NAMES).filter(function (k) { return PAY_NAMES[k] === last.plan; })[0];
    if (key) { const n = users_().filter(function (u) { return u.role === 'caller' && u.active === 'yes'; }).length;
      planName = PAY_NAMES[key] + ' · Monthly'; amount = PAY_PLANS[key][n <= 50 ? 0 : n <= 150 ? 1 : 2]; }
  } catch (e) {}
  const link = 'https://suraj944.github.io/team-attendance/', due = PAY_DUE_DAY + ' ' + mon;
  const k = day === PAY_DUE_DAY - 2 ? { icon: '⏰', kicker: 'PAYMENT REMINDER', title: (PAY_DUE_DAY - day) + ' days left to pay', at: 0, subj: '⏰ ' + (PAY_DUE_DAY - day) + ' days left — Team Attendance bill' } :
            day === PAY_DUE_DAY ? { icon: '📅', kicker: 'DUE TODAY', title: 'Your bill is due today', at: 1, subj: '📅 Due today — Team Attendance bill' } :
                        { icon: '⛔', kicker: 'SERVICE PAUSED', title: 'Your service is paused', at: 2, subj: '⛔ Service paused — payment needed' };
  const rows = [['Billing month', month], ['Due date', due + ' ' + Utilities.formatDate(now, TZ, 'yyyy')]]; if (planName) rows.unshift(['Plan', planName]);
  const list = onlyTo ? [{ name: 'Suraj', email: onlyTo }] : users_().filter(function (u) { return u.role === 'admin'; }).map(function (u) { return { name: u.name, email: emailOf_(u.username) }; });
  list.forEach(function (u) {
    const nm = String(u.name || '').replace(/</g, '&lt;');
    const body = day === PAY_DUE_DAY - 2 ? 'Hi ' + nm + ', your bill for <b>' + month + '</b> is due on <b>' + due + '</b>.' + (lock || onlyTo ? ' If it isn\'t paid by then, the service pauses from ' + (PAY_DUE_DAY + 1) + ' ' + mon + '.' : '') :
                 day === PAY_DUE_DAY ? 'Hi ' + nm + ', your bill for <b>' + month + '</b> is due <b>today</b>.' + (lock || onlyTo ? ' Please pay today so the service keeps running tomorrow.' : '') :
                 'Hi ' + nm + ', your bill for <b>' + month + '</b> was not paid, so the service is paused. Pay now and it switches back on straight away.';
    const base = day === PAY_DUE_DAY + 1 ? MAIL_RED : {};
    mailSafe_(u.email, k.subj, mailWith_(base, { icon: k.icon, kicker: k.kicker, title: k.title, body: body,
      timeline: { at: k.at, d1: (PAY_DUE_DAY - 2) + ' ' + mon, d2: PAY_DUE_DAY + ' ' + mon, d3: (PAY_DUE_DAY + 1) + ' ' + mon }, rows: rows,
      amount: amount != null ? inr_(amount) : null, button: { text: amount != null ? 'Pay ' + inr_(amount) + ' now' : 'Open Billing', url: link },
      note: 'UPI, QR or card, all on the Billing page. Already paid? You can ignore this email.', footer: 'Automatic bill reminder' }));
  });
}
/* Run from the editor to see the reminder emails: sends the "3 days left" sample to you. */
function sendSampleReminder() { sendReminders_(PAY_DUE_DAY - 2, PAY_NOTIFY); }
function payList_() {
  const s = paySheet_();
  return s.getDataRange().getDisplayValues().slice(1).filter(function (r) { return r[7]; }).map(function (r) {
    return { paidOn: r[0], month: String(r[1]).replace(/^'/, ''), plan: r[2], cycle: r[3], callers: r[4], amount: r[5], orderId: r[6], paymentId: r[7], invoiceNo: r[9] || '' };
  }).concat(upiRows_().filter(function (u) { return u.confirmed && u.plan !== 'TEST'; }).map(function (u) {
    return { paidOn: u.paidOn, month: u.month, plan: u.plan, cycle: u.cycle, callers: u.callers, amount: u.amount, orderId: '', paymentId: 'UPI ' + u.utr, invoiceNo: u.invoiceNo };
  })).reverse().slice(0, 24);
}

const API = {

  /* ---------- Razorpay ---------- */
  payConfig: function (p) {
    auth_(p.token, true);
    const k = payKeys_();
    const thisM = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
    const pend = upiRows_().filter(function (u) { return !u.confirmed && u.month === thisM && u.plan !== 'TEST'; }).pop() || null;
    return { enabled: !!(k.id && k.secret), keyId: k.id, test: /^rzp_test_/.test(k.id), payments: payList_(), upi: PAY_UPI, upiPending: pend, state: paidState_(), business: bizName_() };
  },
  payOrder: function (p) {
    const me = auth_(p.token, true), k = payKeys_();
    if (!k.id || !k.secret) throw new Error('Online payment is not set up yet.');
    const plan = String(p.plan || ''), cycle = p.cycle === 'y' ? 'y' : 'm', pr = payPrice_(plan, cycle);
    const month = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
    const res = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Basic ' + Utilities.base64Encode(k.id + ':' + k.secret) },
      payload: JSON.stringify({ amount: pr.amount * 100, currency: 'INR', receipt: 'TA-' + month.replace('-', '') + '-' + Date.now().toString(36),
        notes: { plan: plan, cycle: cycle, callers: String(pr.callers), month: month, by: me.username } })
    });
    const o = JSON.parse(res.getContentText() || '{}');
    if (res.getResponseCode() >= 300 || !o.id) throw new Error('Could not start the payment: ' + ((o.error && o.error.description) || ('code ' + res.getResponseCode())));
    return { orderId: o.id, amount: o.amount, keyId: k.id, plan: PAY_NAMES[plan], cycle: cycle, name: me.name, phone: me.phone || '' };
  },
  payUpi: function (p) {
    const me = auth_(p.token, true), utr = String(p.utr || '').replace(/\D/g, '');
    if (!/^\d{12}$/.test(utr)) throw new Error('Enter the 12-digit UTR from your UPI app.');
    if (upiRows_().some(function (u) { return u.utr === utr; })) throw new Error('This UTR has already been sent.');
    if (p.agree !== true) throw new Error('Please tick the box to agree to the payment rules.');
    const plan = String(p.plan || ''), cycle = p.cycle === 'y' ? 'y' : 'm';
    const test = p.test === true && me.role === 'admin';
    const pr = test ? { callers: '', amount: 1 } : payPrice_(plan, cycle);   // ₹1 test payment: recorded, but never counts as paid
    const s = upiSheet_(), row = s.getLastRow() + 1;
    const email = String(p.email || emailOf_(me.username) || '').trim().toLowerCase();
    s.getRange(row, 1, 1, 10).setValues([[Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm'), "'" + Utilities.formatDate(new Date(), TZ, 'yyyy-MM'),
      test ? 'TEST' : PAY_NAMES[plan], cycle === 'y' ? 'Yearly' : 'Monthly', pr.callers, test ? 1 : pr.amount, "'" + utr, me.name, false, email]]);
    s.getRange(row, 9).insertCheckboxes();
    const amt = test ? 1 : pr.amount, planName = test ? 'TEST' : PAY_NAMES[plan];
    let link = '';
    try { link = ScriptApp.getService().getUrl() + '?confirm=' + utr + '&k=' + paySign_(utr); } catch (e) {}
    const cyc = cycle === 'y' ? 'Yearly' : 'Monthly';
    mailSafe_(PAY_NOTIFY, (test ? '[TEST] ' : '') + 'New UPI payment ' + inr_(amt) + ' — UTR ' + utr, mailWith_(MAIL_BLUE, { icon: '💰', kicker: test ? 'TEST PAYMENT' : 'NEW UPI PAYMENT',
      title: me.name + ' paid ' + inr_(amt), body: 'Open your bank app and look for this UTR. If the money is there, tap <b>Confirm payment</b>. The invoice then goes to the buyer and to you.',
      rows: [['UTR', utr], ['Plan', planName + ' (' + cyc + ')'], ['Paid by', me.name], ['Receipt email', email || '—']], amountLabel: 'Amount', amount: inr_(amt),
      button: { text: 'Confirm payment', url: link, color: '#16a34a' }, note: 'Or tick "Confirmed" on the UPI Payments sheet.', footer: 'Payment alert' }));
    mailSafe_(email, 'We received your payment details — ' + inr_(amt), mailWith_(MAIL_BLUE, { icon: '⏳', kicker: 'PAYMENT RECEIVED · CHECKING',
      title: 'Thanks! We are checking your payment', body: 'Hi ' + String(me.name).replace(/</g, '&lt;') + ', we got your UPI payment details. We check it with the bank and then email your invoice. Nothing else to do.',
      rows: [['UTR', utr], ['Plan', planName + ' (' + cyc + ')']], amountLabel: 'Amount', amount: inr_(amt), footer: 'Payment receipt' }));
    try { CacheService.getScriptCache().remove('pause_v1'); } catch (e) {}
    return { ok: true };
  },
  payVerify: function (p) {
    const me = auth_(p.token, true), k = payKeys_();
    const oid = String(p.orderId || ''), pid = String(p.paymentId || ''), sig = String(p.signature || '');
    if (!oid || !pid || !sig) throw new Error('Payment details are missing.');
    const raw = Utilities.computeHmacSha256Signature(oid + '|' + pid, k.secret);
    const hex = raw.map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
    if (hex !== sig) throw new Error('We could not confirm this payment. If money was taken, contact us with payment ID ' + pid + '.');
    // fetch the order back from Razorpay so the recorded amount and plan are the real ones
    const res = UrlFetchApp.fetch('https://api.razorpay.com/v1/orders/' + encodeURIComponent(oid), {
      muteHttpExceptions: true, headers: { Authorization: 'Basic ' + Utilities.base64Encode(k.id + ':' + k.secret) } });
    const o = JSON.parse(res.getContentText() || '{}'), n = o.notes || {};
    const s = paySheet_();
    const seen = s.getDataRange().getDisplayValues().some(function (r) { return r[7] === pid; });
    const invNo = seen ? '' : nextInvoiceNo_();
    if (!seen) s.appendRow([Utilities.formatDate(new Date(), TZ, 'dd-MMM-yyyy HH:mm'), "'" + (n.month || ''), PAY_NAMES[n.plan] || n.plan || '',
      n.cycle === 'y' ? 'Yearly' : 'Monthly', n.callers || '', (Number(o.amount) || 0) / 100, oid, pid, me.name, invNo]);
    try { CacheService.getScriptCache().remove('pause_v1'); } catch (e) {}
    if (!seen) {
      const inv = invoiceHtml_({ no: invNo, to: me.name, plan: PAY_NAMES[n.plan] || n.plan || '', cycle: n.cycle === 'y' ? 'Yearly' : 'Monthly',
        period: n.month || '', method: 'Razorpay', ref: pid, paidOn: Utilities.formatDate(new Date(), TZ, 'dd MMM yyyy'), amount: (Number(o.amount) || 0) / 100 });
      mailSafe_(PAY_NOTIFY, 'New payment ' + inr_((Number(o.amount) || 0) / 100) + ' from ' + me.name, inv);
      mailSafe_(emailOf_(me.username), 'Payment received — Team Attendance invoice', inv);
    }
    return { payments: payList_() };
  },
  login: function (p) {
    const u = findUser_(p.username);
    if (!u || !String(u.password || '') || String(u.password) !== String(p.password || '').trim())
      throw new Error('Wrong Login ID or password.');
    if (u.active !== 'yes') throw new Error('Your account is inactive. Please contact admin.');
    const st = stateFor_(u);
    st.token = newToken_(u.username);
    st.paused = pauseInfo_();
    return st;
  },

  me: function (p) { const st = stateFor_(auth_(p.token)); st.paused = pauseInfo_(); return st; },

  post: function (p) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const u = auth_(p.token);
      if (u.role === 'admin') throw new Error('Admin account cannot post attendance.');
      const type = p.type, d = p.data || {}, today = todayKey_();
      if (type !== 'login' && type !== 'logout') throw new Error('Wrong entry type.');
      const st = callerState_(u);
      if (st.today[type]) throw new Error((type === 'login' ? 'Login' : 'Logout') + ' already posted today at ' + st.today[type].time + '. Only one ' + type + ' is allowed per day.');
      const rec = {};
      if (type === 'login') {
        const h = Number(d.hour), m = Number(d.min);
        if (!(h >= 1 && h <= 12) || !(m >= 0 && m <= 59) || (d.ap !== 'AM' && d.ap !== 'PM')) throw new Error('Please choose the login time.');
        const mins = (h % 12 + (d.ap === 'PM' ? 12 : 0)) * 60 + m;
        if (mins > nowMinutes_()) throw new Error('Login time cannot be in the future.');
        rec.time = fmt12_(mins);
        // only the admin sets these; a caller without them cannot post
        const missing = [];
        if (!u.sm) missing.push('SM name');
        if (!u.cp) missing.push('CP firm');
        if (!u.loc) missing.push('Location');
        if (missing.length) throw new Error('Your admin has not set your ' + missing.join(', ') +
          ' yet. Please ask your admin to set it in the admin panel.');
        rec.sm = u.sm; rec.cp = u.cp; rec.loc = u.loc;
        // the phone's GPS position is required with every login
        const g = d.gps || {}, lat = Number(g.lat), lng = Number(g.lng), acc = Number(g.acc);
        if (!isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180 || (lat === 0 && lng === 0))
          throw new Error('Your location is needed to post the Login. Turn on location and press Allow, then try again.');
        rec.gps = lat.toFixed(6) + ',' + lng.toFixed(6);
        rec.acc = isFinite(acc) && acc > 0 ? Math.round(acc) : '';
        rec.map = 'https://maps.google.com/?q=' + rec.gps;
        if (!rec.sm) throw new Error('Please choose the SM.');
        if (!rec.cp) throw new Error('Please enter the CP firm.');
        if (!rec.loc) throw new Error('Please enter the location.');
      } else {
        if (!st.today.login) throw new Error('Please post your Login first.');
        Object.assign(rec, logoutFields_(d));
        const lmins = parse12_(st.today.login.time);
        let omins;
        if (d.hour === undefined || d.hour === '') {
          omins = nowMinutes_();                    // older page open somewhere: fall back to the server clock
        } else {
          const oh = Number(d.hour), om = Number(d.min);
          if (!(oh >= 1 && oh <= 12) || !(om >= 0 && om <= 59) || (d.ap !== 'AM' && d.ap !== 'PM'))
            throw new Error('Please choose the logout time.');
          omins = (oh % 12 + (d.ap === 'PM' ? 12 : 0)) * 60 + om;
        }
        if (omins > nowMinutes_()) throw new Error('Logout time cannot be in the future.');
        if (omins <= lmins) throw new Error('Logout time must be after your login time (' + st.today.login.time + ').');
        rec.time = fmt12_(omins);
        rec.sm = st.today.login.sm;                 // SM fixed from today's login
      }
      let message = type === 'login' ? buildMessage_(type, today, u.name, rec) + '\nLive location : ' + rec.map : '';
      const posted = now_('dd-MM-yyyy HH:mm:ss');
      if (type === 'login') {
        const lp = setting_('Late after', '10:00').split(':');
        appendObj_('Attendance', { 'Date': today, 'Day': DAYS_[dow_(today)].slice(0, 3), 'Employee ID': u.username,
          'Employee Name': u.name, 'Branch': u.branch, 'SM': rec.sm, 'CP Firm': rec.cp, 'Location': rec.loc,
          'Login Time': rec.time, 'Late': parse12_(rec.time) > Number(lp[0]) * 60 + Number(lp[1] || 0) ? 'Yes' : 'No',
          'Status': 'Logout pending', 'Login Posted At': posted, 'Login Message': message,
          'Login GPS': rec.gps, 'GPS Accuracy (m)': rec.acc, 'Login Map': rec.map });
      } else {
        message = writeLogout_(st.today.login, rec, today, u.name, posted, '');
      }
      return { message: message, state: callerState_(u) };
    } finally {
      lock.releaseLock();
    }
  },

  /* Caller asks the admin to add a logout they forgot */
  requestLogout: function (p) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const u = auth_(p.token);
      if (u.role === 'admin') throw new Error('Admin account cannot send requests.');
      const d = p.data || {}, date = normDate_(d.date);
      const st = callerState_(u);
      const day = st.requestable.filter(function (x) { return x.date === date; })[0];
      if (!day) throw new Error('You can request only for a day with a Login and no Logout (last 30 days).');
      if (day.pending) throw new Error('A request for ' + msgDate_(date) + ' is already waiting for the admin.');
      const h = Number(d.hour), m = Number(d.min);
      if (!(h >= 1 && h <= 12) || !(m >= 0 && m <= 59) || (d.ap !== 'AM' && d.ap !== 'PM')) throw new Error('Please choose the logout time.');
      const mins = (h % 12 + (d.ap === 'PM' ? 12 : 0)) * 60 + m;
      if (mins <= parse12_(day.login)) throw new Error('Logout time must be after your login time (' + day.login + ').');
      const rec = logoutFields_(d);
      const reason = String(d.reason || '').trim();
      if (reason.length < 3) throw new Error('Please write the reason (why the logout was missed).');
      appendObj_('Logout Requests', {
        'Request ID': 'R' + now_('yyyyMMddHHmmss') + Math.floor(Math.random() * 900 + 100),
        'Requested On': now_('dd-MM-yyyy HH:mm'), 'Employee ID': u.username, 'Employee Name': u.name, 'Branch': u.branch,
        'Date': date, 'Login Time': day.login, 'Logout Time': fmt12_(mins), 'Total Calls': rec.total, 'Connect Calls': rec.connect,
        'Lead of the Day': rec.lead, 'Site Visit Done': rec.visitToday, 'Tomorrow Site Visit': rec.visitTom, 'Booking': rec.booking,
        'Site Visit Confirmed WTD': rec.wtd, 'Reason': reason, 'Status': 'Pending' });
      return { state: callerState_(u) };
    } finally {
      lock.releaseLock();
    }
  },

  /* ---------- Admin ---------- */
  adminRequests: function (p) {
    const me = auth_(p.token, 'manage'), sc = scopeOf_(me);
    const all = requests_().filter(function (r) { return sc.all || inScope_(sc, branchOf_(r.username)); });
    const pend = all.filter(function (r) { return r.status === 'Pending'; });
    const done = all.filter(function (r) { return r.status !== 'Pending'; }).slice(-50).reverse();
    const strip = function (r) { const o = Object.assign({}, r); delete o.raw; delete o.row; return o; };
    return { pending: pend.map(strip), decided: done.map(strip) };
  },

  decideRequest: function (p) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const admin = auth_(p.token, 'manage'), sc = scopeOf_(admin);
      const r = requests_().filter(function (x) { return x.id === p.id; })[0];
      if (!r) throw new Error('Request not found.');
      if (!inScope_(sc, branchOf_(r.username))) throw new Error('This request is not from your branch.');
      if (r.status !== 'Pending') throw new Error('This request was already ' + r.status.toLowerCase() + '.');
      const note = String(p.note || '').trim();
      const decided = now_('dd-MM-yyyy HH:mm');
      if (p.approve) {
        const login = attendance_().filter(function (a) { return a.username === r.username && a.date === r.date && a.type === 'login'; })[0];
        const logout = attendance_().filter(function (a) { return a.username === r.username && a.date === r.date && a.type === 'logout'; })[0];
        if (!login) throw new Error('No Login found for ' + r.name + ' on ' + msgDate_(r.date) + '.');
        if (logout) throw new Error(r.name + ' already has a Logout on ' + msgDate_(r.date) + '. Reject this request.');
        writeLogout_(login, { time: r.logout, total: r.total, connect: r.connect, lead: r.lead, visitToday: r.visitToday,
          visitTom: r.visitTom, booking: r.booking, wtd: r.wtd }, r.date, r.name, 'Added from request ' + decided,
          'Logout added from request (' + r.reason + '), approved by ' + admin.name + ' on ' + decided);
      }
      updateObj_('Logout Requests', r.row, Object.assign({}, r.raw, { 'Status': p.approve ? 'Approved' : 'Rejected',
        'Decided On': decided, 'Decided By': admin.name, 'Admin Note': note }));
      return API.adminRequests(p);
    } finally {
      lock.releaseLock();
    }
  },

  adminData: function (p) {
    const me = auth_(p.token, 'manage'), sc = scopeOf_(me);
    const mine = function (u) { return sc.all || (u.role === 'caller' && inScope_(sc, u.branch)) || u.username === me.username; };
    return {
      isOwner: sc.all, scope: sc.branches,
      me: Object.assign(publicUser_(me), { email: emailOf_(me.username) }),
      users: users_().filter(mine).map(publicUser_),
      branches: sc.all ? list_('Branches') : sc.branches,
      allBranches: list_('Branches'),
      sms: list_('SMs'), locations: list_('Locations'), cpFirms: list_('CP Firms'),
      reminderAt: setting_('Logout reminder time', '19:00'),
      lateAfter: setting_('Late after', '10:00'),
      weeklyOff: setting_('Weekly off', 'Monday'),
      transfers: sc.all ? table_('Branch Transfers').rows.slice(-100).reverse().map(function (o) {
        return { changedOn: o['Changed On'], username: o['Employee ID'], name: o['Employee Name'], from: o['From Branch'],
                 to: o['To Branch'], effective: o['Effective Date'], by: o['Changed By'] };
      }) : [],
      today: todayKey_(),
      appUrl: appUrl_(),
      pendingRequests: requests_().filter(function (r) {
        return r.status === 'Pending' && (sc.all || inScope_(sc, branchOf_(r.username)));
      }).length,
    };
  },

  saveUser: function (p) {
    const admin = auth_(p.token, 'manage'), sc = scopeOf_(admin), x = p.user || {};
    const first = String(x.firstName || '').trim().replace(/\s+/g, ' ');
    const last = String(x.lastName || '').trim().replace(/\s+/g, ' ');
    if (!first) throw new Error('Please enter the first name.');
    if (!last) throw new Error('Please enter the last name.');
    const name = first + ' ' + last;
    const role = role_(x.role);
    const active = x.active === 'no' ? 'no' : 'yes';
    // Only the main admin hands out admin and branch-manager logins.
    if (!sc.all && role !== 'caller') throw new Error('Only the main admin can create an admin or a branch manager.');
    // A branch manager runs the branches ticked for them; the main admin picks those branches.
    const allB = list_('Branches'), bset = {};
    allB.forEach(function (b) { bset[b.toLowerCase()] = b; });
    const manages = (role === 'branch' ? (x.branches || []) : []).map(function (b) {
      const hit = bset[String(b || '').trim().toLowerCase()];
      if (!hit) throw new Error('"' + b + '" is not one of your branches. Add it under Settings first.');
      return hit;
    });
    if (role === 'branch' && !manages.length) throw new Error('Please tick at least one branch for this manager.');
    if (!sc.all && x.branch && !inScope_(sc, x.branch)) throw new Error('You can only add people to your own branch.');
    // phone: 10-digit mobile number, saved as +91 9876543210
    let phone = String(x.phone || '').replace(/\D/g, '');
    if (phone.length === 12 && phone.indexOf('91') === 0) phone = phone.slice(2);
    if (phone.length === 11 && phone[0] === '0') phone = phone.slice(1);
    if (phone && !/^[6-9]\d{9}$/.test(phone)) throw new Error('Please enter a valid 10-digit mobile number.');
    if (!phone && role === 'caller') throw new Error('Please enter the phone number.');
    const digits = phone;
    if (phone) phone = '+91 ' + phone;

    const ids = idFields_(x);
    if (role === 'caller') {
      if (!x.joining) throw new Error('Please choose the joining date.');
      if (!ids['SM']) throw new Error('Please choose the SM name.');
      if (!ids['CP Firm']) throw new Error('Please choose the CP firm.');
      if (!ids['Location']) throw new Error('Please choose the location.');
    }
    if (x.isNew) {
      if (role === 'caller' && !x.branch) throw new Error('Please choose the branch.');
      if (digits && users_().some(function (u) { return u.phone.replace(/\D/g, '').slice(-10) === digits; }))
        throw new Error('This phone number is already added for another caller.');
      const username = makeUsername_(name, digits);
      const password = makePassword_();
      appendObj_('Employees', Object.assign({ 'Employee ID': username, 'First Name': first, 'Last Name': last, 'Full Name': name,
        'Phone': phone, 'Branch': role === 'branch' ? manages.join(', ') : (x.branch || ''), 'Joining Date': x.joining || '',
        'Role': roleLabel_(role),
        'Status': active === 'no' ? 'Inactive' : 'Active', 'Created On': now_('yyyy-MM-dd HH:mm'),
        'Password': password }, idFields_(x)));
      const out = API.adminData(p);
      out.credentials = { name: name, username: username, password: password, phone: phone, isNew: true };
      return out;
    }

    const existing = findUser_(x.username);
    if (!existing) throw new Error('User not found.');
    guardScope_(admin, sc, existing);
    if (existing.username === admin.username && (active === 'no' || role !== existing.role))
      throw new Error('You cannot deactivate or change the role of the account you are signed in with.');
    if (digits && users_().some(function (u) { return u.username !== existing.username && u.phone.replace(/\D/g, '').slice(-10) === digits; }))
      throw new Error('This phone number is already added for another caller.');
    updateObj_('Employees', existing.row, Object.assign({}, existing.raw, { 'First Name': first, 'Last Name': last,
      'Full Name': name, 'Phone': phone, 'Joining Date': x.joining || '', 'Role': roleLabel_(role),
      'Branch': role === 'branch' ? manages.join(', ') : (existing.role === 'branch' ? (x.branch || '') : existing.branch),
      'Status': active === 'no' ? 'Inactive' : 'Active' }, idFields_(x)));
    return API.adminData(p);
  },

  /* Add many callers in one go. Each row: { first, last, phone, branch, joining(yyyy-MM-dd) }.
     Bad rows are skipped and reported; a branch that does not exist yet is added to the Branches list. */
  bulkAddUsers: function (p) {
    const lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try {
      const admin = auth_(p.token, 'manage'), sc = scopeOf_(admin);
      const rows = (p.rows || []).slice(0, 300);
      if (!rows.length) throw new Error('There are no rows to add.');
      const taken = {}, phones = {};
      users_().forEach(function (u) {
        taken[u.username] = true;
        const d = u.phone.replace(/\D/g, '').slice(-10);
        if (d) phones[d] = u.name;
      });
      const branches = list_('Branches'), bmap = {};
      branches.forEach(function (b) { bmap[b.toLowerCase()] = b; });
      const head = headOf_('Employees'), stamp = now_('yyyy-MM-dd HH:mm');
      const out = [], added = [], skipped = [], newBranches = [];
      rows.forEach(function (r, i) {
        const no = r.no || (i + 1);
        const first = String(r.first || '').trim().replace(/\s+/g, ' ');
        const last = String(r.last || '').trim().replace(/\s+/g, ' ');
        const name = (first + ' ' + last).trim();
        const branchIn = String(r.branch || '').trim();
        const joining = String(r.joining || '').trim();
        let phone = String(r.phone || '').replace(/\D/g, '');
        if (phone.length === 12 && phone.indexOf('91') === 0) phone = phone.slice(2);
        if (phone.length === 11 && phone[0] === '0') phone = phone.slice(1);
        const bad = !first ? 'First name missing'
          : !last ? 'Last name missing'
          : !/^[6-9]\d{9}$/.test(phone) ? 'Phone is not a 10-digit mobile number'
          : !branchIn ? 'Branch missing'
          : !String(r.sm || '').trim() ? 'SM missing'
          : !String(r.cp || '').trim() ? 'CP firm missing'
          : !String(r.loc || '').trim() ? 'Location missing'
          : !joining ? 'Joining date missing'
          : !/^\d{4}-\d{2}-\d{2}$/.test(joining) ? 'Joining date not understood'
          : phones[phone] ? 'Phone already used by ' + phones[phone]
          : !inScope_(sc, branchIn) ? branchIn + ' is not your branch'
          : '';
        if (bad) { skipped.push({ no: no, name: name || ('Row ' + no), phone: phone, reason: bad }); return; }
        let branch = bmap[branchIn.toLowerCase()];
        if (!branch) { branch = branchIn; bmap[branch.toLowerCase()] = branch; newBranches.push(branch); }
        const username = makeUsername_(name, phone, taken);
        taken[username] = true;
        phones[phone] = name;
        const password = makePassword_();
        let extra = {};
        try { extra = idFields_(r); } catch (e) { extra = {}; }     // a bad optional value is left out, the caller is still added
        out.push(rowArr_(head, Object.assign({ 'Employee ID': username, 'First Name': first, 'Last Name': last, 'Full Name': name,
          'Phone': '+91 ' + phone, 'Branch': branch, 'Joining Date': joining, 'Role': 'Caller', 'Status': 'Active',
          'Created On': stamp, 'Password': password }, extra)));
        added.push({ no: no, name: name, username: username, password: password, phone: '+91 ' + phone,
                     branch: branch, joining: joining });
      });
      if (out.length) {
        const s = sheet_('Employees'), start = s.getLastRow() + 1;
        s.getRange(start, 1, out.length, head.length).setValues(out);
        head.forEach(function (h, i) {
          if (DATE_COLS.indexOf(h) >= 0) s.getRange(start, i + 1, out.length, 1).setNumberFormat('dd-mmm-yyyy');
        });
      }
      if (newBranches.length) replaceList_('Branches', branches.concat(newBranches));
      const res = API.adminData(p);
      res.bulk = { added: added, skipped: skipped, newBranches: newBranches };
      return res;
    } finally { lock.releaseLock(); }
  },

  /* Delete a caller. check:true only counts what would go, and deletes nothing. */
  deleteUser: function (p) {
    const lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try {
      const admin = auth_(p.token, 'manage'), sc = scopeOf_(admin);
      const u = findUser_(p.username);
      if (!u) throw new Error('This caller was not found. The list may already be updated.');
      guardScope_(admin, sc, u);
      if (u.username === admin.username) throw new Error('You cannot delete the admin account you are signed in with.');
      if (u.role === 'admin' && users_().filter(function (x) { return x.role === 'admin'; }).length < 2)
        throw new Error('This is the only admin account. Add another admin first.');
      const attRows = table_('Attendance').rows.filter(function (o) {
        return String(o['Employee ID'] || '').trim().toLowerCase() === u.username;
      }).map(function (o) { return o._row; });
      const reqRows = table_('Logout Requests').rows.filter(function (o) {
        return String(o['Employee ID'] || '').trim().toLowerCase() === u.username;
      }).map(function (o) { return o._row; });
      if (p.check) return { check: true, name: u.name, username: u.username, branch: u.branch,
                            attendance: attRows.length, requests: reqRows.length };
      const del = function (name, list) {
        const s = sheet_(name);
        list.sort(function (a, b) { return b - a; }).forEach(function (r) { s.deleteRow(r); });
      };
      if (p.withAttendance) del('Attendance', attRows);
      del('Logout Requests', reqRows);
      sheet_('Employees').deleteRow(u.row);
      const out = API.adminData(p);
      out.deleted = { name: u.name, username: u.username, attendance: p.withAttendance ? attRows.length : 0,
                      kept: p.withAttendance ? 0 : attRows.length };
      return out;
    } finally { lock.releaseLock(); }
  },

  /* Give a fresh password to every caller whose Password cell is still blank, and write it
     into the sheet. Their old password stops working, so the admin confirms the count first. */
  issuePasswords: function (p) {
    auth_(p.token, true);
    const head = headOf_('Employees');
    const col = head.indexOf('Password') + 1;
    if (col < 1) throw new Error('The Password column is missing. Run setup once, then try again.');
    const waiting = users_().filter(function (u) {
      return u.role !== 'admin' && u.active === 'yes' && !String(u.password || '').trim();
    });
    if (p.check) return { count: waiting.length };
    if (!waiting.length) throw new Error('Every active caller already has a password in the sheet.');
    const sh = sheet_('Employees'), issued = [];
    waiting.forEach(function (u) {
      const pw = makePassword_();
      sh.getRange(u.row, col).setValue(pw);
      issued.push({ name: u.name, username: u.username, password: pw, phone: u.phone, branch: u.branch, sm: u.sm });
    });
    SpreadsheetApp.flush();
    const out = API.adminData(p);
    out.issued = issued;
    return out;
  },

  resetPassword: function (p) {
    const admin = auth_(p.token, 'manage'), sc = scopeOf_(admin);
    const u = findUser_(p.username);
    if (!u) throw new Error('User not found.');
    guardScope_(admin, sc, u);
    const password = makePassword_();
    updateObj_('Employees', u.row, Object.assign({}, u.raw, { 'Password': password }));
    const out = API.adminData(p);
    out.credentials = { name: u.name, username: u.username, password: password, phone: u.phone, isNew: false };
    return out;
  },

  /* Give one person a password you choose, so you can read it out or send it on WhatsApp.
     Only the main admin does this; a branch manager uses Reset password instead. */
  /* The signed-in admin or branch manager edits their own name, phone (optional) and password. */
  saveProfile: function (p) {
    const me = auth_(p.token, 'manage');
    const first = String(p.first || '').trim(), last = String(p.last || '').trim();
    if (!first) throw new Error('Please enter your first name.');
    if (first.length > 40 || last.length > 40) throw new Error('Name is too long.');
    const phone = String(p.phone || '').replace(/\D/g, '').replace(/^91(?=\d{10}$)/, '');
    if (phone && phone.length !== 10) throw new Error('Phone number should be 10 digits. Leave it blank if you do not want to add it.');
    const upd = { 'First Name': first, 'Last Name': last, 'Full Name': [first, last].filter(String).join(' '),
                  'Phone': phone };
    const email = String(p.email || '').trim().toLowerCase();
    if (email && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Please enter a valid email address, or leave it blank.');
    PropertiesService.getScriptProperties().setProperty('EMAIL_' + String(me.username).toLowerCase(), email);
    const npw = String(p.newPassword || '').trim();
    if (npw) {
      if (String(me.password) !== String(p.currentPassword || '').trim()) throw new Error('Current password is not correct.');
      if (npw.length < 4) throw new Error('A password needs at least 4 characters.');
      if (npw.length > 24) throw new Error('A password can be at most 24 characters.');
      if (/\s/.test(npw)) throw new Error('A password cannot have spaces in it.');
      upd['Password'] = npw;
    }
    updateObj_('Employees', me.row, Object.assign({}, me.raw, upd));
    const out = API.adminData(p);
    out.me = Object.assign(publicUser_(findUser_(me.username)), { email: emailOf_(me.username) });
    return out;
  },

  setPassword: function (p) {
    auth_(p.token, true);
    const u = findUser_(p.username);
    if (!u) throw new Error('User not found.');
    const pw = String(p.password || '').trim();
    if (pw.length < 4) throw new Error('A password needs at least 4 characters.');
    if (pw.length > 24) throw new Error('A password can be at most 24 characters.');
    if (/\s/.test(pw)) throw new Error('A password cannot have spaces in it.');
    updateObj_('Employees', u.row, Object.assign({}, u.raw, { 'Password': pw }));
    const out = API.adminData(p);
    out.credentials = { name: u.name, username: u.username, password: pw, phone: u.phone, isNew: false };
    return out;
  },

  transfer: function (p) {
    const admin = auth_(p.token, true);
    const u = findUser_(p.username);
    if (!u) throw new Error('User not found.');
    const to = String(p.branch || '').trim();
    if (!to) throw new Error('Please choose the new branch.');
    if (to === u.branch) throw new Error(u.name + ' is already in ' + to + '.');
    updateObj_('Employees', u.row, Object.assign({}, u.raw, { 'Branch': to }));
    appendObj_('Branch Transfers', { 'Changed On': now_('yyyy-MM-dd HH:mm'), 'Employee ID': u.username, 'Employee Name': u.name,
      'From Branch': u.branch, 'To Branch': to, 'Effective Date': p.effective || todayKey_(), 'Changed By': admin.name });
    return API.adminData(p);
  },

  saveLists: function (p) {
    auth_(p.token, true);
    const clean = function (a) {
      const seen = {};
      return (a || []).map(function (s) { return String(s).trim(); })
        .filter(function (s) { if (!s || seen[s.toLowerCase()]) return false; seen[s.toLowerCase()] = 1; return true; });
    };
    const b = clean(p.branches), s = clean(p.sms), l = clean(p.locations), c = clean(p.cpFirms);
    if (!b.length || !s.length || !l.length || !c.length)
      throw new Error('Branches, SMs, Locations and CP firms each need at least one entry.');
    if (!/^\d{1,2}:\d{2}$/.test(p.reminderAt || '')) throw new Error('Reminder time must look like 19:00');
    if (!/^\d{1,2}:\d{2}$/.test(p.lateAfter || '')) throw new Error('Late-after time must look like 10:00');
    if (p.weeklyOff !== 'None' && DAYS_.indexOf(p.weeklyOff) < 0) throw new Error('Please choose the weekly off day.');
    replaceList_('Branches', b); replaceList_('SMs', s); replaceList_('Locations', l); replaceList_('CP Firms', c);
    setSetting_('Logout reminder time', p.reminderAt);
    setSetting_('Late after', p.lateAfter);
    setSetting_('Weekly off', p.weeklyOff);
    return API.adminData(p);
  },

  /* Period report: branch summary + every employee's attendance & calls between two dates */
  periodReport: function (p) {
    const me = auth_(p.token, 'manage'), sc = scopeOf_(me);
    const today = todayKey_(), re = /^\d{4}-\d{2}-\d{2}$/;
    let from = p.from, to = p.to;
    if (!re.test(from || '') || !re.test(to || '')) throw new Error('Please choose From and To dates.');
    if (to > today) to = today;
    if (from > to) throw new Error('From date must be before To date.');
    if ((new Date(to) - new Date(from)) / 864e5 > 92) throw new Error('Please choose at most 3 months at a time.');
    const lateAfter = setting_('Late after', '10:00'), lp = lateAfter.split(':'), lateMin = Number(lp[0]) * 60 + Number(lp[1]);
    const weeklyOff = setting_('Weekly off', 'Monday'), offDay = DAYS_.indexOf(weeklyOff);
    const days = []; for (let d = from; d <= to; d = addDays_(d, 1)) days.push(d);
    const track = normDate_(setting_('Tracking start date', ''));

    const by = {};
    attendance_().forEach(function (a) {
      if (a.date < from || a.date > to) return;
      const u = (by[a.username] = by[a.username] || {});
      (u[a.date] = u[a.date] || {})[a.type] = a;
    });

    const employees = users_().filter(function (u) {
      return u.role === 'caller' && (u.active === 'yes' || by[u.username]) && inScope_(sc, u.branch);
    }).map(function (u) {
      const mine = by[u.username] || {};
      const start = u.joining && u.joining > from ? u.joining : from;
      const e = { username: u.username, name: u.name, phone: u.phone, branch: u.branch, joining: u.joining, active: u.active,
                  present: 0, absent: 0, late: 0, missed: 0, offWorked: 0, total: 0, connect: 0, lead: 0, visits: 0, booking: 0, daily: [] };
      let loginSum = 0, workMins = 0, workN = 0;
      days.forEach(function (d) {
        if (d < start) return;
        const li = (mine[d] || {}).login, lo = (mine[d] || {}).logout, isOff = offDay >= 0 && dow_(d) === offDay;
        const row = { date: d, day: DAYS_[dow_(d)].slice(0, 3), login: li ? li.time : '', logout: lo ? lo.time : '',
                      sm: li ? li.sm : '', hours: '', total: '', connect: '', lead: '', visits: '', booking: '', status: '' };
        if (li) {
          e.present++; if (isOff) e.offWorked++;
          const lm = parse12_(li.time), isLate = lm !== null && lm > lateMin;
          if (lm !== null) loginSum += lm;
          if (isLate) e.late++;
          if (lo) {
            const om = parse12_(lo.time);
            if (lm !== null && om !== null && om > lm) { workMins += om - lm; workN++; row.hours = Math.floor((om - lm) / 60) + 'h ' + ((om - lm) % 60) + 'm'; }
            row.total = lo.total; row.connect = lo.connect; row.lead = lo.lead; row.visits = lo.visitToday; row.booking = lo.booking || '';
            e.total += num_(lo.total); e.connect += num_(lo.connect); e.lead += num_(lo.lead); e.visits += num_(lo.visitToday); e.booking += num_(lo.booking);
            row.status = isLate ? 'Late' : 'Present';
          } else if (d < today || li.status === 'Logout missed') { e.missed++; row.status = 'Logout missed'; }
          else row.status = 'Working';
        } else if (isOff) row.status = 'Weekly off';
        else if (d === today) row.status = 'Not logged in';
        else if (track && d < track) row.status = 'Before start';   // before the website was used: not absent
        else { e.absent++; row.status = 'Absent'; }
        e.daily.push(row);
      });
      e.daily.reverse();
      e.attPct = e.present + e.absent ? Math.round(e.present * 100 / (e.present + e.absent)) : null;
      e.connectPct = e.total ? Math.round(e.connect * 100 / e.total) : null;
      e.avgLogin = e.present ? fmt12_(Math.round(loginSum / e.present)) : '';
      e.avgHours = workN ? Math.floor(workMins / workN / 60) + 'h ' + Math.round(workMins / workN % 60) + 'm' : '';
      return e;
    });

    const names = list_('Branches');
    employees.forEach(function (e) { if (e.branch && names.indexOf(e.branch) < 0) names.push(e.branch); });
    const branches = names.map(function (b) {
      const es = employees.filter(function (e) { return e.branch === b; });
      const sum = function (k) { return es.reduce(function (t, e) { return t + e[k]; }, 0); };
      const pr = sum('present'), ab = sum('absent'), tot = sum('total'), con = sum('connect');
      return { branch: b, callers: es.filter(function (e) { return e.active === 'yes'; }).length,
               present: pr, absent: ab, late: sum('late'), missed: sum('missed'),
               attPct: pr + ab ? Math.round(pr * 100 / (pr + ab)) : null,
               total: tot, connect: con, connectPct: tot ? Math.round(con * 100 / tot) : null, lead: sum('lead'), visits: sum('visits'), booking: sum('booking') };
    });
    return { from: from, to: to, today: today, lateAfter: lateAfter, weeklyOff: weeklyOff, branches: branches, employees: employees };
  },

  /* Month-to-date count in the head office format: a branch-wise summary, then one table per
     branch with every telecaller. A branch manager gets only their own branches. */
  mtdReport: function (p) {
    const me = auth_(p.token, 'manage'), sc = scopeOf_(me);
    const today = todayKey_();
    const month = /^\d{4}-\d{2}$/.test(p.month || '') ? p.month : today.slice(0, 7);
    const from = month + '-01';
    if (from > today) throw new Error('That month has not started yet.');
    let to = addDays_(month.slice(0, 4) + '-' + ('0' + (Number(month.slice(5)) % 12 + 1)).slice(-2) + '-01', -1);
    if (Number(month.slice(5)) === 12) to = month.slice(0, 4) + '-12-31';
    if (to > today) to = today;

    const by = {};
    attendance_().forEach(function (a) {
      if (a.date < from || a.date > to) return;
      const u = (by[a.username] = by[a.username] || { days: {}, sm: '', smDate: '' });
      if (a.type === 'login') {
        u.days[a.date] = true;
        if (a.sm && a.date >= u.smDate) { u.sm = a.sm; u.smDate = a.date; }
      } else {
        ['total', 'connect', 'lead', 'visitTom', 'wtd', 'visitToday', 'booking'].forEach(function (k) {
          u[k] = (u[k] || 0) + num_(a[k]);
        });
      }
    });
    const rows = users_().filter(function (u) {
      return u.role === 'caller' && (u.active === 'yes' || by[u.username]) && inScope_(sc, u.branch);
    }).map(function (u) {
      const m = by[u.username] || { days: {} };
      return { name: u.name, username: u.username, branch: u.branch, sm: u.sm || m.sm || '',
               status: u.active === 'yes' ? 'Active' : 'Inactive', days: Object.keys(m.days).length,
               total: m.total || 0, connect: m.connect || 0, leads: m.lead || 0, svct: m.visitTom || 0,
               ftdvc: m.wtd || 0, visits: m.visitToday || 0, bookings: m.booking || 0 };
    });
    const names = (sc.all ? list_('Branches') : sc.branches).slice();
    rows.forEach(function (r) { if (r.branch && names.indexOf(r.branch) < 0) names.push(r.branch); });
    names.sort(function (a, b) { return a.toLowerCase() < b.toLowerCase() ? -1 : 1; });
    const branches = names.map(function (b) {
      const list = rows.filter(function (r) { return r.branch === b; })
        .sort(function (x, y) { return (x.sm || '~').localeCompare(y.sm || '~') || x.name.localeCompare(y.name); });
      return { branch: b, rows: list };
    }).filter(function (b) { return b.rows.length; });
    return { month: month, from: from, to: to, isOwner: sc.all, branches: branches };
  },

  report: function (p) {
    const me = auth_(p.token, 'manage'), sc = scopeOf_(me);
    const date = p.date || todayKey_();
    const all = attendance_();
    const att = all.filter(function (a) { return a.date === date; });
    const callers = users_().filter(function (u) {
      return u.role === 'caller' && u.active === 'yes' && inScope_(sc, u.branch);
    });
    // the day before, for the "vs yesterday" figures on the Today cards
    const dp = date.split('-'), y = new Date(Number(dp[0]), Number(dp[1]) - 1, Number(dp[2]) - 1);
    const yKey = y.getFullYear() + '-' + ('0' + (y.getMonth() + 1)).slice(-2) + '-' + ('0' + y.getDate()).slice(-2);
    const mine = {}; callers.forEach(function (u) { mine[u.username] = 1; });
    const yAtt = all.filter(function (a) { return a.date === yKey && mine[a.username]; });
    const yIn = yAtt.filter(function (a) { return a.type === 'login'; }).length, yOut = yAtt.filter(function (a) { return a.type === 'logout'; }).length;
    return {
      prev: { date: yKey, login: yIn, logout: yOut, pending: Math.max(0, yIn - yOut), notIn: Math.max(0, callers.length - yIn) },
      date: date,
      isToday: date === todayKey_(),
      isOff: DAYS_.indexOf(setting_('Weekly off', 'Monday')) === dow_(date),
      reminderAt: setting_('Logout reminder time', '19:00'),
      serverMinutes: nowMinutes_(),
      rows: callers.map(function (u) {
        const li = att.filter(function (a) { return a.username === u.username && a.type === 'login'; })[0];
        const lo = att.filter(function (a) { return a.username === u.username && a.type === 'logout'; })[0];
        return { name: u.name, username: u.username, branch: li ? li.branch : u.branch,
                 login: li ? li.time : '', logout: lo ? lo.time : '', sm: li ? li.sm : '',
                 total: lo ? lo.total : '', connect: lo ? lo.connect : '', booking: lo ? (lo.booking || '') : '',
                 missed: !!(li && !lo && li.status === 'Logout missed') };
      }),
    };
  }
};

