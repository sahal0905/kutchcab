// KutchCab leads: receives posts from kutchcab.com and writes them to this sheet.
// Tabs: Leads, Partial Leads, WhatsApp & Call Clicks (created automatically).
var SHEET_ID = '1Ux7PMEHzYwH9Q84wp_pBlDkIBIPplBHJ4HjjMepcSaQ'; // KutchCab Leads
var TABS = { leads: 'Leads', partial: 'Partial Leads', clicks: 'WhatsApp & Call Clicks' };
var FIRST = ['Time (IST)', 'Status'];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var p = (e && e.parameter) || {};
    var tab = TABS[p.sheet] || 'Other';
    delete p.sheet;
    var ss = SpreadsheetApp.openById(SHEET_ID);
    var sh = ss.getSheetByName(tab) || ss.insertSheet(tab);
    var keys = Object.keys(p);
    var head = sh.getLastRow() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0] : [];
    if (!head.length) {
      head = FIRST.concat(keys);
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    } else {
      keys.forEach(function (k) {
        if (head.indexOf(k) < 0) { head.push(k); sh.getRange(1, head.length).setValue(k).setFontWeight('bold'); }
      });
    }
    var now = Utilities.formatDate(new Date(), 'Asia/Kolkata', 'yyyy-MM-dd HH:mm:ss');
    var status = tab === 'Leads' ? 'New' : (tab === 'Partial Leads' ? 'Call back' : '');
    var row = head.map(function (h) {
      if (h === 'Time (IST)') return now;
      if (h === 'Status') return status;
      var v = p[h] == null ? '' : String(p[h]);
      return /^[=+\-@]/.test(v) ? "'" + v : v; // stop formula injection
    });
    sh.appendRow(row);
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return ContentService.createTextOutput('KutchCab leads endpoint is running');
}
