// KutchCab leads: receives posts from kutchcab.com and writes them to this sheet.
// Tabs: Leads, Partial Leads, WhatsApp & Call Clicks (created automatically).
var SHEET_ID = '1Ux7PMEHzYwH9Q84wp_pBlDkIBIPplBHJ4HjjMepcSaQ'; // KutchCab Leads
var TABS = { leads: 'Leads', partial: 'Partial Leads', clicks: 'WhatsApp & Call Clicks' };
var FIRST = ['Time (IST)', 'Status'];
var ALERT_TO = 'sahalkhatri09@gmail.com,karanmehta3902@gmail.com'; // new lead emails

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
    if (tab === 'Leads') { clearPartial(ss, p.phone); alertLead(p, now, ss.getUrl()); }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

// A full lead replaces its partial row: delete Partial Leads rows with the same phone.
function clearPartial(ss, phone) {
  var sh = ss.getSheetByName(TABS.partial);
  if (!sh || !phone || sh.getLastRow() < 2) return;
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var c = head.indexOf('phone');
  if (c < 0) return;
  var vals = sh.getRange(2, c + 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = vals.length - 1; i >= 0; i--) {
    if (String(vals[i][0]).replace(/\D/g, '') === String(phone).replace(/\D/g, '')) sh.deleteRow(i + 2);
  }
}

function alertLead(p, now, url) {
  try {
    var lines = [
      'Name: ' + (p.name || ''),
      'Phone: +91 ' + (p.phone || '') + '   (WhatsApp: https://wa.me/91' + (p.phone || '') + ')',
      'Trip: ' + (p.type || '') + ', ' + (p.days || '') + ' days, ' + (p.pax || '') + ' travellers',
      'Car: ' + (p.car || ''),
      'Pickup: ' + (p.pickup || '') + '   Start: ' + (p.date || ''),
      'Places: ' + (p.places || ''),
      p.custom ? 'Note: ' + p.custom : '',
      '',
      'Source: ' + (p.utm_source || (p.gclid ? 'Google Ads' : 'direct')) + (p.utm_term ? ', keyword: ' + p.utm_term : ''),
      'Received: ' + now + ' IST',
      '',
      'All leads: ' + url
    ].filter(function (l, i) { return l !== '' || i > 6; });
    MailApp.sendEmail({
      to: ALERT_TO,
      subject: 'New KutchCab lead: ' + (p.name || '') + ', ' + (p.pax || '') + ' pax, ' + (p.date || ''),
      body: lines.join('\n'),
      name: 'KutchCab Leads'
    });
  } catch (err) { console.error(err); }
}

function doGet() {
  return ContentService.createTextOutput('KutchCab leads endpoint is running');
}
