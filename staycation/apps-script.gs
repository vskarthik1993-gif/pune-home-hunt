// New Year stay list: saves stars and emails new finds automatically.
// One-time setup (about 2 minutes):
// 1. script.google.com > New project > paste this file.
// 2. Put Samantha's email (and yours) in TO below. Save.
// 3. Run setup() once and allow the permissions it asks for.
// 4. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone > Deploy.
//    Send the /exec link to Claude so the page saves stars for both of you.
// After that it checks the list every 3 hours and emails only stays it has never sent before.
var TO = 'SAMANTHA_EMAIL, YOUR_EMAIL';
var LIST = 'https://vskarthik1993-gif.github.io/pune-home-hunt/staycation/';

function book_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID'), ss;
  if (id) ss = SpreadsheetApp.openById(id);
  else { ss = SpreadsheetApp.create('New Year stays - stars and sent'); p.setProperty('SHEET_ID', ss.getId()); }
  return ss;
}
function tab_(name, head) {
  var ss = book_(), sh = ss.getSheetByName(name) || ss.insertSheet(name);
  if (sh.getLastRow() === 0) sh.appendRow(head);
  return sh;
}
function setup() {
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkNew').timeBased().everyHours(3).create();
  checkNew();
}
function checkNew() {
  if (TO.indexOf('@') < 0) return;
  var d = JSON.parse(UrlFetchApp.fetch(LIST + 'stays.json?t=' + Date.now()).getContentText());
  var sent = tab_('sent', ['id', 'name', 'sent_at']);
  var done = sent.getRange(1, 1, Math.max(sent.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  var fresh = d.stays.filter(function (s) { return done.indexOf(s.id) < 0; });
  if (!fresh.length) return;
  var first = done.length <= 1;
  var lines = fresh.slice(0, 12).map(function (s, i) {
    return (i + 1) + '. ' + s.name + ' (' + s.area + ') - ' + (s.price ? 'Rs ' + s.price.toLocaleString('en-IN') : 'price to check') +
      (s.available === true ? ', open for 31 Dec' : '') + '\n   ' + s.url;
  });
  var subject = first ? 'Our New Year lake-view stays, ranked by view' : fresh.length + ' new lake-view stay' + (fresh.length > 1 ? 's' : '') + ' for New Year';
  var body = (first ? 'Here is the list, best view first:\n\n' : 'Found ' + fresh.length + ' more since the last email:\n\n') +
    lines.join('\n\n') + '\n\nFull list with photos and stars: ' + LIST;
  MailApp.sendEmail(TO, subject, body);
  var now = new Date();
  fresh.forEach(function (s) { sent.appendRow([s.id, s.name, now]); });
}
function doGet() {
  var rows = tab_('stars', ['id', 'starred', 'stay', 'price', 'link', 'updated']).getDataRange().getValues().slice(1);
  var ids = rows.filter(function (r) { return r[1] === true || r[1] === 'TRUE'; }).map(function (r) { return String(r[0]); });
  return ContentService.createTextOutput(JSON.stringify({ ids: ids })).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  var d = JSON.parse(e.postData.contents), sh = tab_('stars', ['id', 'starred', 'stay', 'price', 'link', 'updated']);
  if (!/^[a-z0-9_]{3,40}$/i.test(String(d.id))) return ContentService.createTextOutput('bad id');
  var ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  var row = [String(d.id), !!d.starred, String(d.home || '').slice(0, 200), Number(d.rent) || '', String(d.url || '').slice(0, 300), new Date()];
  var i = ids.indexOf(String(d.id));
  if (i > 0) sh.getRange(i + 1, 1, 1, 6).setValues([row]); else sh.appendRow(row);
  return ContentService.createTextOutput('ok');
}
