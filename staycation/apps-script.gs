// New Year stay list: saves stars and emails new finds automatically.
// One-time setup (about 2 minutes):
// 1. script.google.com > New project > paste this whole file > Save.
// 2. Run setup() once and allow the permissions it asks for. The first email goes out then.
// 3. Deploy > New deployment > Web app, Execute as: Me, Who has access: Anyone > Deploy.
//    Send the /exec link to Claude so stars save for both of you.
// After that it checks the list every 3 hours and emails only stays it has never sent before.
var TO = 'samedge0995@gmail.com';
var CC = 'vskarthik1993@gmail.com';
// Already emailed by hand on 21 Dec 2026 ("Wake up to THIS on Jan 1st?"), so never sent again.
var ALREADY_SENT = ['ab_kutir', 'ab_amber', 'bk_greengate', 'ab_cabin5', 'dt_container_pool'];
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
function esc_(t) { return String(t == null ? '' : t).replace(/[&<>"]/g, function (m) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[m]; }); }
function rs_(n) { return n ? '₹' + Number(n).toLocaleString('en-IN') : 'Price on request'; }
function teaser_(s) {
  var t = String(s.hook || s.name).replace(/\.$/, '');
  if (t.length > 52) t = t.slice(0, t.lastIndexOf(' ', 50)) + '…';
  return t + (s.price ? ', ' + rs_(s.price) : '');
}
function card_(s) {
  var img = s.photos && s.photos.length ? '<a href="' + LIST + '#' + s.id + '"><img src="' + esc_(s.photos[0]) + '" width="560" style="width:100%;max-width:560px;border-radius:14px;display:block" alt=""></a>' : '';
  return '<div style="margin:0 0 28px">' + img +
    '<p style="font-size:18px;font-weight:700;line-height:1.35;margin:12px 0 6px;color:#123b4a">' + esc_(s.hook || s.name) + '</p>' +
    '<p style="font-size:15px;margin:0 0 12px;color:#333"><b>' + rs_(s.price) + '</b> for New Year\'s Eve' +
    (s.available === true ? ' &middot; <span style="color:#2e7d4f;font-weight:600">still open for the 31st</span>' : '') +
    ' &middot; ' + esc_(s.lake) + ' lake</p>' +
    '<a href="' + LIST + '#' + s.id + '" style="display:inline-block;background:#1f6f8b;color:#fff;text-decoration:none;padding:11px 20px;border-radius:10px;font-weight:600">See the view</a></div>';
}
function checkNew() {
  var d = JSON.parse(UrlFetchApp.fetch(LIST + 'stays.json?t=' + Date.now()).getContentText());
  var sent = tab_('sent', ['id', 'name', 'sent_at']);
  if (sent.getLastRow() <= 1) ALREADY_SENT.forEach(function (id) { sent.appendRow([id, 'sent by hand', new Date('2026-12-21T19:21:37Z')]); });
  var done = sent.getRange(1, 1, Math.max(sent.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  var fresh = d.stays.filter(function (s) { return s.available === true && done.indexOf(s.id) < 0; });
  if (!fresh.length) return;
  var first = done.length <= 1;
  var show = fresh.slice(0, first ? 5 : 6);
  var lead = show[0];
  var subject = first
    ? '🌊 Our New Year view: ' + d.stays.length + ' lake stays, picked by the view'
    : '🌊 ' + teaser_(lead) + (fresh.length > 1 ? ' (+' + (fresh.length - 1) + ' more)' : '');
  var intro = first
    ? 'I hunted for New Year\'s Eve stays where the lake is right outside the window. Here are the best views:'
    : 'Just found ' + (fresh.length === 1 ? 'a new one' : fresh.length + ' new ones') + ' for the 31st:';
  var html = '<div style="font-family:-apple-system,Segoe UI,Roboto,sans-serif;max-width:560px;margin:auto;color:#1d2428">' +
    '<p style="font-size:16px;margin:0 0 18px">' + intro + '</p>' + show.map(card_).join('') +
    (fresh.length > show.length ? '<p style="font-size:15px">+ ' + (fresh.length - show.length) + ' more on the list.</p>' : '') +
    '<p style="font-size:15px;margin:8px 0 0"><a href="' + LIST + '" style="color:#1f6f8b;font-weight:600">Open the full list</a> and star your favourites.</p></div>';
  var text = intro + '\n\n' + show.map(function (s) { return (s.hook || s.name) + '\n' + rs_(s.price) + '\n' + LIST + '#' + s.id; }).join('\n\n') + '\n\nFull list: ' + LIST;
  MailApp.sendEmail({ to: TO, cc: CC, subject: subject, body: text, htmlBody: html });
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
