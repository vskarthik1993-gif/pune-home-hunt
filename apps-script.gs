// Saves the stars from the Pune home hunt page into a Google Sheet.
// Setup (one time): script.google.com > New project > paste this > Deploy > New deployment >
// Web app, Execute as: Me, Who has access: Anyone > Deploy. Send the /exec link to Claude.
function sheet_() {
  var p = PropertiesService.getScriptProperties(), id = p.getProperty('SHEET_ID'), ss;
  if (id) { ss = SpreadsheetApp.openById(id); }
  else { ss = SpreadsheetApp.create('Pune home hunt - stars'); p.setProperty('SHEET_ID', ss.getId()); }
  var sh = ss.getSheetByName('stars') || ss.insertSheet('stars');
  if (sh.getLastRow() === 0) sh.appendRow(['id', 'starred', 'home', 'rent', 'listing', 'updated']);
  return sh;
}
function doGet() {
  var rows = sheet_().getDataRange().getValues().slice(1);
  var ids = rows.filter(function (r) { return r[1] === true || r[1] === 'TRUE'; }).map(function (r) { return String(r[0]); });
  return ContentService.createTextOutput(JSON.stringify({ ids: ids, rows: rows.length })).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  var d = JSON.parse(e.postData.contents), sh = sheet_();
  if (!/^[a-z0-9_]{3,40}$/i.test(String(d.id))) return ContentService.createTextOutput('bad id');
  var ids = sh.getRange(1, 1, Math.max(sh.getLastRow(), 1), 1).getValues().map(function (r) { return String(r[0]); });
  var row = [String(d.id), !!d.starred, String(d.home || '').slice(0, 200), Number(d.rent) || '', String(d.url || '').slice(0, 300), new Date()];
  var i = ids.indexOf(String(d.id));
  if (i > 0) sh.getRange(i + 1, 1, 1, 6).setValues([row]); else sh.appendRow(row);
  return ContentService.createTextOutput('ok');
}
