// Paste into Extensions > Apps Script of a Google Sheet, then Deploy > New deployment > Web app
// Execute as: Me | Who has access: Anyone. Copy the web-app URL into CFG.registry in index.html.
function sheet_() {
  var ss = SpreadsheetApp.getActive();
  return ss.getSheetByName('certs') || ss.insertSheet('certs');
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doPost(e) {
  var p = JSON.parse(e.postData.contents), s = sheet_();
  var ids = s.getLastRow() ? s.getRange(1, 1, s.getLastRow(), 1).getValues().flat() : [];
  if (ids.indexOf(p.id) < 0) s.appendRow([p.id, p.name, p.topic, p.level, p.score, p.date, new Date()]);
  return out_({ ok: true });
}
function doGet(e) {
  var id = e.parameter.id, s = sheet_();
  if (!id || !s.getLastRow()) return out_({ found: false });
  var rows = s.getRange(1, 1, s.getLastRow(), 6).getValues();
  for (var i = 0; i < rows.length; i++) {
    if (rows[i][0] === id) {
      var d = rows[i][5];
      return out_({ found: true, name: rows[i][1], topic: rows[i][2], level: rows[i][3], score: rows[i][4],
        date: d instanceof Date ? Utilities.formatDate(d, 'UTC', 'yyyy-MM-dd') : d });
    }
  }
  return out_({ found: false });
}
