// Bound to the "Wishlist bought marks" Google Sheet. Deploy as a web app:
// Execute as: Me, Who has access: Anyone.
function sheet_() { return SpreadsheetApp.getActiveSpreadsheet().getSheets()[0]; }

function doGet(e) {
  var rows = sheet_().getDataRange().getValues(), out = {};
  for (var i = 1; i < rows.length; i++) if (rows[i][0] && rows[i][1] === true) out[rows[i][0]] = true;
  return ContentService.createTextOutput(JSON.stringify({ bought: out })).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var d = JSON.parse(e.postData.contents), id = String(d.id || "").slice(0, 60);
    if (!id) return ContentService.createTextOutput("{}");
    var sh = sheet_(), rows = sh.getDataRange().getValues(), row = -1;
    for (var i = 1; i < rows.length; i++) if (rows[i][0] === id) { row = i + 1; break; }
    var vals = [[id, d.bought === true, new Date()]];
    if (row > 0) sh.getRange(row, 1, 1, 3).setValues(vals); else sh.appendRow(vals[0]);
  } finally { lock.releaseLock(); }
  return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
}
