// Christmas menu vote: storage for the voting page, kept in a Google Sheet.
// Lives inside the votes sheet (Extensions > Apps Script) and can only access that sheet.
// Deployed as a web app (Execute as: Me, Who has access: Anyone).
/** @OnlyCurrentDoc */
var NAMES = ['Boris', 'Mimoza', 'Valentina', 'Kostadin'];
var TAB = 'Votes';
function tab_() {
var ss = SpreadsheetApp.getActiveSpreadsheet();
var sh = ss.getSheetByName(TAB);
if (!sh) { sh = ss.insertSheet(TAB); sh.appendRow(['type', 'who / item', 'data', 'updated', 'picks (readable)']); }
return sh;
}
function json_(o) {
return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
var rows = tab_().getDataRange().getValues();
var out = { votes: {}, ticks: {} };
for (var i = 0; i < rows.length; i++) {
var r = rows[i];
if (r[0] === 'vote') { try { out.votes[r[1]] = { picks: JSON.parse(r[2] || '{}'), at: r[3] }; } catch (e) {} }
if (r[0] === 'tick') out.ticks[r[1]] = r[2] === true || r[2] === 'true';
}
return json_(out);
}
function doPost(e) {
var d = JSON.parse(e.postData.contents);
var key, val, readable = '';
if (d.type === 'vote') {
if (NAMES.indexOf(d.name) < 0) return json_({ ok: false, error: 'unknown name' });
key = d.name; val = JSON.stringify(d.picks || {}).slice(0, 2000); readable = String(d.summary || '').slice(0, 1000);
} else if (d.type === 'tick') {
key = String(d.key || '').slice(0, 40); val = d.done === true;
} else return json_({ ok: false, error: 'unknown type' });
var lock = LockService.getScriptLock();
lock.waitLock(10000);
try {
var sh = tab_();
var rows = sh.getDataRange().getValues();
var row = [d.type, key, val, new Date(), readable];
var found = -1;
for (var i = 0; i < rows.length; i++) if (rows[i][0] === d.type && rows[i][1] === key) found = i;
if (found >= 0) sh.getRange(found + 1, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
} finally { lock.releaseLock(); }
return json_({ ok: true });
}
