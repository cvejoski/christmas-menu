// Christmas menu vote: storage for the voting page.
// Paste this whole file into Extensions > Apps Script of a new Google Sheet,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).

const NAMES = ['Boris', 'Mimoza', 'Valentina', 'Kostadin'];
const TAB = 'Votes';

function tab_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TAB);
  if (!sh) {
    sh = ss.insertSheet(TAB);
    sh.appendRow(['type', 'who / item', 'data', 'updated', 'picks (readable)']);
  }
  return sh;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// The page reads all votes and shopping-list ticks.
function doGet() {
  const rows = tab_().getDataRange().getValues();
  const out = { votes: {}, ticks: {} };
  rows.forEach(r => {
    if (r[0] === 'vote') {
      try { out.votes[r[1]] = { picks: JSON.parse(r[2] || '{}'), at: r[3] }; } catch (e) {}
    }
    if (r[0] === 'tick') out.ticks[r[1]] = r[2] === true || r[2] === 'true';
  });
  return json_(out);
}

// The page saves one person's vote, or one shopping-list tick.
function doPost(e) {
  const d = JSON.parse(e.postData.contents);
  let key, val, readable = '';
  if (d.type === 'vote') {
    if (NAMES.indexOf(d.name) < 0) return json_({ ok: false, error: 'unknown name' });
    key = d.name;
    val = JSON.stringify(d.picks || {}).slice(0, 2000);
    readable = String(d.summary || '').slice(0, 1000);
  } else if (d.type === 'tick') {
    key = String(d.key || '').slice(0, 40);
    val = d.done === true;
  } else {
    return json_({ ok: false, error: 'unknown type' });
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = tab_();
    const rows = sh.getDataRange().getValues();
    const row = [d.type, key, val, new Date(), readable];
    const i = rows.findIndex(r => r[0] === d.type && r[1] === key);
    if (i >= 0) sh.getRange(i + 1, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}
