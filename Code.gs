// Graduation cake: keeps track of who took each slice.
// Paste into the Google Sheet: Extensions > Apps Script, replace everything, Save,
// then Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).
// To bake a new cake, delete the rows under the header in the "Slices" tab.

const SHEET = 'Slices';
const SLICES = 10;

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(['Slice', 'Name', 'Taken at']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function read_() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  return rows
    .filter(r => r[0] !== '' && r[1] !== '')
    .map(r => ({
      i: Number(r[0]) - 1,
      name: String(r[1]),
      at: r[2] instanceof Date ? r[2].getTime() : Number(r[2]) || 0
    }));
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return out_({ ok: true, slices: read_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    let body;
    try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); }
    catch (err) { return out_({ ok: false, error: 'bad' }); }
    if (body.action !== 'take') return out_({ ok: false, error: 'unknown' });

    const i = Number(body.i);
    let name = String(body.name || '').replace(/\s+/g, ' ').trim().slice(0, 40);
    if (!Number.isInteger(i) || i < 0 || i >= SLICES || !name) {
      return out_({ ok: false, error: 'bad' });
    }
    if (/^[=+\-@]/.test(name)) name = "'" + name; // never run as a formula

    const current = read_();
    if (current.some(s => s.i === i)) return out_({ ok: false, error: 'taken', slices: current });

    sheet_().appendRow([i + 1, name, new Date()]);
    return out_({ ok: true, slices: read_() });
  } finally {
    lock.releaseLock();
  }
}
