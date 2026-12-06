// Penny Watch 2026 tier vote - Google Apps Script web app
// Sheet "votes": voter | updated | t (JSON) | p (JSON)
const PASSCODE = ''; // set a club passcode here to require it, or leave empty

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('votes');
  if (!sh) { sh = ss.insertSheet('votes'); sh.appendRow(['voter', 'updated', 't', 'p']); }
  return sh;
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function doGet() {
  const rows = sheet_().getDataRange().getValues().slice(1);
  return out_({ ok: true, votes: rows.map(r => ({ id: String(r[0]), t: JSON.parse(r[2] || '{}'), p: JSON.parse(r[3] || '{}') })) });
}
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  if (PASSCODE && b.code !== PASSCODE) return out_({ ok: false, error: 'passcode' });
  const id = String(b.id || '');
  if (!/^[a-z0-9]{6,16}$/.test(id)) return out_({ ok: false, error: 'bad id' });
  const t = {}, p = {};
  Object.entries(b.t || {}).forEach(([k, v]) => { v = Number(v); if (/^[a-z0-9-]{1,60}$/.test(k) && v >= 1 && v <= 8) t[k] = Math.round(v); });
  Object.keys(b.p || {}).forEach(k => { if (/^[a-z0-9-]{1,60}$/.test(k)) p[k] = 1; });
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const sh = sheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
    const row = [id, new Date(), JSON.stringify(t), JSON.stringify(p)];
    const i = ids.indexOf(id);
    if (i > 0) sh.getRange(i + 1, 1, 1, 4).setValues([row]); else sh.appendRow(row);
  } finally { lock.releaseLock(); }
  return out_({ ok: true });
}
