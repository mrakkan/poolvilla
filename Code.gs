// Apps Script (script.google.com) แล้ว Deploy เป็น Web app (Execute as: Me, Who has access: Anyone)
const SHEET = 'votes';
function sh_() { const ss = SpreadsheetApp.openById('1_F6poQFJDxFRJOg0cvlZOHK76Er_nNyzNw1N9i4sufw'); return ss.getSheetByName(SHEET) || ss.insertSheet(SHEET); }
function all_() { const o = {}; sh_().getDataRange().getValues().forEach(r => { if (r[0]) o[r[0]] = r[1]; }); return o; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() { return out_({ votes: all_() }); }
function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').trim().slice(0, 40), villa = String(d.villa || '');
    if (!name) return out_({ error: 'name' });
    const s = sh_(), v = s.getDataRange().getValues();
    const i = v.findIndex(r => String(r[0]).toLowerCase() === name.toLowerCase());
    if (!/^v[1-4]$/.test(villa)) { if (i >= 0) s.deleteRow(i + 1); }
    else if (i >= 0) s.getRange(i + 1, 2, 1, 2).setValues([[villa, new Date()]]);
    else s.appendRow([name, villa, new Date()]);
    return out_({ votes: all_() });
  } finally { lock.releaseLock(); }
}
