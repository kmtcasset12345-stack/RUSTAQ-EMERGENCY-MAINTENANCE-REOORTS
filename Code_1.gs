// Monthly Report - Google Apps Script backend
// Entries are saved in a Google Sheet (created automatically).
// Photos are saved in a Drive folder named "Monthly Report Photos".

const ADMIN_PASSWORD = '9597';           // change here; it never reaches the teams' browsers
const SECS = ['maintenance', 'security'];

function doGet(e) {
  const s = (e && e.parameter && e.parameter.s) || '';
  const t = HtmlService.createTemplateFromFile('index');
  t.sec = SECS.indexOf(s) >= 0 ? s : '';
  return t.evaluate()
    .setTitle('Monthly Report')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getUrl() {
  return ScriptApp.getService().getUrl();
}

function sheet_() {
  const p = PropertiesService.getScriptProperties();
  const id = p.getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id).getSheetByName('Entries');
  const ss = SpreadsheetApp.create('Monthly Report Data');
  p.setProperty('SHEET_ID', ss.getId());
  const sh = ss.getSheets()[0];
  sh.setName('Entries');
  sh.appendRow(['key', 'sec', 'month', 'team', 'device', 'saved at', 'json']);
  sh.setFrozenRows(1);
  return sh;
}

function folder_() {
  const it = DriveApp.getFoldersByName('Monthly Report Photos');
  return it.hasNext() ? it.next() : DriveApp.createFolder('Monthly Report Photos');
}

function keyOf_(p, id) {
  if (SECS.indexOf(p.sec) < 0) throw new Error('bad section');
  if (!/^\d{4}-\d{2}$/.test(p.month)) throw new Error('bad month');
  if (p.team !== '1' && p.team !== '2') throw new Error('bad team');
  return p.sec + '_' + p.month + '_' + p.team + '_' + String(id).replace(/[^\w-]/g, '');
}

function rowOf_(sh, key) {
  const n = sh.getLastRow();
  if (n < 2) return 0;
  const col = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < col.length; i++) if (col[i][0] === key) return i + 2;
  return 0;
}

function putPhoto_(f, key, kind, data) {
  if (!data) return '';
  if (data.indexOf('data:') !== 0) return data;           // already a Drive reference
  const name = key + '_' + kind + '.jpg';
  const old = f.getFilesByName(name);
  while (old.hasNext()) old.next().setTrashed(true);
  const blob = Utilities.newBlob(Utilities.base64Decode(data.split(',')[1]), 'image/jpeg', name);
  return 'drive:' + f.createFile(blob).getId();
}

function saveEntry(p) {
  const r = JSON.parse(p.r);
  const key = keyOf_(p, r.id);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (r.before || r.after) {
      const f = folder_();
      r.before = putPhoto_(f, key, 'before', r.before);
      r.after = putPhoto_(f, key, 'after', r.after);
    }
    const sh = sheet_();
    const row = [key, p.sec, p.month, p.team, String(p.uid || ''), new Date(), JSON.stringify(r)];
    const at = rowOf_(sh, key);
    if (at) sh.getRange(at, 1, 1, row.length).setValues([row]);
    else sh.appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return true;
}

function deleteEntry(p) {
  const key = keyOf_(p, p.id);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = sheet_();
    const at = rowOf_(sh, key);
    if (at) sh.deleteRow(at);
  } finally {
    lock.releaseLock();
  }
  return true;
}

function checkAdmin(pw) {
  if (pw !== ADMIN_PASSWORD) throw new Error('denied');
  return true;
}

function getAll(pw, sec, month) {
  checkAdmin(pw);
  if (SECS.indexOf(sec) < 0) throw new Error('bad section');
  const sh = sheet_();
  const n = sh.getLastRow();
  if (n < 2) return [];
  const rows = sh.getRange(2, 1, n - 1, 7).getValues();
  const out = [];
  rows.forEach(function (x) {
    if (x[1] !== sec || x[2] !== month) return;
    let r;
    try { r = JSON.parse(x[6]); } catch (e) { return; }
    ['before', 'after'].forEach(function (k) {
      if (r[k] && String(r[k]).indexOf('drive:') === 0) {
        try {
          const b = DriveApp.getFileById(r[k].slice(6)).getBlob();
          r[k] = 'data:image/jpeg;base64,' + Utilities.base64Encode(b.getBytes());
        } catch (e) { r[k] = ''; }
      }
    });
    out.push({ team: String(x[3]), r: JSON.stringify(r) });
  });
  return out;
}
