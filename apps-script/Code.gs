// PainDial sync. Paste over the script's code, then Deploy > Manage deployments > edit > New version.
// Web app settings: Execute as "Me", Who has access "Anyone".
const SHEET_ID = ''; // leave empty if this script is bound to the spreadsheet (Extensions > Apps Script); otherwise paste the spreadsheet ID
const S_NAME = 'PainDial sessions', P_NAME = 'PainDial points';

function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActiveSpreadsheet(); }
function sheet_(name, header) {
  const ss = ss_(); let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(header); sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('C:C').setNumberFormat('yyyy-mm-dd hh:mm:ss');
    if (name === S_NAME) sh.getRange('H:H').setNumberFormat('@');
  }
  return sh;
}
const sessions_ = () => sheet_(S_NAME, ['id','activity','start','seconds','points','avg','peak','data']);
const points_ = () => sheet_(P_NAME, ['id','activity','start','seconds','pain']);
const out_ = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function ids_(sh) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(r => String(r[0])) : [];
}
function deleteById_(sh, id) {
  const v = ids_(sh);
  let end = -1;
  for (let i = v.length - 1; i >= -1; i--) {
    if (i >= 0 && v[i] === id) { if (end < 0) end = i; }
    else if (end >= 0) { sh.deleteRows(i + 3, end - i); end = -1; }
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const b = JSON.parse(e.postData.contents);
    const sS = sessions_(), pS = points_();
    if (b.action === 'delete') {
      deleteById_(sS, String(b.id)); deleteById_(pS, String(b.id));
      return out_({ ok: true });
    }
    if (b.action === 'save') {
      const s = b.session, id = String(s.id), d = s.data.map(Number);
      if (ids_(sS).indexOf(id) >= 0) return out_({ ok: true, duplicate: true });
      const start = new Date(Number(s.id)), n = d.length;
      const avg = d.reduce((a, c) => a + c, 0) / n, peak = Math.max.apply(null, d);
      sS.appendRow([id, s.activity, start, n / 2, n, Math.round(avg * 100) / 100, peak, d.join(',')]);
      const rows = d.map((v, i) => [id, s.activity, start, i / 2, v]);
      pS.getRange(pS.getLastRow() + 1, 1, n, 5).setValues(rows);
      return out_({ ok: true });
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  const sh = sessions_(), n = sh.getLastRow() - 1;
  const list = n > 0 ? sh.getRange(2, 1, n, 8).getValues().map(r => ({ id: String(r[0]), activity: r[1], data: String(r[7]) })) : [];
  return out_({ ok: true, sessions: list });
}
