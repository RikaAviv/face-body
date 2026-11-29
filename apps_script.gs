/**
 * Face–body task: data collector (Google Apps Script, bound to a Google Sheet)
 * Paste into: Google Sheet > Extensions > Apps Script. Change SECRET, then Deploy > New deployment > Web app
 * (Execute as: Me, Who has access: Anyone). Copy the /exec URL into config.js.
 */
const SECRET = 'CHANGE-ME-to-a-private-word';   // the analysis page asks for this key to read the data
const SHEET = 'trials';
const HEAD = ['received','group','sid','mode','device','n','cond','face','body','congruent','resp','correct','bodyChoice','rt'];
const OK_COND = {sim:1, rev:1}, OK_EMO = {Dis:1, Fea:1, Sad:1};

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) { sh = ss.insertSheet(SHEET); sh.appendRow(HEAD); sh.setFrozenRows(1); }
  return sh;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const d = JSON.parse(e.postData.contents);
    const trials = (Array.isArray(d.trials) ? d.trials : []).slice(0, 200);
    const now = new Date();
    const str = (v, n) => String(v == null ? '' : v).slice(0, n);
    const rows = trials
      .filter(t => OK_COND[t.cond] && OK_EMO[t.face] && OK_EMO[t.body] && OK_EMO[t.resp])
      .map(t => [now, str(d.group, 20), str(d.sid, 40), str(d.mode, 10), str(d.device, 10),
                 Number(t.n) || 0, t.cond, t.face, t.body, t.face === t.body ? 1 : 0, t.resp,
                 t.resp === t.face ? 1 : 0, t.resp === t.body ? 1 : 0, Math.round(Number(t.rt) || 0)]);
    if (rows.length) {
      const sh = sheet_();
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
    }
    return out_({ok: true, n: rows.length});
  } catch (err) {
    return out_({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.key !== SECRET) return out_({ok: false, error: 'bad key'});
  const v = sheet_().getDataRange().getValues();
  return out_({ok: true, head: v[0], rows: v.slice(1)});
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
