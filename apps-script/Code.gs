/**
 * CPN warehouse app - Google Sheet backend.
 * Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * 1) Change PIN below.  2) Deploy > New deployment > Web app,
 *    Execute as: Me, Who has access: Anyone.  3) Copy the Web app URL into the app.
 */
const PIN = 'CHANGE-ME';

const SH_ROUNDS = 'รอบนับ';
const SH_ITEMS = 'รายการ';
const SH_LOG = 'บันทึก';
const ROUND_COLS = ['round', 'file', 'imported_at', 'count'];
const ITEM_COLS = ['round', 'no', 'wh', 'sap', 'crm', 'name', 'unit', 'sn', 'asset',
  'crm_wh', 'strf', 'strf_date', 'from', 'wo', 'so', 'desc', 'res', 'why', 'enriched_at'];
const LOG_COLS = ['time', 'round', 'sn', 'action', 'by', 'note'];
const ENRICH_FIELDS = ['crm_wh', 'strf', 'strf_date', 'from', 'wo', 'so', 'desc', 'res', 'why'];

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function sheet_(name, cols) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.appendRow(cols); sh.setFrozenRows(1); sh.getRange(1, 1, 1, cols.length).setFontWeight('bold'); }
  return sh;
}
function rows_(name, cols) {
  const sh = sheet_(name, cols);
  const n = sh.getLastRow();
  if (n < 2) return [];
  return sh.getRange(2, 1, n - 1, cols.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 };
    cols.forEach((c, j) => o[c] = r[j]);
    return o;
  });
}
function currentRound_() {
  const r = rows_(SH_ROUNDS, ROUND_COLS);
  return r.length ? r[r.length - 1].round : '';
}
const key_ = s => String(s).trim().toLowerCase();

function doGet(e) {
  const p = e.parameter || {};
  if (p.pin !== PIN) return out_({ error: 'pin' });
  try {
    if (p.action === 'state') return out_(state_());
    if (p.action === 'pending') return out_(pending_(p.all === '1'));
    return out_({ ok: true, round: currentRound_() });
  } catch (err) { return out_({ error: String(err) }); }
}

function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad json' }); }
  if (b.pin !== PIN) return out_({ error: 'pin' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (b.action === 'log') return out_(log_(b.entries || []));
    if (b.action === 'import') return out_(import_(b));
    if (b.action === 'enrich') return out_(enrich_(b.items || []));
    return out_({ error: 'unknown action' });
  } catch (err) {
    return out_({ error: String(err) });
  } finally { lock.releaseLock(); }
}

/** Current round items + latest status per serial (carried across rounds) + extras. */
function state_() {
  const round = currentRound_();
  const items = rows_(SH_ITEMS, ITEM_COLS).filter(r => r.round === round).map(r => { delete r._row; return r; });
  const st = {}, extras = {}, rx = {};
  let rxAt = '', rxTop = '';
  rows_(SH_LOG, LOG_COLS).forEach(l => {
    const k = key_(l.sn);
    /* incoming STRFs to CPN1 (รับของเข้า), written by rx.js: note = JSON of the STRF, empty note = no longer waiting */
    if (l.action === 'rx') { if (l.note) { try { rx[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete rx[l.sn]; return; }
    if (l.action === 'rxat') { rxAt = l.time; if (l.note) rxTop = l.note; return; }
    if (l.action === 'extra') { if (l.round === round) extras[k] = { sn: l.sn, time: l.time, by: l.by }; return; }
    if (l.action === 'delextra') { delete extras[k]; return; }
    const s = st[k] || {};
    if (['dest', 'cutwo', 'cutstrf', 'apv', 'cutreq', 'strfst', 'strfid', 'hide'].includes(l.action)) { if (l.note) s[l.action] = l.note; else delete s[l.action]; st[k] = s; return; }
    if (l.action === 'found') { s.st = 'found'; delete s.cut; delete s.nojob; }
    else if (l.action === 'missing') s.st = 'missing';
    else if (l.action === 'clear') { delete s.st; delete s.cut; delete s.nojob; }
    else if (l.action === 'cut') s.cut = 1;
    else if (l.action === 'uncut') delete s.cut;
    else if (l.action === 'nojob') s.nojob = 1;
    else if (l.action === 'unnojob') delete s.nojob;
    else return;
    s.time = l.time; s.round = l.round; s.by = l.by;
    st[k] = s;
  });
  return { round, items, status: st, extras: Object.values(extras), rx: Object.values(rx), rxAt, rxTop, now: new Date().toISOString() };
}

function log_(entries) {
  const round = currentRound_();
  const sh = sheet_(SH_LOG, LOG_COLS);
  const rows = entries.filter(x => x && x.sn && x.action).map(x => [
    x.time || new Date().toISOString(), round, String(x.sn).trim(), x.action, x.by || '', x.note || '']);
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOG_COLS.length).setNumberFormat('@').setValues(rows);
  return { ok: true, saved: rows.length };
}

/** New monthly round. Copies STRF/WO results from the latest earlier row of the same serial. */
function import_(b) {
  const round = String(b.round || '').trim();
  if (!round || !Array.isArray(b.items) || !b.items.length) return { error: 'missing round or items' };
  const prevRound = currentRound_();
  const all = rows_(SH_ITEMS, ITEM_COLS);
  const prevBySn = {};
  all.forEach(r => { if (r.round !== round) prevBySn[key_(r.sn)] = r; });
  const prevSet = new Set(all.filter(r => r.round === prevRound && prevRound !== round).map(r => key_(r.sn)));
  const sh = sheet_(SH_ITEMS, ITEM_COLS);
  // re-import of the same round replaces its rows
  all.filter(r => r.round === round).map(r => r._row).sort((a, c) => c - a).forEach(n => sh.deleteRow(n));
  const out = b.items.map(it => {
    const p = prevBySn[key_(it.sn)] || {};
    const o = Object.assign({}, it, { round });
    ENRICH_FIELDS.concat(['enriched_at']).forEach(f => { if (o[f] == null || o[f] === '') o[f] = p[f] || ''; });
    return ITEM_COLS.map(c => o[c] == null ? '' : String(o[c]));
  });
  sh.getRange(sh.getLastRow() + 1, 1, out.length, ITEM_COLS.length).setNumberFormat('@').setValues(out);
  const rs = sheet_(SH_ROUNDS, ROUND_COLS);
  rows_(SH_ROUNDS, ROUND_COLS).filter(r => r.round === round).map(r => r._row).sort((a, c) => c - a).forEach(n => rs.deleteRow(n));
  rs.appendRow([round, b.file || '', new Date().toISOString(), out.length]);
  const newSet = new Set(b.items.map(it => key_(it.sn)));
  return {
    ok: true, round, count: out.length,
    added: prevSet.size ? b.items.filter(it => !prevSet.has(key_(it.sn))).map(it => it.sn) : [],
    removed: [...prevSet].filter(k => !newSet.has(k)),
    carried: out.filter(r => r[ITEM_COLS.indexOf('enriched_at')]).length
  };
}

function pending_(all) {
  const round = currentRound_();
  return { round, sns: rows_(SH_ITEMS, ITEM_COLS).filter(r => r.round === round && (all || !r.enriched_at)).map(r => r.sn) };
}

function enrich_(items) {
  const round = currentRound_();
  const sh = sheet_(SH_ITEMS, ITEM_COLS);
  const idx = {};
  rows_(SH_ITEMS, ITEM_COLS).forEach(r => { if (r.round === round) idx[key_(r.sn)] = r._row; });
  const c0 = ITEM_COLS.indexOf('crm_wh') + 1;
  let n = 0;
  items.forEach(it => {
    const row = idx[key_(it.sn)];
    if (!row) return;
    const vals = ENRICH_FIELDS.map(f => it[f] == null ? '' : String(it[f])).concat([new Date().toISOString()]);
    sh.getRange(row, c0, 1, vals.length).setNumberFormat('@').setValues([vals]);
    n++;
  });
  return { ok: true, updated: n };
}
