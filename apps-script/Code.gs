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
const SH_MATS = 'วัสดุ';  /* non-serial stock of CPN1 from the monthly Excel (sheets ZSPA, ZOFC), for โอน (AMORN 2026-12-14) */
const MAT_COLS = ['round', 'sheet', 'no', 'code', 'crm', 'name', 'unit', 'project', 'batch', 'drum', 'ml', 'qty'];
const ROUND_COLS = ['round', 'file', 'imported_at', 'count', 'pulled'];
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
    if (p.action === 'prog') return out_(JSON.parse(CacheService.getScriptCache().get('crmprog') || '{}'));
    if (p.action === 'pending') return out_(pending_(p.all === '1'));
    return out_({ ok: true, round: currentRound_() });
  } catch (err) { return out_({ error: String(err) }); }
}

/* who pressed the button (name set in the app's settings), so system log rows say who started them (AMORN 2026-12-12) */
let WHO_ = '';
const sysBy_ = name => WHO_ ? name + ' (กดโดย ' + WHO_ + ')' : name;
function doPost(e) {
  let b;
  try { b = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad json' }); }
  if (b.pin !== PIN) return out_({ error: 'pin' });
  WHO_ = String(b.by || '').trim().slice(0, 40);
  /* CRM work runs without holding the sheet lock (it can take minutes); it locks only while writing the log */
  if (/^crm_|^ret_|^inst_/.test(b.action || '')) {
    try {
      if (b.action === 'crm_test') return out_(crmTest_());
      if (b.action === 'crm_wh_find') return out_(whFind_(String(b.term || '').trim()));
      if (b.action === 'crm_apv_login') { apvAcc_(b); return out_({ ok: true, who: APV_WHO_[b.who] }); }
      if (b.action === 'crm_apv_pull') return out_(apvPull_(apvAcc_(b)));
      if (b.action === 'crm_apv_do') return out_(apvDo_(apvAcc_(b), String(b.k || ''), b.act === 'refuse' ? 'refuse' : 'approve', !!b.skipEmpty));
      if (b.action === 'crm_apv_peek') { apvAcc_(b); const h = crm_(CRM_A + '/' + String(b.path || '').replace(/^\/+/, '').replace(/^app\/index\.php\//, '')); const f = String(b.find || ''); const i = f ? h.indexOf(f) : 0; return out_({ ok: true, len: h.length, at: i, text: h.slice(Math.max(0, i - 200), Math.max(0, i - 200) + 2000) }); }
      if (b.action === 'crm_peek') { const h = crm_(CRM_A + '/' + String(b.path || '').replace(/^\/+/, '').replace(/^app\/index\.php\//, '')); const f = String(b.find || ''); const i = f ? h.indexOf(f) : 0; return out_({ ok: true, len: h.length, at: i, text: h.slice(Math.max(0, i - 200), Math.max(0, i - 200) + 2000) }); }
      if (b.action === 'ret_run') return out_(retRun_(b.id, b.okc));
      if (b.action === 'ret_sync') return out_(retSync_());
      if (b.action === 'inst_run') return out_(instRun_(b.id));
      if (b.action === 'crm_sync') return out_(syncRun_());
      if (b.action === 'crm_find') return out_(crmFind_(String(b.sn || '').trim()));
      if (b.action === 'crm_rx') return out_(rxRun_());
      if (b.action === 'crm_enrich') return out_(enrichRun_(b.since || ''));
      if (b.action === 'crm_cut') return out_(cutRun_(b.sns || null));
      if (b.action === 'crm_xfer_run') return out_(xferRun_(String(b.id || '')));
      if (b.action === 'inst_sync') return out_(instSync_());
      if (b.action === 'crm_cab_find') return out_({ ok: true, rows: cabStock_(cabFind_(b.q), cabBusyGm_()) });
      if (b.action === 'crm_cab_run') return out_(cabRun_(b.id || '', !!b.retry));
      if (b.action === 'crm_form') return out_({ ok: true, pairs: formPairs_(crm_(CRM_A + '/' + String(b.path || '').replace(/^\/+/, '').replace(/^app\/index\.php\//, ''))) });
      return out_({ error: 'unknown action' });
    } catch (err) { return out_({ error: String(err && err.message || err) }); }
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (b.action === 'log') return out_(log_(b.entries || []));
    if (b.action === 'import') return out_(import_(b));
    if (b.action === 'mats') return out_(mats_(b));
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
  const st = {}, extras = {}, rx = {}, ret = {}, inst = {}, cab = {}, strfs = {}, apq = {}, xfer = {};
  let rxAt = '', rxTop = '';
  /* อนุมัติแล้วเดือนนี้ (AMORN 2026-12-18): docs Approved through the app this month (Bangkok time), one entry per doc with its steps */
  const apd = {}, ym = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM');
  const inMonth = t => { try { return Utilities.formatDate(new Date(t), 'Asia/Bangkok', 'yyyy-MM') === ym; } catch (e) { return false; } };
  const apdAdd = (d, s) => { const o = apd[d.k] || (apd[d.k] = { k: d.k, m: d.m, id: d.id, t: d.t, name: d.name, wo: d.wo || '', steps: [] }); o.steps.push(s); o.status = s.to; o.done = s.done; };
  let apdSeen = false;
  rows_(SH_LOG, LOG_COLS).forEach(l => {
    const k = key_(l.sn);
    /* incoming STRFs to CPN1 (รับของเข้า), written by rx.js: note = JSON of the STRF, empty note = no longer waiting */
    if (l.action === 'rx') { if (l.note) { try { rx[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete rx[l.sn]; return; }
    /* returns to a central warehouse (คืนของ): sn = return id, note = JSON of the return, empty note = cancelled */
    if (l.action === 'ret') { if (l.note) { try { ret[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete ret[l.sn]; return; }
    /* installs at a customer (ติดตั้งลูกค้า): sn = job id, note = JSON, empty note = cancelled */
    /* โอนระหว่างคลัง: sn = transfer id, note = JSON, empty note = cancelled */
    if (l.action === 'xfer') { if (l.note) { try { xfer[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete xfer[l.sn]; return; }
    if (l.action === 'inst') { if (l.note) { try { inst[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete inst[l.sn]; return; }
    /* cable cutting jobs (ตัดสาย): sn = job id, note = JSON, empty note = cancelled */
    if (l.action === 'cab') { if (l.note) { try { cab[l.sn] = JSON.parse(l.note); } catch (e) {} } else delete cab[l.sn]; return; }
    /* item list of an incoming STRF, written by the CRM check (strfi): sn = STRF name, note = JSON */
    /* อนุมัติใบงาน: sn = doc key (S<id> STRF, M<id> REQ/RET), note = JSON of the doc, empty note = no longer waiting */
    if (l.action === 'apq') {
      let n = null; if (l.note) { try { n = JSON.parse(l.note); } catch (e) {} }
      /* before 'apd' rows existed: an Approve pressed in the app shows as the doc leaving its approver's queue
         (a pull never does this: it only writes docs waiting for the person who pulled) */
      const p = apq[l.sn];
      if (!apdSeen && p && p.w && /^ระบบอนุมัติ/.test(l.by || '') && inMonth(l.time) && (!l.note || (n && n.w && n.w !== p.w && !/^Rejected/i.test(n.status || ''))))
        apdAdd(p, { who: p.w, at: l.time, to: n ? n.status : '', done: !l.note, old: 1 });
      if (l.note) { if (n) apq[l.sn] = n; } else delete apq[l.sn]; return;
    }
    /* an Approve pressed in อนุมัติใบงาน (written by apvDo_ from 2026-12-18) */
    if (l.action === 'apd') { apdSeen = true; if (inMonth(l.time)) { try { const x = JSON.parse(l.note); apdAdd(x, { who: x.who, at: l.time, to: x.to, done: !!x.done }); } catch (e) {} } return; }
    if (l.action === 'strfi') { try { strfs[l.sn] = JSON.parse(l.note); } catch (e) {} return; }
    if (l.action === 'rxat') { rxAt = l.time; if (l.note) rxTop = l.note; return; }
    if (l.action === 'extra') { if (l.round === round) extras[k] = { sn: l.sn, time: l.time, by: l.by }; return; }
    if (l.action === 'delextra') { delete extras[k]; return; }
    const s = st[k] || {};
    if (['dest', 'cutwo', 'cutstrf', 'apv', 'cutreq', 'strfst', 'strfid', 'hide', 'fixed'].includes(l.action)) { if (l.note) s[l.action] = l.note; else delete s[l.action]; st[k] = s; return; }
    if (l.action === 'found') { s.st = 'found'; delete s.cut; delete s.nojob; }
    else if (l.action === 'missing') s.st = 'missing';
    else if (l.action === 'clear') { delete s.st; delete s.cut; delete s.nojob; }
    else if (l.action === 'cut') { s.cut = 1; delete s.fixed; }
    else if (l.action === 'uncut') delete s.cut;
    else if (l.action === 'nojob') s.nojob = 1;
    else if (l.action === 'unnojob') delete s.nojob;
    else return;
    s.time = l.time; s.round = l.round; s.by = l.by;
    st[k] = s;
  });
  return { round, items, status: st, extras: Object.values(extras), rx: Object.values(rx), ret: Object.values(ret), inst: Object.values(inst), xfer: Object.values(xfer), mats: rows_(SH_MATS, MAT_COLS).filter(r => r.round === round).map(r => { delete r._row; delete r.round; return r; }), cab: Object.values(cab), apq: Object.values(apq), apd: Object.values(apd), strfs: strfs, rxAt, rxTop, now: new Date().toISOString() };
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
/* replace the material list (ZSPA / ZOFC rows of CPN1) of a round; touches nothing else */
function mats_(b) {
  const round = String(b.round || currentRound_()).trim(), l = Array.isArray(b.mats) ? b.mats : [];
  if (!round) return { error: 'ยังไม่มีรอบ' };
  const sh = sheet_(SH_MATS, MAT_COLS);
  rows_(SH_MATS, MAT_COLS).filter(r => r.round === round).map(r => r._row).sort((a, c) => c - a).forEach(n => sh.deleteRow(n));
  const out = l.map(m => MAT_COLS.map(c => c === 'round' ? round : String(m[c] == null ? '' : m[c])));
  if (out.length) sh.getRange(sh.getLastRow() + 1, 1, out.length, MAT_COLS.length).setNumberFormat('@').setValues(out);
  log_([{ sn: round, action: 'mats', note: out.length + ' รายการวัสดุ', by: WHO_ || '', time: new Date().toISOString() }]);
  return { ok: true, round: round, count: out.length };
}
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
  if (!rs.getRange(1, 5).getValue()) rs.getRange(1, 5).setValue('pulled').setFontWeight('bold');
  const pulled = /^\d{4}-\d{2}-\d{2}$/.test(String(b.pulled || '')) ? b.pulled : fileDate_(b.file);
  rs.appendRow([round, b.file || '', new Date().toISOString(), out.length, pulled]);
  log_([{ sn: round, action: 'import', note: (b.file || '') + ' · ' + out.length + ' รายการ', by: WHO_ || '', time: new Date().toISOString() }]);
  const newSet = new Set(b.items.map(it => key_(it.sn)));
  return {
    ok: true, round, count: out.length, pulled: pulled,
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


/* =====================================================================
 * CRM (ZurmoCRM) from the sheet: the app never talks to CRM itself.
 * AMORN puts the CRM login in Project Settings > Script Properties:
 *   CRM_USER, CRM_PASS   (and CRM_BASE only if the address changes)
 * Every change made here shows in CRM under that account.
 * ===================================================================== */
const CRM_A = '/app/index.php';
/* Approve page: each approver keeps their own CRM login + their own PIN in Script Properties
   (CRM_USER_CW / CRM_PASS_CW / APV_PIN_CW = ชาญวิทย์, ..._ST = สุรเทพ); requests then run as that person */
const APV_WHO_ = { CW: 'ชาญวิทย์', ST: 'สุรเทพ', AP: 'อภิสิทธิ์' };
function apvAcc_(b) {
  const w = String(b.who || ''), pin = PropertiesService.getScriptProperties().getProperty('APV_PIN_' + w);
  if (!APV_WHO_[w]) throw new Error('ไม่รู้จักผู้อนุมัติ');
  /* อภิสิทธิ์ = the sheet's own CRM account: no PIN, no own login (AMORN 2026-12-17) */
  if (w === 'AP') { ACC_ = ''; return w; }
  if (!pin || String(b.apin || '') !== pin) throw new Error('PIN ผู้อนุมัติไม่ถูก');
  ACC_ = '_' + w;
  return w;
}
function crmBase_() { return (PropertiesService.getScriptProperties().getProperty('CRM_BASE') || 'http://203.151.143.173:8080').replace(/\/+$/, ''); }
/* which CRM account this request uses: '' = the sheet's own (CRM_USER), '_CW' / '_ST' = an approver's own login (Approve page, AMORN 2026-12-13) */
let ACC_ = '';
function jar_() { try { return JSON.parse(CacheService.getScriptCache().get('crmjar' + ACC_) || '{}'); } catch (e) { return {}; } }
function saveJar_(j) { CacheService.getScriptCache().put('crmjar' + ACC_, JSON.stringify(j), 21600); }
function cookieHeader_(j) { return Object.keys(j).map(k => k + '=' + j[k]).join('; '); }
function takeCookies_(j, resp) {
  const h = resp.getAllHeaders(); let sc = h['Set-Cookie'] || h['set-cookie'] || [];
  if (!Array.isArray(sc)) sc = [sc];
  sc.forEach(c => { const m = String(c).match(/^\s*([^=;\s]+)=([^;]*)/); if (m) { if (/deleted|^$/.test(m[2])) delete j[m[1]]; else j[m[1]] = m[2]; } });
}
const isLogin_ = r => /zurmo\/default\/login/.test(r.url) || /LoginForm\[username\]/.test(r.body);
/* one request, following redirects by hand so cookies are kept. CRM needs a Referer: without one, create forms redirect to the list (checked 2026-12-11) */
function rawReq_(path, opt) {
  opt = opt || {};
  const j = jar_(); let url = /^https?:/.test(path) ? path : crmBase_() + path, method = opt.method || 'get', payload = opt.payload, resp;
  for (let hop = 0; hop < 6; hop++) {
    const o = { method: method, followRedirects: false, muteHttpExceptions: true, headers: { Cookie: cookieHeader_(j), Referer: opt.referer || (payload != null ? url : crmBase_() + CRM_A + '/'), 'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36' } };
    if (payload != null) { o.payload = payload; o.contentType = 'application/x-www-form-urlencoded; charset=UTF-8'; }
    /* Google sometimes cannot reach the CRM for a moment ("Address unavailable", AMORN 2026-12-17): wait and try again; only GET, so nothing is saved twice */
    for (let t = 0; ; t++) {
      try { resp = UrlFetchApp.fetch(url, o); break; }
      catch (e) { if (method !== 'get' || t >= 3 || !/Address unavailable|timed? ?out|DNS|Connection (reset|refused)|Exception: Bandwidth/i.test(String(e && e.message || e))) throw e; Utilities.sleep(1500 * (t + 1)); }
    }
    takeCookies_(j, resp);
    const code = resp.getResponseCode(), loc = resp.getHeaders()['Location'] || resp.getHeaders()['location'];
    if (code >= 300 && code < 400 && loc) { url = /^https?:/.test(loc) ? loc : crmBase_() + (loc[0] === '/' ? '' : '/') + loc; method = 'get'; payload = null; continue; }
    break;
  }
  saveJar_(j);
  return { url: url, code: resp.getResponseCode(), body: resp.getContentText('UTF-8') };
}
function crmLogin_() {
  const P = PropertiesService.getScriptProperties(), u = P.getProperty('CRM_USER' + ACC_), pw = P.getProperty('CRM_PASS' + ACC_);
  if (!u || !pw) throw new Error('ยังไม่ได้ใส่ CRM_USER' + ACC_ + ' / CRM_PASS' + ACC_ + ' ใน Script Properties');
  saveJar_({});
  const page = rawReq_(CRM_A + '/zurmo/default/login');
  const tok = csrf_(page.body);
  if (!tok) throw new Error('เปิดหน้า login ของ CRM ไม่ได้ (code ' + page.code + ')');
  const r = rawReq_(CRM_A + '/zurmo/default/login', { method: 'post', payload: form_([['YII_CSRF_TOKEN', tok], ['LoginForm[username]', u], ['LoginForm[password]', pw], ['LoginForm[rememberMe]', '0']]) });
  if (isLogin_(r)) throw new Error('ล็อกอิน CRM ไม่ผ่าน (เช็ค CRM_USER / CRM_PASS)');
}
/* request as the logged-in user; logs in again when the session ran out */
function crm_(path, opt) {
  let r = rawReq_(path, opt);
  if (isLogin_(r)) { crmLogin_(); r = rawReq_(path, opt); if (isLogin_(r)) throw new Error('ล็อกอิน CRM ไม่ผ่าน'); }
  if (/Your request is invalid/.test(r.body)) throw new Error('CRM ตอบว่า request ไม่ถูกต้อง: ' + path);
  return r.body;
}
const crmJson_ = path => JSON.parse(crm_(path));
/* the form page script puts the next STRF number into Name: document.getElementById('StockTransfer_name').value = 'STRF-...' */
function strfPreview_(h) { return (String(h).match(/StockTransfer_name['"]\)\.value\s*=\s*['"](STRF-[^'"]+)['"]/) || [])[1] || ''; }
/* progress for the app's bar: the app asks ?action=prog every few seconds while a CRM job runs */
function prog_(text, frac) { try { CacheService.getScriptCache().put('crmprog', JSON.stringify({ t: text, p: Math.max(0, Math.min(1, frac || 0)), at: Date.now() }), 600); } catch (e) {} }
function csrf_(h) { return (String(h).match(/value="([^"]+)"\s+name="YII_CSRF_TOKEN"/) || String(h).match(/name="YII_CSRF_TOKEN"\s+value="([^"]+)"/) || [])[1]; }
function form_(pairs) { return pairs.map(p => encodeURIComponent(p[0]) + '=' + encodeURIComponent(p[1] == null ? '' : String(p[1]))).join('&'); }

/* ---- reading CRM pages without a DOM ---- */
function txt_(h) {
  return String(h || '').replace(/<script[\s\S]*?<\/script>/gi, '').replace(/<[^>]+>/g, ' ')
    .replace(/&#160;|&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#0?39;/g, "'")
    .replace(/\s+/g, ' ').trim();
}
const reEsc_ = s => s.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
function cell_(h, name) {
  const m = h.match(new RegExp('<th[^>]*>\\s*' + reEsc_(name) + '\\s*</th>\\s*<td[^>]*>([\\s\\S]*?)</td>'));
  if (!m) return { text: '', id: '' };
  return { text: txt_(m[1]), id: (m[1].match(/[?&]id=(\d+)/) || [])[1] || '' };
}
function tds_(tr) { const o = []; const re = /<td[^>]*>([\s\S]*?)<\/td>/g; let m; while ((m = re.exec(tr))) o.push(m[1]); return o; }
function rows_html_(table) { const b = (table.match(/<tbody>([\s\S]*?)<\/tbody>/) || [])[1] || ''; return b.split(/<tr[\s>]/).slice(1).map(tds_).filter(x => x.length); }
function heads_(table) { const t = (table.match(/<thead>([\s\S]*?)<\/thead>/) || [])[1] || ''; const o = []; const re = /<th[^>]*>([\s\S]*?)<\/th>/g; let m; while ((m = re.exec(t))) o.push(txt_(m[1])); return o; }
function itemsTable_(h) { const m = h.match(/<table[^>]*class="items[^"]*"[\s\S]*?<\/table>/); return m ? m[0] : ''; }

let ME_ = '';
function crmMe_() {
  if (!ME_) { const h = crm_(CRM_A + '/users/default/profile'); const m = h.match(/<h2>(?:<span class="salutation"><\/span>)?([^<]+)/); ME_ = m ? txt_(m[1]) : ''; if (!ME_) throw new Error('อ่านชื่อผู้ล็อกอิน CRM ไม่ได้'); }
  return ME_;
}
function strfRead_(id) {
  const h = crm_(CRM_A + '/stockTransfers/default/details?id=' + id), c = n => cell_(h, n);
  const sns = [];
  const add = html => { html.split(/<tr[\s>]/).slice(1).filter(r => /stockTransferItems\/default\/details\?id=/.test(r)).forEach(r => { const t = tds_(r); if (t.length > 5) { const s = txt_(t[5]); if (s && sns.indexOf(s) < 0) sns.push(s); } }); };
  add(h);
  const pg = (h.match(/href="([^"]*StockTransferItem_page=\d+[^"]*)"/) || [])[1];
  if (pg) for (let n = 2; n < 30; n++) { const before = sns.length; add(crm_(pg.replace(/&amp;/g, '&').replace(/StockTransferItem_page=\d+/, 'StockTransferItem_page=' + n))); if (sns.length === before) break; }
  const by = (txt_(h).match(/Created On[^|]*?by\s+([^|]+?)\s*\|/) || [])[1] || '';
  return { name: c('Name').text, status: c('Status').text, from: c('From Location').text, to: c('To Location').text, wo: c('Workorder').text, woId: c('Workorder').id, site: c('Site').text, so: c('Service Order').text, soId: c('Service Order').id,
    apv: ['Checked By', 'Confirmed By', 'Verified By', 'Approved By'].map(n => c(n).text), desc: c('Description').text, date: c('Created Date').text, by: by.trim(), sns: sns };
}
const k_ = s => String(s).trim().toLowerCase();
const sameSn_ = (a, b) => k_(a) === k_(b) || k_(a).replace(/^0+/, '') === k_(b).replace(/^0+/, '');
const hasSn_ = (l, sn) => l.some(x => sameSn_(x, sn));
/* where a serial is now: its Active (ticked) row in Asset Managements */
function assetWhere_(sn) {
  const h = crm_(CRM_A + '/warehouseManagements/default/list?WarehouseManagementsSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(sn) + '&WarehouseManagementsSearchForm%5BanyMixedAttributesScope%5D%5B%5D=identityNumber');
  const t = itemsTable_(h); if (!t) throw new Error('ค้นใน Asset Managements ไม่ได้');
  const hd = heads_(t), ix = n => hd.indexOf(n);
  if (ix('Active') < 0 || ix('Identity Number') < 0) throw new Error('ตาราง Asset Managements หน้าตาเปลี่ยน');
  const rows = rows_html_(t).filter(td => td.length > ix('Circuit Id') && sameSn_(txt_(td[ix('Identity Number')]), sn));
  if (!rows.length) throw new Error('ไม่เจอ Serial นี้ใน CRM');
  const act = rows.filter(td => /checked/i.test(td[ix('Active')]));
  if (act.length !== 1) throw new Error('เจอแถว Active ' + act.length + ' แถว (ต้องมี 1) ไม่เดา');
  const td = act[0];
  return { avail: ix('Available') >= 0 ? txt_(td[ix('Available')]) : '', wh: txt_(td[ix('Warehouse')]), circuit: txt_(td[ix('Circuit Id')]), strfId: (td[ix('Stock Transfer')].match(/[?&]id=(\d+)/) || [])[1] || '',
    wmId: (td[ix('Name')].match(/warehouseManagements\/default\/details\?id=(\d+)/) || [])[1] || '' };
}
function strfList_(n) {
  if (n === 1) crm_(CRM_A + '/stockTransfers/default/list?clearingSearch=1');
  const t = itemsTable_(crm_(CRM_A + '/stockTransfers/default/list?StockTransfersSearchForm%5BanyMixedAttributes%5D=' + (n > 1 ? '&StockTransfer_page=' + n : '')));
  return rows_html_(t).map(td => ({ id: ((td.join('').match(/stockTransfers\/default\/details\?id=(\d+)/) || [])[1]) || '', cells: td.map(txt_) })).filter(r => r.id);
}

function crmTest_() {
  crmLogin_();
  const me = crmMe_(), l = strfList_(1);
  return { ok: true, me: me, latest: l.slice(0, 3).map(r => r.cells.slice(0, 4).join(' | ')) };
}

/* ---- คืนของ: return to a central warehouse (taught by AMORN 2026-12-11, demo STRF-202612-00424) ---- */
const RET_TO_ = { 'BKK1-คลังกลางคู้บอน': 4, 'BKK2-คลังย่อย Infrastructure': 2, 'BKK3-คลัง NetworkPlanning1 (DCN)': 1, 'BK1R-คลังกลางคู้บอน-Reuse': 131, 'BK1L-คลังกลางคู้บอน-Scrap': 134 };
const RET_RS_ = ['Install', 'Damage', 'Terminate', 'Unused', 'Maintenance', 'Change Solution'];
const RET_FROM_ = [470, 'ASSET@Customer'], RET_FROMS_ = { 'ASSET@Customer': 470, 'CPN1-คลังชุมพร': 16 }, RET_REQ_ = [1397, 'อภิสิทธิ์ แพงศรี 0917734518'], RET_SAP_ = 'ASSET_STRF_Between_StorageLocation';
const OPEN_ = ['Initial', 'Pending Checks'];
function retAll_() { return state_().ret || []; }
function retSave_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { log_([{ sn: b.id, action: 'ret', note: JSON.stringify(b), by: sysBy_('ระบบคืนของ'), time: new Date().toISOString() }]); } finally { lock.releaseLock(); }
}
function retWo_(strfId) {
  const P = strfRead_(strfId);
  if (P.wo) return P.wo;
  if (!P.soId) throw new Error(P.name + ' ไม่มีทั้ง WO และ SO ใส่เลข WO ในแอปเอง');
  const h = crm_(CRM_A + '/serviceOrders/default/details?id=' + P.soId), wos = [];
  const re = /workorders\/default\/details\?id=\d+[^>]*>\s*(WO[^<\s]+)\s*</g; let m;
  while ((m = re.exec(h))) if (wos.indexOf(m[1]) < 0) wos.push(m[1]);
  if (wos.length !== 1) throw new Error(P.so + ' มี WO ' + wos.length + ' ใบ (' + (wos.join(', ') || '-') + ') ไม่เดา ใส่เลข WO ในแอปเอง');
  return wos[0];
}
/* open a new STRF inside a WO, filling the form as the CRM page does (its own autofill helpers).
   o: { wo, woId, from:[id,name], to:[id,name], desc, apv: [[id,name] x4] or null = from/to warehouse keepers, addr: true = SO destination address } */
function strfCreate_(o) {
  /* with a WO: the WO's Stock Transfers > Create; without: Stock Transfers > Create (needs the destination Site) */
  const path = o.woId ? CRM_A + '/stockTransfers/default/createFromRelation?relationAttributeName=workorder&relationModelId=' + o.woId + '&relationModuleId=workorders&redirectUrl=' + encodeURIComponent(CRM_A + '/workorders/default/details?id=' + o.woId)
    : CRM_A + '/stockTransfers/default/create';
  const h = crm_(path);
  const tok = csrf_(h); if (!tok) throw new Error('เปิดฟอร์ม STRF ไม่ได้');
  const name = strfPreview_(h) || strfPreview_(crm_(CRM_A + '/stockTransfers/default/create'));
  if (!name) { const i = h.indexOf('StockTransfer_name'); throw new Error('อ่านเลขใบ STRF ที่ระบบเตรียมไว้ไม่ได้ (หน้า ' + h.length + ' ตัวอักษร: ' + txt_(i >= 0 ? h.slice(i, i + 200) : h.slice(0, 200)).slice(0, 150) + ')'); }
  const W = o.woId ? crmJson_(CRM_A + '/workorders/default/GetWorkorderDataToAutoComplete?id=' + o.woId) : {};
  const S = W.workorder_serviceorder_id ? crmJson_(CRM_A + '/serviceOrders/default/GetServiceOrderDataToAutoComplete?id=' + W.workorder_serviceorder_id) : {};
  let apv = o.apv;
  if (!apv) {
    const F = crmJson_(CRM_A + '/warehouses/default/GetWarehouseDataToAutoComplete?id=' + o.from[0]);
    const T = crmJson_(CRM_A + '/warehouses/default/GetWarehouseDataToAutoComplete?id=' + o.to[0]);
    apv = [[F.warehouse_storeKeeper_id, F.warehouse_storeKeeper], [F.warehouse_warehouseController_id, F.warehouse_warehouseController], [T.warehouse_storeKeeper_id, T.warehouse_storeKeeper], [T.warehouse_warehouseController_id, T.warehouse_warehouseController]];
  }
  const ad = (o.addr && S.serviceOrderDestinationAddress) || {}, a = f => ad['destinationAddress_' + f] || '';
  const before = strfList_(1).map(r => r.id);
  const res = crm_(path, { method: 'post', payload: form_([
    ['YII_CSRF_TOKEN', tok], ['StockTransfer[name]', name], ['StockTransfer[status][value]', 'Initial'], ['StockTransfer[sapStockTransferType][value]', o.sap || RET_SAP_],
    ['StockTransfer[requestor][id]', RET_REQ_[0]], ['StockTransfer_requestor_name', RET_REQ_[1]],
    ['StockTransfer[fromWarehouse][id]', o.from[0]], ['StockTransfer_fromWarehouse_name', o.from[1]],
    ['StockTransfer[toWarehouse][id]', o.to[0]], ['StockTransfer_toWarehouse_name', o.to[1]],
    ['StockTransfer[workorder][id]', o.woId || ''], ['StockTransfer_workorder_name', o.woId ? o.wo : ''],
    ['StockTransfer[serviceOrder][id]', W.workorder_serviceorder_id || ''], ['StockTransfer_serviceOrder_name', W.workorder_serviceorder_name || ''],
    ['StockTransfer[customerOrder][id]', W.workorder_customerOrder_id || ''], ['StockTransfer_customerOrder_name', W.workorder_customerOrder_name || ''],
    ['StockTransfer[contractor][id]', ''], ['StockTransfer_contractor_name', ''], ['StockTransfer[site][id]', o.site ? o.site[0] : ''], ['StockTransfer_site_name', o.site ? o.site[1] : ''],
    ['StockTransfer[customer]', S.serviceOrderCompanyNameB || ''],
    ['StockTransfer[transferToAddress][street1]', a('street1')], ['StockTransfer[transferToAddress][street2]', a('street2')], ['StockTransfer[transferToAddress][district]', a('district')],
    ['StockTransfer[transferToAddress][city]', a('city')], ['StockTransfer[transferToAddress][state]', a('state')], ['StockTransfer[transferToAddress][postalCode]', a('postalCode')], ['StockTransfer[transferToAddress][country]', a('country')],
    ['StockTransfer[description]', o.desc == null ? (W.workorder_description || '') : o.desc], ['StockTransfer[toCustomer]', '0'], ['StockTransfer[toSite]', '0'],
    ['StockTransfer[checkedBy][id]', apv[0][0]], ['StockTransfer_checkedBy_name', apv[0][1]], ['StockTransfer[checkedStatus][value]', ''],
    ['StockTransfer[confirmedBy][id]', apv[1][0]], ['StockTransfer_confirmedBy_name', apv[1][1]], ['StockTransfer[confirmedStatus][value]', ''],
    ['StockTransfer[verifiedBy][id]', apv[2][0]], ['StockTransfer_verifiedBy_name', apv[2][1]], ['StockTransfer[verifiedStatus][value]', ''],
    ['StockTransfer[approvedBy][id]', apv[3][0]], ['StockTransfer_approvedBy_name', apv[3][1]], ['StockTransfer[approvedStatus][value]', ''],
    ['save', 'save']]) });
  const ferr = (res.match(/class="errorSummary"[\s\S]*?<\/div>/) || [])[0];
  if (ferr) throw new Error('บันทึกใบ STRF ไม่ผ่าน: ' + txt_(ferr));
  const fresh = strfList_(1).filter(r => before.indexOf(r.id) < 0).filter(r => { const P = strfRead_(r.id); r.P = P; return P.wo === (o.woId ? o.wo : '') && P.from === o.from[1] && P.to === o.to[1] && P.by === crmMe_(); });
  if (fresh.length !== 1) throw new Error('บันทึกใบ STRF แล้วหาใบใหม่ไม่เจอ (เจอ ' + fresh.length + ' ใบ) ให้เช็คใน CRM ก่อนกดซ้ำ');
  return { id: fresh[0].id, name: fresh[0].P.name };
}
function retCreate_(b, woId, toId) { return strfCreate_({ wo: b.wo, woId: woId, from: retFrom_(b), to: [toId, b.to], desc: b.desc, apv: null, addr: false }); }
function retAddItem_(strfId, strfName, wmId, reason) {
  const path = CRM_A + '/stockTransferItems/default/createFromRelation?relationAttributeName=stockTransfer&relationModelId=' + strfId + '&relationModuleId=stockTransfers&redirectUrl=' + encodeURIComponent(CRM_A + '/stockTransfers/default/details?id=' + strfId);
  const h = crm_(path);
  const tok = csrf_(h); if (!tok) throw new Error('เปิดฟอร์มใส่ของไม่ได้');
  const D = crmJson_(CRM_A + '/stockTransferItems/default/GetWarehouseManagementData?id=' + wmId);
  const PT = crmJson_(CRM_A + '/stockTransferItems/default/GetProductTemplateData?id=' + D.productTemplate_id);
  const r = crm_(path, { method: 'post', payload: form_([
    ['YII_CSRF_TOKEN', tok], ['StockTransferItem[stockTransfer][id]', strfId], ['StockTransferItem_stockTransfer_name', strfName],
    ['StockTransferItem[warehouseManagement][id]', wmId], ['StockTransferItem_warehouseManagement_name', D.warehouseManagement_name],
    ['StockTransferItem[identityNumber]', D.identityNumber], ['StockTransferItem[sapBatch]', ''], ['StockTransferItem[assetNumber]', D.assetNumber || ''],
    ['StockTransferItem[productTemplate][id]', D.productTemplate_id], ['StockTransferItem_productTemplate_name', D.productTemplate_name],
    ['StockTransferItem[requestQuantity]', ''], ['StockTransferItem[reason][value]', reason], ['StockTransferItem[suppliedQuantity]', '1'], ['StockTransferItem[receivedQuantity]', '1'],
    ['StockTransferItem[suppliedMark1]', D.mark1 || 0], ['StockTransferItem[suppliedMark2]', D.mark2 || 0], ['StockTransferItem[receivedMark1]', D.mark1 || 0], ['StockTransferItem[receivedMark2]', D.mark2 || 0],
    ['StockTransferItem[name]', PT.stockTransferItemName], ['StockTransferItem[code]', PT.stockTransferItemCode], ['StockTransferItem[unit]', PT.stockTransferItemUnit], ['StockTransferItem[description]', ''],
    ['save', 'save']]) });
  const err = (r.match(/class="errorSummary"[\s\S]*?<\/div>/) || [])[0];
  if (err) throw new Error('บันทึกของไม่ผ่าน: ' + txt_(err));
}
/* source warehouse of a return: ASSET@Customer (old saves have none) or CPN1 (AMORN 2026-12-14) */
function retFrom_(b) { const n = b.from || RET_FROM_[1]; if (!RET_FROMS_[n]) throw new Error('ต้นทาง "' + n + '" ไม่อยู่ในที่ใช้ได้'); return [RET_FROMS_[n], n]; }
/* run one saved return (or every waiting one): check each serial is at that customer, reuse/open the STRF in the job's WO, approve once, add items */
/* okc = serials the person confirmed in the app although their Circuit Id in CRM is not this return's VPN (AMORN 2026-12-17: allowed, but warn and confirm first) */
function retRun_(id, okc) {
  const list = retAll_().filter(b => b.strfst !== 'Approved' && (!id || b.id === id));
  if (!list.length) return { ok: true, log: ['ไม่มีใบคืนที่รอ'] };
  const log = [], me = crmMe_(), need = [];
  list.forEach((b0, bi) => {
    const nm = b0.vpn || b0.id, pg = (t, f) => prog_('ใบ ' + (bi + 1) + '/' + list.length + ' · ' + nm + ' · ' + t, (bi + f) / list.length);
    const b = JSON.parse(JSON.stringify(b0)), sns = b.sns || [];
    b.done = b.done || []; b.err = ''; const bad = [];
    if (id && b.id === id && Array.isArray(okc) && okc.length) b.okCircuit = (b.okCircuit || []).concat(okc.map(String).filter(sn => sns.some(x => k_(x) === k_(sn)) && !(b.okCircuit || []).some(x => k_(x) === k_(sn))));
    const mis = [];
    try {
      const toId = RET_TO_[b.to]; if (!toId) throw new Error('ปลายทาง "' + b.to + '" ไม่อยู่ใน 5 คลังที่ใช้');
      if (RET_RS_.indexOf(b.reason) < 0) throw new Error('Reason "' + b.reason + '" ไม่ถูกต้อง');
      if (b.strfst && OPEN_.indexOf(b.strfst) < 0) throw new Error((b.strf || '') + ' สถานะ ' + b.strfst + ' แก้ไม่ได้แล้ว');
      const from = retFrom_(b), cust = from[1] === RET_FROM_[1];
      /* 1. every serial must be at this customer now (or in CPN1 when the return starts from CPN1) */
      const ok = {}, src = [];
      sns.forEach((sn, si) => {
        pg('เช็ค ' + sn + ' (' + (si + 1) + '/' + sns.length + ')', 0.3 * si / sns.length);
        if (hasSn_(b.done, sn)) return;
        try {
          const W = assetWhere_(sn);
          if (W.wh !== from[1]) throw new Error('ตอนนี้อยู่ที่ ' + W.wh + ' ไม่ใช่ ' + from[1]);
          if (!W.wmId) throw new Error('อ่านรหัสของใน CRM ไม่ได้');
          /* at the customer but CRM ties it to another circuit: allowed only after the person confirms it in the app */
          if (cust && b.vpn && k_(W.circuit) !== k_(b.vpn) && !(b.okCircuit || []).some(x => k_(x) === k_(sn))) { mis.push({ sn: sn, circuit: W.circuit || '-', strfId: W.strfId || '' }); return; }
          ok[sn] = W.wmId; if (W.strfId && src.indexOf(W.strfId) < 0) src.push(W.strfId);
        } catch (e) { bad.push(sn + ': ' + e.message); }
      });
      if (mis.length) {
        const wo0 = String(b.wo || '').trim().toUpperCase();
        mis.forEach(x => { try { x.wo = wo0 || (x.strfId ? retWo_(x.strfId) : ''); } catch (e) { x.wo = ''; x.woErr = e.message; } delete x.strfId; });
        need.push({ id: b.id, vpn: b.vpn, wo: wo0, items: mis });
        throw new Error('รอยืนยัน: ' + mis.map(x => x.sn + ' ใน CRM ผูกกับ ' + x.circuit).join(', ') + ' ไม่ใช่ ' + b.vpn + ' (ยังไม่เปิดใบ)');
      }
      const todo = Object.keys(ok);
      if (!todo.length && !b.done.length) throw new Error(cust ? 'ไม่มีชิ้นไหนอยู่ที่ลูกค้านี้ ไม่เปิดใบ' : 'ไม่มีชิ้นไหนอยู่ใน ' + from[1] + ' ไม่เปิดใบ');
      /* 2. WO: typed in the app, else from the STRF that took the items to the customer. From CPN1 with no WO typed: a new STRF without a WO (Stock Transfers > Create) */
      let wo = String(b.wo || '').trim().toUpperCase();
      if (!wo && cust) { const f = []; src.forEach(s => { const w = retWo_(s); if (f.indexOf(w) < 0) f.push(w); }); if (f.length !== 1) throw new Error('ของในใบนี้มาจาก WO ' + f.length + ' ใบ (' + f.join(', ') + ') ไม่เดา ใส่เลข WO ในแอปเอง'); wo = f[0]; }
      const woId = wo ? woIdByName_(wo) : ''; if (wo && !woId) throw new Error('หา ' + wo + ' ใน All Workorder ไม่เจอ (หรือเจอหลายใบ)');
      if (wo && crm_(CRM_A + '/workorders/default/details?id=' + woId).indexOf(wo) < 0) throw new Error('เปิด ' + wo + ' ใน CRM ไม่เจอ');
      b.wo = wo;
      /* 3. STRF: this return's own, else our own open one for the same job, else a new one. Never touch someone else's. */
      const fits = P => P.from === from[1] && P.to === b.to && (wo ? P.wo === wo : !P.wo) && P.by === me && OPEN_.indexOf(P.status) >= 0;
      let strf = null;
      if (b.strfid) { const P = strfRead_(b.strfid); if (fits(P)) strf = { id: b.strfid, name: P.name }; else log.push(nm + ': ใบ ' + b.strf + ' ไม่ตรงกับงานนี้แล้ว ไม่ใช้'); }
      /* no WO (from CPN1): always a new STRF, per AMORN 2026-12-14 */
      for (let n = 1; wo && !strf && n <= 3; n++) strfList_(n).forEach(r => { if (strf || OPEN_.indexOf(r.cells[2]) < 0 || r.cells[3] !== from[1]) return; const P = strfRead_(r.id); if (fits(P)) strf = { id: r.id, name: P.name }; });
      if (!strf) { strf = retCreate_(b, woId, toId); log.push(nm + ': เปิดใบ ' + strf.name); } else log.push(nm + ': ใช้ใบ ' + strf.name);
      b.strf = strf.name; b.strfid = strf.id; retSave_(b);
      /* 4. approve once, then the items */
      let P = strfRead_(strf.id);
      if (P.by !== me) throw new Error(strf.name + ' เปิดโดย ' + P.by + ' ห้ามแตะ');
      if (P.status === 'Initial') { crm_(CRM_A + '/stockTransfers/default/approve?id=' + strf.id); P = strfRead_(strf.id); }
      if (P.status !== 'Pending Checks') throw new Error(strf.name + ' สถานะ ' + (P.status || '?') + ' (ต้องเป็น Pending Checks)');
      todo.forEach((sn, ti) => { pg((P.name || '') + ' · ใส่ของ ' + (ti + 1) + '/' + todo.length + ' · ' + sn, 0.4 + 0.6 * ti / todo.length); if (hasSn_(P.sns, sn)) return; try { retAddItem_(strf.id, strf.name, ok[sn], b.reason); } catch (e) { bad.push(sn + ': ' + e.message); } });
      /* 5. check on CRM and save */
      P = strfRead_(strf.id);
      b.done = sns.filter(sn => hasSn_(P.sns, sn)); b.strfst = P.status;
      todo.filter(sn => !hasSn_(P.sns, sn) && !bad.some(x => x.indexOf(sn + ':') === 0)).forEach(sn => bad.push(sn + ': ไม่ขึ้นในใบ'));
      if (P.apv.some(x => /Super User/i.test(x))) bad.push('ผู้อนุมัติยังมี Super User: ' + P.apv.join(' / '));
      log.push(nm + ' → ' + strf.name + ': ใส่ของแล้ว ' + b.done.length + '/' + sns.length);
      apvNote_('S', strf.id);
    } catch (e) { bad.unshift(e.message); }
    b.err = bad.join(' · ');
    if (b.err) log.push('✗ ' + nm + ': ' + b.err);
    retSave_(b);
  });
  return { ok: true, log: log, need: need };
}
/* re-read the CRM status of every opened return; the app drops a return once it shows Approved */
function retSync_() {
  const log = [];
  retAll_().filter(b => b.strfid && b.strfst !== 'Approved').forEach(b0 => {
    const b = JSON.parse(JSON.stringify(b0));
    try { const P = strfRead_(b.strfid); log.push(b.strf + ': ' + (P.status || '?')); if (P.status && P.status !== b.strfst) { b.strfst = P.status; retSave_(b); } }
    catch (e) { log.push('✗ ' + b.strf + ': ' + e.message); }
  });
  return { ok: true, log: log.length ? log : ['ไม่มีใบที่ต้องเช็ค'] };
}

/* run once from the editor to grant "connect to an external service" (needs oauthScopes in appsscript.json) */
function authorizeCrm() {
  Logger.log(UrlFetchApp.fetch(crmBase_() + CRM_A + '/zurmo/default/login').getResponseCode());
}


/* ---- ติดตั้งลูกค้า: items installed at a customer, CPN1 -> ASSET@Customer in the job's WO (same as the taught customer cut) ----
   WO: typed in the app, else from the SO whose Circuit ID = the VPN: its WO with Category "New Installation", else "New Link Main" (AMORN 2026-12-11) */
const CPN1_ = [16, 'CPN1-คลังชุมพร'], TO_CUST_ = [470, 'ASSET@Customer'];
const CUT_APV_ = [[179, 'ชาญวิทย์ พลทอง 0917704929'], [166, 'สุรเทพ จินดานิมิตร 091-773-5148'], [1, 'Super User 091-773-5122'], [1, 'Super User 091-773-5122']];
function instSave_(b, extra) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { log_([{ sn: b.id, action: 'inst', note: JSON.stringify(b), by: sysBy_('ระบบติดตั้ง'), time: new Date().toISOString() }].concat(extra || [])); } finally { lock.releaseLock(); }
}
function instWo_(vpn) {
  const h = crm_(CRM_A + '/serviceOrders/default/list?ServiceOrdersSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(vpn));
  crm_(CRM_A + '/serviceOrders/default/list?clearingSearch=1');
  const t = itemsTable_(h), hd = heads_(t), ci = hd.indexOf('Circuit ID');
  const sos = rows_html_(t).filter(td => ci >= 0 && k_(txt_(td[ci])) === k_(vpn)).map(td => ((td.join('').match(/serviceOrders\/default\/details\?id=(\d+)/) || [])[1])).filter(Boolean);
  if (!sos.length) throw new Error('ไม่เจอ SO ที่ Circuit ID = ' + vpn);
  const wos = [];
  sos.forEach(id => {
    const sh = crm_(CRM_A + '/serviceOrders/default/details?id=' + id), re = /workorders\/default\/details\?id=(\d+)[^>]*>\s*(WO[^<\s]+)\s*</g; let m;
    while ((m = re.exec(sh))) if (!wos.some(w => w.id === m[1])) wos.push({ id: m[1], name: m[2] });
  });
  wos.forEach(w => { const wh = crm_(CRM_A + '/workorders/default/details?id=' + w.id); w.cat = cell_(wh, 'Category').text; w.status = cell_(wh, 'Status').text; });
  for (const cat of ['New Installation', 'New Link Main']) {
    const hit = wos.filter(w => k_(w.cat) === k_(cat));
    if (hit.length === 1) return hit[0].name;
    if (hit.length > 1) throw new Error(vpn + ' มี WO ประเภท ' + cat + ' ' + hit.length + ' ใบ (' + hit.map(w => w.name).join(', ') + ') ไม่เดา ใส่เลข WO เอง');
  }
  throw new Error(vpn + ' ไม่มี WO ประเภท New Installation หรือ New Link Main (มี ' + (wos.map(w => w.name + ' ' + w.cat).join(', ') || '-') + ') ใส่เลข WO เอง');
}
function instRun_(id) {
  const list = (state_().inst || []).filter(b => b.strfst !== 'Approved' && (!id || b.id === id));
  if (!list.length) return { ok: true, log: ['ไม่มีงานที่รอ'] };
  const log = [], me = crmMe_();
  list.forEach((b0, bi) => {
    const pg = (t, f) => prog_('ใบ ' + (bi + 1) + '/' + list.length + ' · ' + (b0.vpn || b0.wo) + ' · ' + t, (bi + f) / list.length);
    const b = JSON.parse(JSON.stringify(b0)), sns = b.sns || [], bad = [];
    b.done = b.done || []; b.err = '';
    let extra = [];
    try {
      /* some customers have no VPN circuit (AMORN 2026-12-17): any circuit id / name is fine, or only a WO */
      if (!String(b.vpn || '').trim() && !String(b.wo || '').trim()) throw new Error('ไม่มีเลขวงจรลูกค้า และไม่มี WO');
      if (b.strfst && OPEN_.indexOf(b.strfst) < 0) throw new Error((b.strf || '') + ' สถานะ ' + b.strfst + ' แก้ไม่ได้แล้ว');
      /* 1. every serial must be in CPN1 now */
      const ok = {};
      sns.forEach((sn, si) => {
        pg('เช็ค ' + sn + ' (' + (si + 1) + '/' + sns.length + ')', 0.3 * si / sns.length);
        if (hasSn_(b.done, sn)) return;
        try {
          const W = assetWhere_(sn);
          if (W.wh !== CPN1_[1]) throw new Error('ตอนนี้อยู่ที่ ' + W.wh + ' ไม่ใช่ CPN1');
          if (W.avail && W.avail !== '1') throw new Error('ใน CPN1 แต่ Available = ' + W.avail);
          if (!W.wmId) throw new Error('อ่านรหัสของใน CRM ไม่ได้');
          ok[sn] = W.wmId;
        } catch (e) { bad.push(sn + ': ' + e.message); }
      });
      const todo = Object.keys(ok);
      if (!todo.length && !b.done.length) throw new Error('ไม่มีชิ้นไหนอยู่ใน CPN1 ไม่เปิดใบ');
      /* 2. WO */
      const wo = String(b.wo || '').trim().toUpperCase() || instWo_(b.vpn);
      const woId = woIdByName_(wo); if (!woId) throw new Error('หา ' + wo + ' ใน All Workorder ไม่เจอ (หรือเจอหลายใบ)');
      if (crm_(CRM_A + '/workorders/default/details?id=' + woId).indexOf(wo) < 0) throw new Error('เปิด ' + wo + ' ใน CRM ไม่เจอ');
      b.wo = wo;
      /* 3. STRF: this job's own, else our own open one for the same WO to ASSET@Customer, else a new one */
      const fits = P => P.from === CPN1_[1] && P.to === TO_CUST_[1] && P.wo === wo && P.by === me && OPEN_.indexOf(P.status) >= 0;
      let strf = null;
      if (b.strfid) { const P = strfRead_(b.strfid); if (fits(P)) strf = { id: b.strfid, name: P.name }; }
      for (let n = 1; !strf && n <= 3; n++) strfList_(n).forEach(r => { if (strf || OPEN_.indexOf(r.cells[2]) < 0 || r.cells[3] !== CPN1_[1]) return; const P = strfRead_(r.id); if (fits(P)) strf = { id: r.id, name: P.name }; });
      if (!strf) { strf = strfCreate_({ wo: wo, woId: woId, from: CPN1_, to: TO_CUST_, desc: 'ติดตั้งปลายทาง', apv: CUT_APV_, addr: true }); log.push((b.vpn || b.wo) + ': เปิดใบ ' + strf.name + ' ใน ' + wo); }
      else log.push((b.vpn || b.wo) + ': ใช้ใบ ' + strf.name + ' ใน ' + wo);
      b.strf = strf.name; b.strfid = strf.id; instSave_(b);
      /* 4. approve once, then items (Install, 1, 1) */
      let P = strfRead_(strf.id);
      if (P.by !== me) throw new Error(strf.name + ' เปิดโดย ' + P.by + ' ห้ามแตะ');
      if (P.status === 'Initial') { crm_(CRM_A + '/stockTransfers/default/approve?id=' + strf.id); P = strfRead_(strf.id); }
      if (P.status !== 'Pending Checks') throw new Error(strf.name + ' สถานะ ' + (P.status || '?') + ' (ต้องเป็น Pending Checks)');
      todo.forEach((sn, ti) => { pg((P.name || '') + ' · ใส่ของ ' + (ti + 1) + '/' + todo.length + ' · ' + sn, 0.4 + 0.6 * ti / todo.length); if (hasSn_(P.sns, sn)) return; try { retAddItem_(strf.id, strf.name, ok[sn], 'Install'); } catch (e) { bad.push(sn + ': ' + e.message); } });
      P = strfRead_(strf.id);
      b.done = sns.filter(sn => hasSn_(P.sns, sn)); b.strfst = P.status;
      todo.filter(sn => !hasSn_(P.sns, sn) && !bad.some(x => x.indexOf(sn + ':') === 0)).forEach(sn => bad.push(sn + ': ไม่ขึ้นในใบ'));
      /* the count/cut tabs see these as cut */
      const t = new Date().toISOString();
      b.done.forEach(sn => ['cut', 'cutstrf', 'strfid', 'cutwo', 'strfst', 'cutreq'].forEach(a => extra.push({ sn: sn, action: a, note: { cut: '', cutstrf: strf.name, strfid: strf.id, cutwo: wo, strfst: P.status, cutreq: '' }[a], by: sysBy_('ระบบติดตั้ง'), time: t })));
      log.push((b.vpn || b.wo) + ' → ' + strf.name + ': ใส่ของแล้ว ' + b.done.length + '/' + sns.length);
      apvNote_('S', strf.id);
    } catch (e) { bad.unshift(e.message); }
    b.err = bad.join(' · ');
    if (b.err) log.push('✗ ' + (b.vpn || b.wo) + ': ' + b.err);
    instSave_(b, extra);
  });
  return { ok: true, log: log };
}
function instSync_() {
  const log = [];
  (state_().inst || []).filter(b => b.strfid && b.strfst !== 'Approved').forEach(b0 => {
    const b = JSON.parse(JSON.stringify(b0));
    try { const P = strfRead_(b.strfid); log.push(b.strf + ': ' + (P.status || '?')); if (P.status && P.status !== b.strfst) { b.strfst = P.status; instSave_(b, (b.done || []).map(sn => ({ sn: sn, action: 'strfst', note: P.status, by: sysBy_('ระบบติดตั้ง'), time: new Date().toISOString() }))); } }
    catch (e) { log.push('✗ ' + b.strf + ': ' + e.message); }
  });
  return { ok: true, log: log.length ? log : ['ไม่มีงานที่ต้องเช็ค'] };
}


/* ===== the old bookmarklets, now run by the sheet (AMORN 2026-12-11: "ย้ายให้หมดเลย") ===== */
const T0_ = Date.now(), BUDGET_ = 150000;            // Apps Script stops a call at 6 min: stop early, the app calls again
const late_ = () => Date.now() - T0_ > BUDGET_;
function logLocked_(entries) {
  if (!entries.length) return;
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { for (let i = 0; i < entries.length; i += 500) log_(entries.slice(i, i + 500)); } finally { lock.releaseLock(); }
}
function strfIdByName_(name) {
  const h = crm_(CRM_A + '/stockTransfers/default/list?StockTransfersSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(name));
  crm_(CRM_A + '/stockTransfers/default/list?clearingSearch=1');
  const m = h.match(new RegExp('stockTransfers/default/details\\?id=(\\d+)[^>]*>\\s*' + reEsc_(name) + '\\s*<'));
  return m ? m[1] : '';
}

/* เช็คสถานะ STRF (รอ Approve tab): read-only */
function syncRun_() {
  const S = state_(), real = {}, by = {}, log = [], out = [], t = new Date().toISOString();
  S.items.forEach(i => real[k_(i.sn)] = i.sn);
  Object.keys(S.status).forEach(k => { const s = S.status[k]; if (s.cut && s.cutstrf && s.strfst !== 'Approved') (by[s.cutstrf] = by[s.cutstrf] || { id: s.strfid || '', sns: [] }).sns.push(real[k] || k); });
  const names = Object.keys(by);
  names.forEach((name, ni) => {
    prog_('เช็คสถานะ ' + name + ' (' + (ni + 1) + '/' + names.length + ')', ni / names.length);
    if (late_()) return;
    try {
      const id = by[name].id || strfIdByName_(name); if (!id) { log.push('✗ ' + name + ': ไม่เจอใน CRM'); return; }
      const st = strfRead_(id).status; log.push(name + ': ' + (st || '?'));
      by[name].sns.forEach(sn => out.push({ sn: sn, action: 'strfst', note: st, by: sysBy_('sync'), time: t }, { sn: sn, action: 'strfid', note: id, by: sysBy_('sync'), time: t }));
    } catch (e) { log.push('✗ ' + name + ': ' + e.message); }
  });
  logLocked_(out);
  return { ok: true, log: log.length ? log : ['ไม่มีใบที่รอ Approve'] };
}

/* รับของเข้า: STRFs to CPN1 not finished yet; after the first pull only newer than rxTop + re-read the listed ones. Read-only */
function rxRun_() {
  const S = state_(), top = S.rxTop || '', DONE = /^(Approved|Rejected|Cancel)/i, open = [];
  const P = 'StockTransfersSearchForm';
  const url = n => CRM_A + '/stockTransfers/default/list?' + form_([[P + '[anyMixedAttributes]', ''], [P + '[dynamicClauses][0][attributeIndexOrDerivedType]', 'toWarehouse'], [P + '[dynamicClauses][0][structurePosition]', '1'], [P + '[dynamicClauses][0][toWarehouse][id]', String(CPN1_[0])], [P + '[dynamicStructure]', '1']].concat(n > 1 ? [['StockTransfer_page', n]] : []));
  let newest = '', reached = false, total = 0;
  try {
    for (let n = 1; n <= 60 && !reached && !late_(); n++) {
      prog_('ค้นใบที่โอนเข้า CPN1 · หน้า ' + n, 0.4 * n / 60);
      const h = crm_(url(n));
      if (n === 1) total = +((h.match(/class="summary"[^>]*>([^<]*)/) || [])[1] || '').replace(/[^\d]/g, '') || 0;
      const rows = rows_html_(itemsTable_(h)).map(td => ({ id: ((td.join('').match(/stockTransfers\/default\/details\?id=(\d+)/) || [])[1]) || '', c: td.map(txt_) })).filter(r => r.id);
      if (!rows.length) break;
      for (const r of rows) {
        if (!newest) newest = r.c[1];
        if (top && r.c[1] <= top) { reached = true; break; }
        if (/CPN1/.test(r.c[4] || '') && !DONE.test(r.c[2] || '')) open.push({ name: r.c[1], id: r.id, status: r.c[2], from: r.c[3] });
      }
      if (n * 10 >= total) break;
    }
  } finally { crm_(CRM_A + '/stockTransfers/default/list?clearingSearch=1'); }
  (S.rx || []).forEach(x => { if (!open.some(o => o.name === x.name)) open.push({ name: x.name, id: x.id, status: x.status, from: x.from }); });
  const out = [];
  open.forEach((o, oi) => {
    prog_('อ่านใบ ' + (oi + 1) + '/' + open.length + ' · ' + o.name, 0.4 + 0.6 * oi / open.length);
    const h = crm_(CRM_A + '/stockTransfers/default/details?id=' + o.id), c = n => cell_(h, n).text;
    const items = [];
    const add = html => html.split(/<tr[\s>]/).slice(1).filter(r => /stockTransferItems\/default\/details\?id=/.test(r)).forEach(r => { const t = tds_(r); if (t.length > 5) items.push({ name: txt_(t[0]), sn: txt_(t[5]), qty: txt_(t[3]), rcv: /checked/i.test(t[2]) ? 1 : 0 }); });
    add(h);
    const pg = (h.match(/href="([^"]*StockTransferItem_page=\d+[^"]*)"/) || [])[1];
    if (pg) for (let n = 2; n < 30; n++) { const b = items.length; add(crm_(pg.replace(/&amp;/g, '&').replace(/StockTransferItem_page=\d+/, 'StockTransferItem_page=' + n))); if (items.length === b) break; }
    const cr = txt_(h).match(/Created On\s*([^|]*?)\s*by\s+([^|]+?)\s*\|/) || [];
    const D = { status: c('Status'), from: c('From Location'), date: c('Created Date'), requestor: c('Requestor'), wo: c('Workorder'), so: c('Service Order'), site: c('Site'), desc: c('Description').slice(0, 600), createdBy: (cr[2] || '').trim(), items: items };
    if (!DONE.test(D.status)) out.push(Object.assign({}, o, D, { name: o.name, id: o.id, seen: new Date().toISOString() }));
  });
  const t = new Date().toISOString(), E = (sn, action, note) => ({ sn: sn, action: action, note: note, by: sysBy_('รับของเข้า'), time: t });
  const now = out.map(x => x.name);
  logLocked_(out.map(x => E(x.name, 'rx', JSON.stringify(x))).concat((S.rx || []).filter(x => now.indexOf(x.name) < 0).map(x => E(x.name, 'rx', '')), [E('rx', 'rxat', newest > top ? newest : top)]));
  return { ok: true, log: ['ใบรอรับ ' + out.length + ' ใบ' + (reached || !top ? '' : ' (ยังค้นไม่ครบ กดอีกครั้ง)')] };
}

/* คลังปลายทางของการโอน: user types e.g. "cpn" or "rng" -> CRM warehouses that match (read-only) */
function whFind_(term) {
  if (term.length < 2) throw new Error('พิมพ์ชื่อคลังอย่างน้อย 2 ตัว');
  let l = [];
  try { l = crmJson_(CRM_A + '/warehouses/default/autoComplete?term=' + encodeURIComponent(term)).filter(w => w.id).map(w => ({ id: String(w.id), name: String(w.value || w.label || '').trim() })); } catch (e) {}
  if (!l.length) { /* fallback: the warehouse list page */
    const t = itemsTable_(crm_(CRM_A + '/warehouses/default/list?WarehousesSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(term)));
    crm_(CRM_A + '/warehouses/default/list?clearingSearch=1');
    const re = /warehouses\/default\/details\?id=(\d+)[^>]*>([^<]+)</g; let m; while ((m = re.exec(t))) if (!l.some(x => x.id === m[1])) l.push({ id: m[1], name: txt_(m[2]) });
  }
  return { ok: true, list: l.slice(0, 30) };
}
/* date the Excel was pulled: "...10-12-69.xlsx" = 10 Dec 2569 BE -> '2026-12-10'. '' when the name has no date */
function fileDate_(name) {
  const m = String(name || '').match(/(\d{1,2})-(\d{1,2})-(\d{2,4})/); if (!m) return '';
  let y = +m[3]; if (y < 100) y += y > 50 ? 2500 : 2000; if (y > 2400) y -= 543;
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}
/* CRM date "7/05/26" or "07/05/2026 10:00" -> '2026-05-07' */
function crmDay_(d) {
  const m = String(d || '').match(/(\d{1,2})\/(\d{1,2})\/(\d{2,4})/); if (!m) return '';
  let y = +m[3]; if (y < 100) y += 2000; if (y > 2400) y -= 543;
  return y + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
}
/* เช็ค CRM -> ชีต: classify every serial of the round (installed / Spare / unsure). Read-only. Runs in batches: the app calls again while more are left */
function enrichRun_(since) {
  /* one check at a time: if the phone dropped a call, that call may still be running on the server; a 2nd parallel run would fight it for the CRM login */
  const C = CacheService.getScriptCache(), busy = +(C.get('enrrun') || 0);
  if (busy && Date.now() - busy < 380000) return { ok: true, busy: true, left: -1, total: -1, errs: 0 };
  C.put('enrrun', String(Date.now()), 400);
  try { return enrichBatch_(since, C); } finally { C.remove('enrrun'); }
}
function enrichBatch_(since, C) {
  const round = currentRound_(), need = r => r.round === round && (!r.enriched_at || (since && r.enriched_at < since));
  const all = rows_(SH_ITEMS, ITEM_COLS), done0 = all.filter(r => r.round === round).length - all.filter(need).length, size = all.filter(r => r.round === round).length;
  /* serials that failed last time go to the back, so they don't eat every batch */
  const bad = JSON.parse(C.get('enrbad') || '[]'), badNow = [];
  /* AMORN 2026-12-12: an item whose latest STRF leaves CPN1 AFTER the Excel pull date was cut in between -> mark it cut */
  const rr = rows_(SH_ROUNDS, ROUND_COLS).filter(r => r.round === round).pop() || {}, pulled = rr.pulled || fileDate_(rr.file), cutNow = [];
  const S0 = pulled ? state_().status : {};
  const todo = all.filter(need).map(r => r.sn).sort((a, b) => (bad.indexOf(a) >= 0) - (bad.indexOf(b) >= 0));
  const WH = 'CPN1', cache = {}, out = [];
  const SPARE = /spare|สแปร|คืน|เก็บอุปกรณ์กลับ|เก็บกลับ|ยกเลิกใช้งาน/i, INST = /ติดตั้ง|ใช้ 2 ตัว|replace|ทดแทนตัวเสีย/i;
  /* AMORN 2026-12-11: check by STRF. Read the whole STRF once (all its serials), log its item list (strfi), then check its other serials next */
  const strfi = [];
  const strf = id => cache[id] || (cache[id] = (() => { const P = strfRead_(id);
    strfi.push({ sn: P.name, action: 'strfi', by: sysBy_('ระบบเช็ค'), time: new Date().toISOString(), note: JSON.stringify({ id: id, name: P.name, wo: P.wo, so: P.so, site: P.site, from: P.from, to: P.to, date: P.date, desc: String(P.desc || '').slice(0, 300), sns: P.sns }) });
    const rest = todo.slice(ei + 1), sib = rest.filter(x => hasSn_(P.sns, x));
    if (sib.length) todo.splice(ei + 1, rest.length, ...sib, ...rest.filter(x => !hasSn_(P.sns, x)));
    return { id: id, status: P.status, name: P.name, created: P.date, from: P.from, wo: P.wo, so: P.so, desc: P.desc }; })());
  let errs = 0, ei = 0;
  for (ei = 0; ei < todo.length; ei++) {
    const sn = todo[ei];
    if (late_()) break;
    prog_('เช็คแล้ว ' + Math.min(size, done0 + ei) + ' จาก ' + size + ' ตัว · กำลังเช็ค ' + sn, (done0 + ei) / Math.max(1, size));
    try {
      const h = crm_(CRM_A + '/warehouseManagements/default/list?WarehouseManagementsSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(sn) + '&WarehouseManagementsSearchForm%5BanyMixedAttributesScope%5D%5B%5D=identityNumber');
      const t = itemsTable_(h), hd = heads_(t), ix = n => hd.indexOf(n);
      const rows = rows_html_(t).filter(td => td.length > ix('Identity Number') && k_(txt_(td[ix('Identity Number')])) === k_(sn))
        .map(td => ({ avail: txt_(td[ix('Available')]), wh: txt_(td[ix('Warehouse')]), id: (td[ix('Stock Transfer')].match(/stockTransfers\/default\/details\?id=(\d+)/) || [])[1] || '' }));
      const latest = rows[0], ws = rows.filter(r => r.id)[0], st = ws ? strf(ws.id) : null;
      const o = { sn: sn, crm_wh: latest ? latest.wh : '', strf: st ? st.name : '', strf_date: st ? st.created : '', from: st ? st.from : '', wo: st ? st.wo : '', so: st ? st.so : '', desc: st ? st.desc.slice(0, 500) : '' };
      const desc = o.desc, set = (res, why) => { o.res = res; o.why = why; };
      if (!rows.length) set('ไม่มั่นใจ', 'ค้น Serial ในเว็บไม่เจอ');
      else if (o.crm_wh.indexOf(WH) !== 0) set('ไม่มั่นใจ', 'แถวล่าสุดในเว็บแสดง ' + o.crm_wh + ' (Available ' + latest.avail + ')');
      else if (!st) set('Spare', 'ไม่มีเลข STRF');
      else if (o.from.indexOf('BKK6') === 0) set('ไม่มั่นใจ', 'โอนมาจากคลังแผนก O&M น่าจะเป็นเครื่องมือ');
      else if (o.from.indexOf('ASSET@') === 0) { if (/ติดตั้งปลายทาง/.test(desc) && !/เปลี่ยน/.test(desc)) set('ไม่มั่นใจ', 'โอนกลับจาก ' + o.from + ' แต่ Description เขียนว่าติดตั้ง'); else set('Spare', 'โอนกลับจาก ' + o.from + ' (คืนกลับมา)'); }
      else if (SPARE.test(desc) && INST.test(desc)) set('ไม่มั่นใจ', 'Description มีทั้งติดตั้งและ Spare ในใบเดียวกัน');
      else if (SPARE.test(desc)) set('Spare', 'Description ระบุ Spare/คืน');
      else if (o.wo || o.so) set('ติดตั้ง', 'มี WO/SO ต้องใช้กับงานนี้เท่านั้น');
      else if (desc) set('ติดตั้ง', 'Description ระบุงาน');
      else set('ไม่มั่นใจ', 'STRF ไม่มี Description / WO / SO');
      if (latest && ws && latest !== ws) o.why += '; แถวล่าสุดไม่มี STRF ใช้ STRF ก่อนหน้า';
      if (pulled && st && st.from.indexOf(WH) === 0 && crmDay_(st.created) > pulled && !(S0[key_(sn)] || {}).cut) {
        const t = new Date().toISOString(), E = (a, n) => ({ sn: sn, action: a, note: n, by: sysBy_('ระบบเช็ค (ตัดหลังวันดึงไฟล์ ' + pulled + ')'), time: t });
        cutNow.push(E('cut', ''), E('cutstrf', st.name), E('strfid', st.id), E('strfst', st.status));
        o.why += '; ' + st.name + ' โอนออกจาก CPN1 วันที่ ' + crmDay_(st.created) + ' หลังวันดึงไฟล์ ' + pulled + ' จึงนับว่าตัดแล้ว';
      }
      out.push(o);
    } catch (e) { errs++; badNow.push(sn); }
    if (out.length >= 20) { const lock = LockService.getScriptLock(); lock.waitLock(30000); try { enrich_(out.splice(0)); if (strfi.length) log_(strfi.splice(0)); if (cutNow.length) log_(cutNow.splice(0)); } finally { lock.releaseLock(); } }
  }
  if (out.length || strfi.length || cutNow.length) { const lock = LockService.getScriptLock(); lock.waitLock(30000); try { if (out.length) enrich_(out); if (strfi.length) log_(strfi); if (cutNow.length) log_(cutNow); } finally { lock.releaseLock(); } }
  const still = rows_(SH_ITEMS, ITEM_COLS).filter(need).map(r => r.sn), left = still.length;
  C.put('enrbad', JSON.stringify(bad.concat(badNow).filter((x, i, a) => a.indexOf(x) === i && still.indexOf(x) >= 0).slice(0, 300)), 21600);
  return { ok: true, total: size, done: size - left, left: left, errs: errs };
}

/* ตัดของ: every item queued with "ตัดของเลย" (cutreq), grouped by WO + destination, as cut.js did:
   WO job -> STRF in the WO (customer -> ASSET@Customer; node -> ASSET@ITEL_Site + Site); no WO -> Stock Transfers > Create to the node Site.
   Reuse our own open STRF, never touch someone else's, approve once, add items (Install, 1, 1) only if Active in CPN1. Stops early near the time limit (more: true). */
const TO_SITE_ = [539, 'ASSET@ITEL_Site'];
function findSite_(text) {
  const m = String(text).match(/[A-Z]{3}-[A-Z0-9]{2,4}/); if (!m) return null;
  const list = crmJson_(CRM_A + '/sites/default/autoComplete?term=' + encodeURIComponent(m[0])).filter(s => s.id);
  let hit = list.filter(s => String(text).indexOf(String(s.value).trim()) >= 0);
  if (!hit.length && m[0] === 'CPN-CPN') hit = list.filter(s => /^CPN-CPN\s*ชุมพร/.test(String(s.value).trim())); /* AMORN 2026-12-12: CPN-CPN is always CPN-CPN ชุมพร */
  if (!hit.length) { const c = list.filter(s => String(s.value).trim().indexOf(m[0]) === 0); if (c.length === 1) hit = c; }
  hit.sort((a, b) => String(b.value).trim().length - String(a.value).trim().length);
  if (!hit.length || (hit[1] && String(hit[1].value).trim().length === String(hit[0].value).trim().length)) return null;
  return [hit[0].id, String(hit[0].value).trim()];
}
function cutRun_(only) {
  const S = state_(), real = {}, nameOf = {};
  S.items.forEach(i => { real[k_(i.sn)] = i.sn; real[k_(i.sn).replace(/^0+/, '')] = real[k_(i.sn).replace(/^0+/, '')] || i.sn; nameOf[i.sn] = i.name; });
  const groups = {}, skip = [], log = [], me = crmMe_(), NODE = /[A-Z]{3}-[A-Z0-9]{2,4}/;
  Object.keys(S.status).forEach(key => {
    const s = S.status[key], sn = real[key] || key;
    if (!s.cutreq || s.cut) return;
    if (only && !only.some(x => sameSn_(x, sn))) return;
    let wo = s.cutwo || '', dest = s.dest || ''; try { const r = JSON.parse(s.cutreq); wo = r.wo || wo; dest = r.dest || dest; } catch (e) {}
    wo = String(wo).trim().toUpperCase(); dest = String(dest).trim();
    const isW = /^WO[A-Z0-9-]+$/.test(wo), g = isW ? (dest ? wo + ' → ' + dest : wo) : NODE.test(dest) ? 'ปลายทาง ' + dest : '';
    if (!g) { skip.push(sn); return; }
    (groups[g] = groups[g] || []).push({ sn: sn, s: s, dest: dest, wo: isW ? wo : '' });
  });
  if (skip.length) log.push('✗ ข้าม ' + skip.length + ' ชิ้นที่ไม่มี WO และปลายทางไม่ใช่ Node: ' + skip.join(', '));
  let more = false;
  const gks = Object.keys(groups);
  gks.forEach((g, gi) => {
    const pg = (t, f) => prog_('ใบ ' + (gi + 1) + '/' + gks.length + ' · ' + g + ' · ' + t, (gi + f) / gks.length);
    pg('เตรียมเปิดใบ', 0);
    if (late_()) { more = true; return; }
    const items = groups[g], isWo = !!items[0].wo, wo = isWo ? items[0].wo : '', dest = items[0].dest, out = [], E = (sn, a, n) => ({ sn: sn, action: a, note: n == null ? '' : String(n), by: sysBy_('ระบบตัด'), time: new Date().toISOString() });
    try {
      let W = null, woId = '';
      if (isWo) {
        woId = woIdByName_(wo); if (!woId) throw new Error('หา ' + wo + ' ใน All Workorder ไม่เจอ (หรือเจอหลายใบ)');
        const h = crm_(CRM_A + '/workorders/default/details?id=' + woId);
        if (h.indexOf(wo) < 0) throw new Error('เปิด ' + wo + ' ใน CRM ไม่เจอ');
        W = { customer: cell_(h, 'Customer').text, so: cell_(h, 'Service Order').text };
      }
      let kind = '';
      if (NODE.test(dest)) kind = 'node'; else if (/VPN|ASSET@CUSTOMER/i.test(dest)) kind = 'customer'; /* ASSET@Customer = project jobs (e.g. WOPI...) picked in the app */
      else if (isWo && /^Node\b/i.test(W.customer)) kind = 'node'; else if (isWo && /^SO/i.test(W.so)) kind = 'customer';
      if (!kind) throw new Error('บอกไม่ได้ว่าปลายทางเป็น Node หรือลูกค้า (ปลายทาง "' + (dest || '-') + '") ไม่เดา ใส่ปลายทางในแอปก่อน');
      if (!isWo && kind !== 'node') throw new Error('ไม่มี WO และปลายทางไม่ใช่ Node');
      const site = kind === 'node' ? findSite_(NODE.test(dest) ? dest : W.customer) : null;
      if (kind === 'node' && !site) throw new Error('หา Site ของ Node ไม่เจอ หรือเจอหลายที่ จาก "' + (dest || W.customer) + '" (ไม่เดา)');
      const TO = kind === 'node' ? TO_SITE_ : TO_CUST_;
      const fits = P => P.from === CPN1_[1] && P.to === TO[1] && (isWo ? P.wo === wo : !P.wo) && (kind !== 'node' || P.site === site[1]) && P.by === me && OPEN_.indexOf(P.status) >= 0;
      let strf = null;
      const old = items.map(x => x.s).filter(s => s.cutstrf && s.strfid)[0];
      if (old) { const P = strfRead_(old.strfid); if (fits(P)) strf = { id: old.strfid, name: P.name }; else log.push(g + ': ใบ ' + old.cutstrf + ' ไม่ตรงกับปลายทางนี้ ไม่ใช้'); }
      for (let n = 1; !strf && n <= 5; n++) strfList_(n).forEach(r => { if (strf || OPEN_.indexOf(r.cells[2]) < 0 || r.cells[3] !== CPN1_[1]) return; const P = strfRead_(r.id); if (fits(P)) strf = { id: r.id, name: P.name }; });
      if (!strf) {
        strf = strfCreate_(isWo ? { wo: wo, woId: woId, from: CPN1_, to: TO, site: site, desc: null, apv: CUT_APV_, addr: true }
          : { wo: '', woId: '', from: CPN1_, to: TO_SITE_, site: site, desc: 'ติดตั้ง ' + items.map(x => nameOf[x.sn]).filter((v, i, a) => v && a.indexOf(v) === i).join(', ') + ' ที่ ' + site[1], apv: CUT_APV_, addr: false });
        log.push(g + ': เปิดใบ ' + strf.name + (kind === 'node' ? ' (Node ' + site[1] + ')' : ' (ลูกค้า)'));
      } else log.push(g + ': ใช้ใบ ' + strf.name);
      logLocked_(items.reduce((a, x) => a.concat([E(x.sn, 'cutstrf', strf.name), E(x.sn, 'strfid', strf.id)], isWo ? [E(x.sn, 'cutwo', wo)] : []), []));
      let P = strfRead_(strf.id);
      if (P.by !== me) throw new Error(strf.name + ' เปิดโดย ' + P.by + ' ห้ามแตะ');
      if (P.status === 'Initial') { crm_(CRM_A + '/stockTransfers/default/approve?id=' + strf.id); P = strfRead_(strf.id); }
      if (P.status !== 'Pending Checks') throw new Error(strf.name + ' สถานะ ' + (P.status || '?') + ' (ต้องเป็น Pending Checks)');
      const bad = [];
      items.forEach((x, xi) => {
        pg((P.name || '') + ' · ใส่ของ ' + (xi + 1) + '/' + items.length + ' · ' + x.sn, 0.3 + 0.7 * xi / items.length);
        if (hasSn_(P.sns, x.sn)) return;
        if (late_()) { more = true; return; }
        try {
          const A = assetWhere_(x.sn);
          if (A.wh !== CPN1_[1]) throw new Error('ตอนนี้อยู่ที่ ' + A.wh + ' ไม่ใช่ CPN1');
          if (A.avail && A.avail !== '1') throw new Error('Available = ' + A.avail);
          retAddItem_(strf.id, strf.name, A.wmId, 'Install');
        } catch (e) { bad.push(x.sn + ': ' + e.message); }
      });
      P = strfRead_(strf.id);
      const really = items.filter(x => hasSn_(P.sns, x.sn));
      really.forEach(x => out.push(E(x.sn, 'cut'), E(x.sn, 'cutstrf', strf.name), E(x.sn, 'strfid', strf.id), E(x.sn, 'strfst', P.status), E(x.sn, 'cutreq', '')));
      logLocked_(out);
      apvNote_('S', strf.id);
      log.push((bad.length ? '✗ ' : '✓ ') + g + ' → ' + strf.name + ': ใส่ของแล้ว ' + really.length + '/' + items.length + (bad.length ? ' · ' + bad.join(' · ') : ''));
    } catch (e) { log.push('✗ ' + g + ': หยุด · ' + e.message); }
  });
  if (!Object.keys(groups).length && !skip.length) log.push('ไม่มีคำสั่งตัดที่รออยู่');
  return { ok: true, log: log, more: more };
}


/* ---- โอนระหว่างคลัง (taught by AMORN 2026-12-14): CPN1 -> another warehouse, SAP 311, one sheet per doc.
   With a WO: open the STRF in that WO; without: Stock Transfers > Create. Approvers come from the two warehouses.
   Description: "โอนของจาก <from> ไป <to>" then one line per item "<name> <number> <qty unit>".
   Approve once (Initial -> Pending Checks), then each item from CPN1 stock (SAP Stock OnHand = a Goods Movement row):
   Request = qty transferred, Reason = picked in the app, item Description blank. Cable only as a whole piece. */
const XF_SAP_ = '311_STRF_Between_StorageLocation';
function xferAll_() { return state_().xfer || []; }
function xfSave_(t) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { log_([{ sn: t.id, action: 'xfer', note: JSON.stringify(t), by: sysBy_('ระบบโอนคลัง'), time: new Date().toISOString() }]); } finally { lock.releaseLock(); }
}
const xfNo_ = (sh, l) => sh === 'ZOFC' ? l.drum : sh === 'ZASS' ? l.sn : l.code;
function xfDesc_(t) { return ['โอนของจาก ' + t.from + ' ไป ' + t.to.name].concat((t.lines || []).map(l => [l.name, xfNo_(t.sheet, l), l.qty + ' ' + (l.unit || '')].filter(Boolean).join(' ').trim())).join('\n'); }
/* Goods Movement rows of a search, all pages (max 20) */
function xfGmRows_(q) {
  const rows = [];
  for (let pg = 1; pg <= 20; pg++) { const P = gmPage_(q, pg); P.rows.forEach(r => { if (!rows.some(x => x.gm === r.gm)) rows.push(r); }); if (P.rows.length < 10 || pg * 10 >= P.total) break; }
  crm_(CRM_A + '/goodsMovements/default/list?clearingSearch=1');
  return rows;
}
/* the CPN1 stock row (gm id) of one line; never guesses: ZOFC = drum + ML piece, ZASS = serial, ZSPA = name + code with enough Available */
function xfGm_(sh, l, used) {
  if (sh === 'ZOFC' || sh === 'ZASS') {
    const id = String(xfNo_(sh, l) || '').trim(); if (!id) throw new Error('ไม่มี' + (sh === 'ZOFC' ? 'เลขดรัม' : ' Serial'));
    let c = cabStock_(xfGmRows_(id).filter(r => sameSn_(r.drum, id)), used);
    const m = sh === 'ZOFC' && String(l.ml || '').match(/(\d+)\s*-\s*(\d+)/);
    if (m) { const lo = Math.min(+m[1], +m[2]), hi = Math.max(+m[1], +m[2]); c = c.filter(r => r.lo === lo && r.hi === hi); }
    if (c.length !== 1) throw new Error('เจอ ' + c.length + ' ชิ้นใน CPN1 ที่ตรงกับ ' + id + (m ? ' ML ' + l.ml : '') + ' (ต้องเจอ 1) ไม่เดา');
    return c[0].gm;
  }
  const rows = xfGmRows_(l.name).filter(r => r.wh === 'CPN1' && r.avail >= +l.qty && !used[r.gm]);
  for (let i = 0; i < Math.min(rows.length, 5); i++) {
    const G = crmJson_(CRM_A + '/goodsMovements/default/GetGoodsMovementDataForAutoComplete?id=' + rows[i].gm);
    const PT = crmJson_(CRM_A + '/stockTransferItems/default/GetProductTemplateData?id=' + G.productTemplate_id);
    if (l.code && k_(PT.stockTransferItemCode) === k_(l.code)) return rows[i].gm;
  }
  throw new Error('หา ' + (l.code || '') + ' ' + l.name + ' ใน CPN1 ที่มีพอ ' + l.qty + ' ไม่เจอ (เจอชื่อตรง ' + rows.length + ' แถว)');
}
/* item rows now in an STRF (all pages) */
function xfItemCount_(id) {
  const ids = {}, add = h => h.split(/<tr[\s>]/).slice(1).forEach(r => { const m = r.match(/stockTransferItems\/default\/details\?id=(\d+)/); if (m) ids[m[1]] = 1; });
  const h = crm_(CRM_A + '/stockTransfers/default/details?id=' + id); add(h);
  const pg = (h.match(/href="([^"]*StockTransferItem_page=\d+[^"]*)"/) || [])[1];
  if (pg) for (let n = 2; n < 30; n++) { const before = Object.keys(ids).length; add(crm_(pg.replace(/&amp;/g, '&').replace(/^https?:\/\/[^/]+/, '').replace(/StockTransferItem_page=\d+/, 'StockTransferItem_page=' + n))); if (Object.keys(ids).length === before) break; }
  return Object.keys(ids).length;
}
/* what CRM fills for this stock row, checked against the line (whole cable piece, same serial, same code) */
function xfCheck_(sh, l, gm) {
  const G = crmJson_(CRM_A + '/goodsMovements/default/GetGoodsMovementDataForAutoComplete?id=' + gm);
  const PT = crmJson_(CRM_A + '/stockTransferItems/default/GetProductTemplateData?id=' + G.productTemplate_id);
  if (sh === 'ZOFC' && num_(G.quantity) !== +l.qty) throw new Error('ท่อนนี้ยาว ' + G.quantity + ' ไม่ใช่ ' + l.qty + ' (สายโอนได้ทั้งท่อนเท่านั้น ตัดแบ่งก่อน)');
  if (sh === 'ZASS' && !sameSn_(G.sapSupplierBatchNo, l.sn)) throw new Error('Serial ใน CRM คือ ' + G.sapSupplierBatchNo + ' ไม่ใช่ ' + l.sn);
  if (l.code && PT.stockTransferItemCode && k_(PT.stockTransferItemCode) !== k_(l.code)) throw new Error('รหัสใน CRM คือ ' + PT.stockTransferItemCode + ' ไม่ใช่ ' + l.code);
  return { G: G, PT: PT };
}
function xfAddItem_(strfId, sh, l, gm, reason) {
  const path = CRM_A + '/stockTransferItems/default/createFromRelation?relationAttributeName=stockTransfer&relationModelId=' + strfId + '&relationModuleId=stockTransfers&redirectUrl=' + encodeURIComponent(CRM_A + '/stockTransfers/default/details?id=' + strfId);
  const h = crm_(path); if (!csrf_(h)) throw new Error('เปิดฟอร์มใส่ของไม่ได้');
  const C = xfCheck_(sh, l, gm), G = C.G, PT = C.PT;
  const pairs = formPairs_(h), v = {
    'StockTransferItem[goodsMovement][id]': gm, 'StockTransferItem[identityNumber]': G.sapSupplierBatchNo || '', 'StockTransferItem[sapBatch]': G.sapBatchNumber || '',
    'StockTransferItem[productTemplate][id]': G.productTemplate_id, 'StockTransferItem[requestQuantity]': l.qty, 'StockTransferItem[reason][value]': reason,
    'StockTransferItem[suppliedQuantity]': G.quantity, 'StockTransferItem[receivedQuantity]': G.quantity,
    'StockTransferItem[suppliedMark1]': G.mark1 || 0, 'StockTransferItem[suppliedMark2]': G.mark2 || 0, 'StockTransferItem[receivedMark1]': G.mark1 || 0, 'StockTransferItem[receivedMark2]': G.mark2 || 0,
    'StockTransferItem[name]': PT.stockTransferItemName, 'StockTransferItem[code]': PT.stockTransferItemCode, 'StockTransferItem[unit]': PT.stockTransferItemUnit, 'StockTransferItem[description]': '' };
  /* name boxes beside the id fields: fill when the form has them */
  [['StockTransferItem_goodsMovement_name', G.name], ['StockTransferItem_productTemplate_name', G.productTemplate_name], ['StockTransferItem_stockTransfer_name', null]].forEach(([k, x]) => { if (x != null && pairs.some(p => p[0] === k)) v[k] = x; });
  const r = crm_(path, { method: 'post', payload: form_(setPairs_(pairs, v).concat([['save', 'save']])) });
  const e = ferr_(r); if (e) throw new Error('บันทึกของไม่ผ่าน: ' + e);
}
/* run one saved transfer: open (or reuse our own) STRF, approve once, add each line; progress saved after every line so a retry never adds twice */
function xferRun_(id) {
  const t0 = xferAll_().filter(x => x.id === id)[0]; if (!t0) throw new Error('ไม่เจอใบโอนนี้ในชีต');
  const t = JSON.parse(JSON.stringify(t0)), log = [], me = crmMe_(), lines = t.lines || [], nm = t.sheet + ' → ' + (t.to && t.to.name || '');
  t.done = t.done || []; t.err = '';
  const pg = (x, f) => prog_(nm + ' · ' + x, f);
  try {
    if (!t.to || !t.to.id) throw new Error('ไม่มีคลังปลายทาง');
    if (RET_RS_.indexOf(t.reason) < 0) throw new Error('ยังไม่ได้เลือก Reason ในแอป');
    if (['ZASS', 'ZSPA', 'ZOFC'].indexOf(t.sheet) < 0) throw new Error('ชีต ' + t.sheet + ' ไม่รู้จัก');
    if (t.strfst && OPEN_.indexOf(t.strfst) < 0) throw new Error((t.strf || '') + ' สถานะ ' + t.strfst + ' แก้ไม่ได้แล้ว');
    const wo = String(t.wo || '').trim().toUpperCase(), woId = wo ? woIdByName_(wo) : '';
    if (wo && !woId) throw new Error('หา ' + wo + ' ใน All Workorder ไม่เจอ (หรือเจอหลายใบ)');
    if (wo && crm_(CRM_A + '/workorders/default/details?id=' + woId).indexOf(wo) < 0) throw new Error('เปิด ' + wo + ' ใน CRM ไม่เจอ');
    /* 0. find every line in CPN1 stock first: nothing is opened in CRM while a line does not fit */
    const used = {}, gms = {}, pre = [];
    lines.forEach((l, i) => {
      if (t.done.indexOf(l.k) >= 0) return;
      pg('เช็คของ ' + (i + 1) + '/' + lines.length + ' · ' + l.name, 0.15 * i / lines.length);
      try { const gm = xfGm_(t.sheet, l, used); used[gm] = 1; xfCheck_(t.sheet, l, gm); gms[l.k] = gm; } catch (e) { pre.push((xfNo_(t.sheet, l) || l.name) + ': ' + e.message); }
    });
    if (pre.length) throw new Error((t.strf ? 'ยังไม่ใส่ของ' : 'ยังไม่เปิดใบ') + ' เพราะ ' + pre.join(' · '));
    /* 1. our own STRF from an earlier run, else a new one */
    let strf = null;
    if (t.strfid) { const P = strfRead_(t.strfid); if (P.by !== me) throw new Error(t.strf + ' เปิดโดย ' + P.by + ' ห้ามแตะ'); if (OPEN_.indexOf(P.status) < 0) throw new Error(t.strf + ' สถานะ ' + P.status + ' แก้ไม่ได้แล้ว'); strf = { id: t.strfid, name: P.name }; log.push(nm + ': ใช้ใบ ' + P.name); }
    else {
      pg('เปิดใบ STRF', 0.05);
      strf = strfCreate_({ wo: wo, woId: woId, from: CPN1_, to: [t.to.id, t.to.name], desc: xfDesc_(t), apv: null, addr: false, sap: XF_SAP_ });
      t.strf = strf.name; t.strfid = strf.id; xfSave_(t); log.push(nm + ': เปิดใบ ' + strf.name);
    }
    /* 2. approve once */
    let P = strfRead_(strf.id);
    if (P.by !== me) throw new Error(strf.name + ' เปิดโดย ' + P.by + ' ห้ามแตะ');
    if (P.status === 'Initial') { crm_(CRM_A + '/stockTransfers/default/approve?id=' + strf.id); P = strfRead_(strf.id); }
    t.strfst = P.status;
    if (P.status !== 'Pending Checks') throw new Error(strf.name + ' สถานะ ' + (P.status || '?') + ' (ต้องเป็น Pending Checks)');
    /* 3. items */
    const bad = [];
    lines.forEach((l, i) => {
      if (t.done.indexOf(l.k) >= 0) return;
      pg(strf.name + ' · ใส่ของ ' + (i + 1) + '/' + lines.length + ' · ' + l.name, 0.2 + 0.8 * i / lines.length);
      try {
        const gm = gms[l.k];
        const n0 = xfItemCount_(strf.id);
        xfAddItem_(strf.id, t.sheet, l, gm, t.reason);
        if (xfItemCount_(strf.id) !== n0 + 1) throw new Error('บันทึกแล้วไม่ขึ้นในใบ ให้เช็คใน CRM ก่อนกดซ้ำ');
        t.done.push(l.k); xfSave_(t);
      } catch (e) { bad.push((xfNo_(t.sheet, l) || l.name) + ': ' + e.message); }
    });
    P = strfRead_(strf.id); t.strfst = P.status;
    if (P.apv.some(x => /Super User/i.test(x))) bad.push('ผู้อนุมัติยังมี Super User: ' + P.apv.join(' / '));
    log.push(nm + ' → ' + strf.name + ': ใส่ของแล้ว ' + t.done.length + '/' + lines.length);
    t.err = bad.join(' · ');
    apvNote_('S', strf.id);
  } catch (e) { t.err = e.message + (t.err ? ' · ' + t.err : ''); }
  if (t.err) log.push('✗ ' + nm + ': ' + t.err);
  xfSave_(t);
  return { ok: true, log: log };
}

/* ค้นหาเลข WO (read-only, AMORN 2026-12-14): the WO's details + its STRF / REQ / RET docs (no serials).
   Rows are read from the WO page's related boxes; each box pages 10 rows (pager link ..._page=N), so later pages are read too. */
/* a WO name -> id. WO2612-218340: the id is the number after "-". Other names (e.g. WOPI0127) are found in All Workorders (listAll),
   AMORN 2026-12-14: the normal Workorders list does not show them. Only an exact name match counts. */
function woIdByName_(wo) {
  const m = wo.match(/^WO\d{4}-(\d+)$/); if (m) return m[1];
  const h = crm_(CRM_A + '/workorders/default/listAll?WorkordersSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(wo));
  crm_(CRM_A + '/workorders/default/listAll?clearingSearch=1');
  const ids = [], re = /workorders\/default\/details\?id=(\d+)[^>]*>\s*([^<]+?)\s*</g; let x;
  while ((x = re.exec(h))) if (k_(x[2]) === k_(wo) && ids.indexOf(x[1]) < 0) ids.push(x[1]);
  return ids.length === 1 ? ids[0] : '';
}
function woFind_(wo) {
  const id = woIdByName_(wo); if (!id) return { ok: true, sn: wo, found: false };
  const h = crm_(CRM_A + '/workorders/default/details?id=' + id);
  if (h.toUpperCase().indexOf(wo) < 0) return { ok: true, sn: wo, found: false };
  const c = n => cell_(h, n).text, docs = [], seen = {};
  const take = (html, re, kind) => html.split(/<tr[\s>]/).slice(1).forEach(r => {
    const m = r.match(re); if (!m || seen[kind + m[1]]) return; seen[kind + m[1]] = 1;
    const name = txt_(m[2]), t = tds_(r).map(txt_).filter(x => x && x !== name);
    docs.push({ k: kind === 'S' ? 'STRF' : /^RET/i.test(name) ? 'RET' : 'REQ', id: m[1], name: name, info: t.join(' · ') });
  });
  [[/stockTransfers\/default\/details\?id=(\d+)[^>]*>\s*(STRF[^<\s]+)\s*</, 'S', 'StockTransfer_page'], [/materialsControls\/default\/details\?id=(\d+)[^>]*>\s*((?:REQ|RET)[^<\s]+)\s*</, 'M', 'MaterialsControl_page']].forEach(([re, kind, pk]) => {
    take(h, re, kind);
    const pre = new RegExp('href="([^"]*' + pk + '=(\\d+)[^"]*)"', 'g'); let m, link = '', last = 1;
    while ((m = pre.exec(h))) if (+m[2] > last) { last = +m[2]; link = m[1]; }
    if (link) for (let pg = 2; pg <= Math.min(last, 20); pg++) take(crm_(link.replace(/&amp;/g, '&').replace(/^https?:\/\/[^/]+/, '').replace(new RegExp(pk + '=\\d+'), pk + '=' + pg)), re, kind);
  });
  return { ok: true, sn: wo, found: true, isWo: true, wo: { id: id, name: wo, status: c('Status'), cat: c('Category'), so: c('Service Order'), customer: c('Customer'), desc: c('Description').slice(0, 600), docs: docs } };
}

/* ค้นหา SN (read-only): where it is now (Active row), its movement rows, and the STRF that put it there */
function crmFind_(sn) {
  if (!sn) throw new Error('ไม่มี Serial');
  if (/^WO[A-Z0-9-]+$/i.test(sn)) { const r = woFind_(sn.toUpperCase()); if (r.found) return r; } /* search by WO number (AMORN 2026-12-14); not found -> try as a serial */
  if (/^STRF-\d{6}-\d+$/i.test(sn)) { /* search by STRF number (AMORN 2026-12-12): the STRF and its item list */
    const id = strfIdByName_(sn.toUpperCase()); if (!id) return { ok: true, sn: sn, found: false };
    const P = strfRead_(id);
    return { ok: true, sn: sn, found: true, isStrf: true, name: '', now: null, rows: [], strf: { id: id, name: P.name, status: P.status, from: P.from, to: P.to, wo: P.wo, so: P.so, site: P.site, desc: P.desc, date: P.date, by: P.by, sns: P.sns } };
  }
  const h = crm_(CRM_A + '/warehouseManagements/default/list?WarehouseManagementsSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(sn) + '&WarehouseManagementsSearchForm%5BanyMixedAttributesScope%5D%5B%5D=identityNumber');
  const t = itemsTable_(h), hd = heads_(t), ix = n => hd.indexOf(n);
  if (ix('Identity Number') < 0) throw new Error('ค้นใน Asset Managements ไม่ได้');
  const rows = rows_html_(t).filter(td => td.length > ix('Identity Number') && sameSn_(txt_(td[ix('Identity Number')]), sn)).map(td => ({
    name: txt_(td[ix('Name')]), wh: txt_(td[ix('Warehouse')]), qty: txt_(td[ix('Update Qty.')]), strf: txt_(td[ix('Stock Transfer')]),
    strfId: (td[ix('Stock Transfer')].match(/[?&]id=(\d+)/) || [])[1] || '', date: txt_(td[ix('Created Date Time')]), active: /checked/i.test(td[ix('Active')]), circuit: txt_(td[ix('Circuit Id')]) }));
  if (!rows.length) return { ok: true, sn: sn, found: false };
  const act = rows.filter(r => r.active)[0] || null;
  let strf = null;
  if (act && act.strfId) { const P = strfRead_(act.strfId); strf = { id: act.strfId, name: P.name, status: P.status, from: P.from, to: P.to, wo: P.wo, so: P.so, site: P.site, desc: P.desc, date: P.date, by: P.by, sns: P.sns }; }
  return { ok: true, sn: sn, found: true, name: rows[0].name, now: act ? { wh: act.wh, circuit: act.circuit, date: act.date } : null, strf: strf, rows: rows.slice(0, 12) };
}

/* =====================================================================
 * ตัดสายเคเบิล (taught by AMORN 2026-12-12, demo REQ2612-00472194 / RET2612-00472195, drum CPN12-009)
 * Cable is cut by mark length (ML) in Materials Controls: REQ (Z01) takes a piece into a WO, RET (Z02) gives pieces back.
 * A job = one piece in CPN1 stock + the uses typed in the app [{wo, lo, hi}]. Plan (cabPlan_):
 *   wave 1: REQ the whole piece into the WO of the top use;
 *   wave 2: RET from that WO every range that is not its own (other jobs' ranges + unused gaps), one RET, one line per range;
 *   wave 3: REQ each returned range into its own WO (one REQ per WO).
 * A wave starts only when every earlier doc is Approved (other people approve) and, for wave 3, the pieces show in stock.
 * The app calls crm_cab_run every minute while the ตัดสาย page is open (AMORN: no time trigger).
 * After a doc is made, the server presses Approve twice with AMORN's own login (AMORN asked); the next 2 approvals are other people.
 * ===================================================================== */
const CAB_CONTRACTORS_ = { '3383': 'ห้างหุ้นส่วนจำกัด ปรีดิยาธร เทเลคอม' };
const CAB_OK_ST_ = ['Initial', 'Pending Confirmation', 'Pending Verification', 'Pending Approval', 'Approved'];
const CAB_MT_ = { REQ: 'Z01_REQ_for_Project', RET: 'Z02_RET_for_Project' };
function cabAll_() { return state_().cab || []; }
function cabSave_(b) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { log_([{ sn: b.id, action: 'cab', note: JSON.stringify(b), by: sysBy_('ระบบตัดสาย'), time: new Date().toISOString() }]); } finally { lock.releaseLock(); }
}
const num_ = s => Number(String(s || '').replace(/[,\s]/g, '')) || 0;
/* one page of Goods Movements for a search ('%' = contains); 10 rows a page, newest first; summary "N result(s)" */
function gmPage_(q, pg) {
  const h = crm_(CRM_A + '/goodsMovements/default/list?GoodsMovementsSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent('%' + q) + (pg > 1 ? '&GoodsMovement_page=' + pg : ''));
  const total = num_((h.match(/class="summary"[^>]*>\s*([\d,]+)\s*result/) || [])[1]);
  const t = itemsTable_(h); if (!t) return { rows: [], total: total };
  const hd = heads_(t), ix = n => hd.indexOf(n);
  if (ix('Mark Length') < 0 || ix('Serials / Drum No') < 0 || ix('SAP Batch') < 0) throw new Error('ตาราง Goods Movements หน้าตาเปลี่ยน');
  const rows = rows_html_(t).map(td => ({ gm: (td.join('').match(/goodsMovements\/default\/details\?id=(\d+)/) || [])[1] || '', doc: txt_(td[ix('SAP Material Document')]), name: txt_(td[ix('Name')]),
    qty: num_(txt_(td[ix('Quantity')])), avail: num_(txt_(td[ix('Available')])), wh: txt_(td[ix('WareHouse')]), date: txt_(td[ix('Created Date Time')]), batch: txt_(td[ix('SAP Batch')]),
    drum: txt_(td[ix('Serials / Drum No')]), ml: txt_(td[ix('Mark Length')]), active: /checked/i.test(td[ix('Active')] || '') })).filter(r => r.gm);
  rows.forEach(r => { const m = r.ml.match(/(\d+)\s*-\s*(\d+)/); r.lo = m ? Math.min(+m[1], +m[2]) : 0; r.hi = m ? Math.max(+m[1], +m[2]) : 0; });
  return { rows: rows, total: total };
}
/* every movement (in + out) of the drums matching what was typed (e.g. last 4 characters).
   A short text matches thousands of rows (SAP docs etc.), so: 1) newest 50 rows -> which drums end/contain it; 2) each drum read in full */
function cabFind_(q) {
  q = String(q || '').trim(); if (q.length < 3) throw new Error('พิมพ์อย่างน้อย 3 ตัว');
  const Q = q.toUpperCase(), drums = [];
  for (let pg = 1; pg <= 5 && drums.length < 5; pg++) {
    const P = gmPage_(q, pg);
    P.rows.forEach(r => { if (r.drum && r.drum.toUpperCase().indexOf(Q) >= 0 && drums.indexOf(r.drum) < 0) drums.push(r.drum); });
    if (P.rows.length < 10 || pg * 10 >= P.total) break;
  }
  const rows = [];
  drums.slice(0, 5).forEach(d => {
    for (let pg = 1; pg <= 20; pg++) {
      const P = gmPage_(d, pg);
      P.rows.forEach(r => { if (r.drum === d && !rows.some(x => x.gm === r.gm)) rows.push(r); });
      if (P.rows.length < 10 || pg * 10 >= P.total) break;
    }
  });
  crm_(CRM_A + '/goodsMovements/default/list?clearingSearch=1');
  return rows;
}
/* pieces still in CPN1: every in (+) has its out (-) with the same SAP Batch (AMORN taught 2026-12-12);
   group CPN1 rows by batch (or drum+ML when no batch), a group that adds up to more than 0 is a piece left; skip gm in 'skip' */
function cabStock_(rows, skip) {
  const g = {}, order = [];
  rows.filter(r => r.wh === 'CPN1').forEach(r => { const k = r.batch ? 'b' + r.batch : 'm' + r.drum + '|' + r.lo + '-' + r.hi; if (!g[k]) { g[k] = { sum: 0, pos: null }; order.push(k); } g[k].sum += r.qty; if (r.qty > 0 && !g[k].pos) g[k].pos = r; });
  return order.filter(k => g[k].sum > 0 && g[k].pos && !(skip && skip[g[k].pos.gm])).map(k => Object.assign({}, g[k].pos, { avail: g[k].sum }));
}
/* pieces our own open cable jobs already take (CRM shows the out (-) only after the SAP sync) */
function cabBusyGm_() {
  const o = {}; cabAll_().filter(b => b.started && !b.done).forEach(b => { o[b.gm] = 1; (b.steps || []).forEach(s => s.kind === 'REQ' && (s.pieces || []).forEach(p => { if (p.gm) o[p.gm] = 1; })); });
  return o;
}
/* split a job into docs; throws when the uses don't fit the piece */
function cabPlan_(b) {
  const lo = +b.lo, hi = +b.hi;
  const uses = (b.uses || []).map(u => ({ wo: String(u.wo).trim().toUpperCase(), lo: Math.min(+u.lo, +u.hi), hi: Math.max(+u.lo, +u.hi) })).sort((x, y) => y.hi - x.hi);
  if (!uses.length) throw new Error('ยังไม่มีงานใช้สาย');
  uses.forEach(u => { if (!/^WO\w*-\d+$/.test(u.wo)) throw new Error('เลข WO ไม่ถูก: ' + u.wo); if (u.lo >= u.hi || u.lo < lo || u.hi > hi) throw new Error(u.wo + ' ML ' + u.lo + '-' + u.hi + ' อยู่นอกท่อน ' + lo + '-' + hi); });
  for (let i = 1; i < uses.length; i++) if (uses[i].hi > uses[i - 1].lo) throw new Error('ML ซ้อนกัน: ' + uses[i - 1].wo + ' กับ ' + uses[i].wo);
  /* same WO + touching ranges = one piece (AMORN 2026-12-12) */
  const segs = [];
  uses.forEach(u => { const p = segs[segs.length - 1]; if (p && p.wo === u.wo && p.lo === u.hi) p.lo = u.lo; else segs.push({ wo: u.wo, lo: u.lo, hi: u.hi }); });
  /* unused gaps go back to stock */
  const all = []; let top = hi;
  segs.forEach(s => { if (s.hi < top) all.push({ wo: '', lo: s.hi, hi: top }); all.push(s); top = s.lo; });
  if (top > lo) all.push({ wo: '', lo: lo, hi: top });
  const w1 = segs[0].wo;
  if (all.length === 1) return [{ wave: 1, kind: 'REQ', wo: w1, pieces: [{ lo: lo, hi: hi, gm: b.gm }] }];
  const steps = [{ wave: 1, kind: 'REQ', wo: w1, pieces: [{ lo: lo, hi: hi, gm: b.gm }] }];
  /* the first WO keeps only its top piece; everything else goes back, also a later piece of the same WO with other WOs' pieces in between (AMORN 2026-12-12): it is REQ'd again in wave 3 */
  const back = all.filter(s => s !== segs[0]);
  /* at most 10 lines a doc: the doc page shows 10 item rows, more could not be counted (a line could be added twice) */
  for (let i = 0; i < back.length; i += 10) steps.push({ wave: 2, kind: 'RET', wo: w1, pieces: back.slice(i, i + 10).map(s => ({ lo: s.lo, hi: s.hi, to: s.wo })) });
  const others = []; back.forEach(s => { if (s.wo && others.indexOf(s.wo) < 0) others.push(s.wo); });
  others.forEach(w => { const ps = back.filter(s => s.wo === w).map(s => ({ lo: s.lo, hi: s.hi })); for (let i = 0; i < ps.length; i += 10) steps.push({ wave: 3, kind: 'REQ', wo: w, pieces: ps.slice(i, i + 10) }); });
  return steps;
}
/* the whole form as name/value pairs, so fields we don't know keep what CRM put there */
function formPairs_(h) {
  const f = (h.match(/<form[^>]*id="edit-form"[\s\S]*?<\/form>/) || [])[0]; if (!f) throw new Error('ไม่เจอฟอร์มในหน้า CRM');
  const out = [], at = (tag, a) => { const m = tag.match(new RegExp('\\s' + a + '="([^"]*)"')); return m ? m[1].replace(/&amp;/g, '&').replace(/&quot;/g, '"').replace(/&#0?39;/g, "'").replace(/&lt;/g, '<').replace(/&gt;/g, '>') : null; };
  let m; const re = /<input\b[^>]*>|<textarea\b[^>]*>([\s\S]*?)<\/textarea>|<select\b[^>]*>([\s\S]*?)<\/select>/g;
  while ((m = re.exec(f))) {
    const tag = m[0].slice(0, m[0].indexOf('>') + 1), name = at(tag, 'name'); if (!name) continue;
    if (/^<input/.test(tag)) { const ty = (at(tag, 'type') || 'text').toLowerCase(); if (['submit', 'button', 'file', 'image', 'reset'].indexOf(ty) >= 0) continue; if ((ty === 'checkbox' || ty === 'radio') && !/\schecked/.test(tag)) continue; const val = at(tag, 'value') || ''; if (/\$\{/.test(val)) continue; /* page-script templates such as filesIds[]=${id} are not real fields */ out.push([name, val]); }
    else if (/^<textarea/.test(tag)) out.push([name, txt_(m[1] || '')]);
    else { const ops = m[2] || '', sel = ops.match(/<option[^>]*selected[^>]*>/) || ops.match(/<option[^>]*>/); out.push([name, sel ? (at(sel[0], 'value') || '') : '']); }
  }
  return out;
}
function setPairs_(pairs, vals) {
  const miss = Object.keys(vals).filter(k => !pairs.some(p => p[0] === k));
  if (miss.length) throw new Error('ฟอร์ม CRM ไม่มีช่อง ' + miss.join(', ') + ' (ฟอร์มเปลี่ยน ไม่กล้าบันทึก)');
  return pairs.map(p => Object.prototype.hasOwnProperty.call(vals, p[0]) ? [p[0], vals[p[0]]] : p);
}
const ferr_ = r => {
  const e = (r.match(/class="errorSummary"[\s\S]*?<\/div>/) || [])[0]; if (e) return txt_(e);
  const m = []; const re = /class="errorMessage"[^>]*>([\s\S]*?)<\/div>/g; let x; while ((x = re.exec(r))) { const t = txt_(x[1]); if (t) m.push(t); }
  if (m.length) return m.join(' · ');
  return /id="edit-form"/.test(r) ? 'CRM ไม่บันทึก (ยังอยู่หน้าฟอร์ม): ' + txt_((r.match(/<form[^>]*id="edit-form"[\s\S]{0,3000}/) || [''])[0]).slice(0, 300) : '';
};
const woId_ = wo => { const id = woIdByName_(String(wo).trim().toUpperCase()); if (!id) throw new Error('หา ' + wo + ' ใน All Workorder ไม่เจอ (หรือเจอหลายใบ)'); return id; };
function mcIdsOnWo_(woId) {
  /* the WO page's Materials Controls box: 10 docs a page, oldest first, so a new doc is on the LAST page (WO 218337 has 2 pages) */
  const box = h => { const i = h.indexOf('MaterialsControlsForWorkorderRelatedListView'); if (i < 0) return null; const k = h.indexOf('class="keys"', i); return h.slice(i, k < 0 ? h.length : h.indexOf('</div>', k)); };
  const h = crm_(CRM_A + '/workorders/default/details?id=' + woId), b1 = box(h);
  if (b1 == null) throw new Error('อ่านกล่อง Materials Controls ในหน้า WO ไม่ได้');
  const o = {}, take = b => { const re = /materialsControls\/default\/details\?id=(\d+)[^>]*>\s*((?:REQ|RET)[^<\s]+)\s*</g; let m; while ((m = re.exec(b))) o[m[1]] = m[2]; };
  take(b1);
  const last = (b1.match(/<li class="last[^"]*"><a href="([^"]*MaterialsControl_page=(\d+))"/) || []);
  if (last[1]) for (let pg = 2; pg <= Math.min(+last[2], 20); pg++) {
    const b = box(crm_(last[1].replace(/&amp;/g, '&').replace(/^https?:\/\/[^/]+/, '').replace(/MaterialsControl_page=\d+/, 'MaterialsControl_page=' + pg)));
    if (b == null) throw new Error('อ่านหน้า ' + pg + ' ของกล่อง Materials Controls ไม่ได้'); take(b);
  }
  return o;
}
function mcRead_(id) {
  const h = crm_(CRM_A + '/materialsControls/default/details?id=' + id), c = n => cell_(h, n).text;
  const lines = h.split(/<tr[\s>]/).slice(1).filter(r => /billofMaterials\/default\/details\?id=/.test(r)).length;
  const apv = (h.match(/href="([^"]*materialsControls\/default\/approve[^"]*)"/) || [])[1] || '';
  const by = (txt_(h).match(/Created On[^|]*?by\s+([^|]+?)\s*\|/) || [])[1] || '';
  if (!c('Status')) throw new Error('อ่านสถานะใบ id ' + id + ' ใน CRM ไม่ได้ (หน้าตาเปลี่ยน?)');
  return { more: /_page=\d/.test(h), name: c('Name'), status: c('Status'), type: c('Sap Movement Type'), doc: c('SAP Material Document'), wo: c('Work Order') || c('Workorder'), lines: lines, apv: apv.replace(/&amp;/g, '&'), by: by.trim() };
}
function mcApprove_(id, P) {
  if (!P.apv) throw new Error((P.name || id) + ' ไม่มีปุ่ม Approve ให้กด (สถานะ ' + (P.status || '?') + ')');
  crm_(P.apv.replace(/^https?:\/\/[^/]+/, ''));
  return mcRead_(id);
}
/* new REQ/RET header in a WO; returns {id, name} */
function mcCreate_(kind, wo, contractor, before) {
  const woId = woId_(wo);
  const path = CRM_A + '/materialsControls/default/createFromRelation?relationAttributeName=workorder&relationModelId=' + woId + '&relationModuleId=workorders&redirectUrl=' + encodeURIComponent(CRM_A + '/workorders/default/details?id=' + woId);
  const h = crm_(path); if (!csrf_(h)) throw new Error('เปิดฟอร์ม ' + kind + ' ใน ' + wo + ' ไม่ได้');
  const W = crmJson_(CRM_A + '/materialsControls/default/GetWorkorderDataToAutoComplete?id=' + woId);
  const sup = W.workorder_supervisor_id || 1397, supName = W.workorder_supervisor || W.workorder_supervisor_name || (String(sup) === '1397' ? RET_REQ_[1] : '');
  before = before || mcIdsOnWo_(woId);
  const pairs = setPairs_(formPairs_(h), {
    'MaterialsControl[sapMovementType][value]': CAB_MT_[kind], 'MaterialsControl[status][value]': 'Initial',
    'MaterialsControl[warehouse][id]': CPN1_[0], 'MaterialsControl_warehouse_name': CPN1_[1],
    'MaterialsControl[workorder][id]': woId, 'MaterialsControl_workorder_name': wo,
    'MaterialsControl[contractor][id]': contractor[0], 'MaterialsControl_contractor_name': contractor[1],
    'MaterialsControl[description]': W.workorder_description || '',
    'MaterialsControl[confirmedBy][id]': sup, 'MaterialsControl_confirmedBy_name': supName });
  const r = crm_(path, { method: 'post', payload: form_(pairs.concat([['save', 'save']])) });
  const e = ferr_(r); if (e) throw new Error('บันทึกหัวใบ ' + kind + ' ไม่ผ่าน: ' + e);
  const after = mcIdsOnWo_(woId), fresh = Object.keys(after).filter(id => !before[id] && after[id].indexOf(kind) === 0);
  if (fresh.length !== 1) throw new Error('บันทึกใบ ' + kind + ' ใน ' + wo + ' แล้วหาใบใหม่ไม่เจอ (เจอ ' + fresh.length + ') ให้เช็คใน CRM ก่อนกดซ้ำ');
  return { id: fresh[0], name: after[fresh[0]] };
}
/* one cable line: REQ takes a stock piece (gm); RET types the range by hand (as taught) */
function mcAddLine_(mcId, mcName, kind, p, src) {
  const path = CRM_A + '/billofMaterials/default/createFromRelation?relationAttributeName=materialsControl&relationModelId=' + mcId + '&relationModuleId=materialsControls&redirectUrl=' + encodeURIComponent(CRM_A + '/materialsControls/default/details?id=' + mcId);
  const h = crm_(path); if (!csrf_(h)) throw new Error('เปิดฟอร์มใส่สายใน ' + mcName + ' ไม่ได้');
  const len = p.hi - p.lo, v = {};
  let pt;
  if (kind === 'REQ') {
    const G = crmJson_(CRM_A + '/billofMaterials/default/GetGoodsMovementData?id=' + p.gm);
    if (+G.mark1 !== p.lo || +G.mark2 !== p.hi || num_(G.quantity) !== len) throw new Error('ท่อนในสต็อก ' + G.mark1 + '-' + G.mark2 + ' (' + G.quantity + ') ไม่ตรงกับที่จะเบิก ' + p.lo + '-' + p.hi);
    pt = G.productTemplate_id;
    Object.assign(v, { 'BillofMaterial[goodsMovement][id]': p.gm, 'BillofMaterial[sapBatch]': G.sapBatchNumber || '', 'BillofMaterial[identitynumber]': G.sapSupplierBatchNo || src.drum });
  } else { pt = src.pt; Object.assign(v, { 'BillofMaterial[identitynumber]': src.drum }); }
  if (!pt) throw new Error('ไม่รู้รหัสสินค้าของสาย');
  const T = crmJson_(CRM_A + '/productTemplates/default/GetProductTemplateDataForBillofMaterial?id=' + pt);
  Object.assign(v, { 'BillofMaterial[materialitem][id]': pt, 'BillofMaterial[plannedQuantity]': len, 'BillofMaterial[actualQuantity]': len,
    'BillofMaterial[mark1]': p.lo, 'BillofMaterial[mark2]': p.hi, 'BillofMaterial[name]': T.billofMaterialName || src.name, 'BillofMaterial[code]': T.billofMaterialCode || '', 'BillofMaterial[unit]': T.billofMaterialUnit || 'M' });
  const pairs = setPairs_(formPairs_(h), v).map(q => q[0] === 'BillofMaterial[priceperunit][value]' && !q[1] ? [q[0], T.billofMaterialPricePerUnitValue || 0] : q);
  const r = crm_(path, { method: 'post', payload: form_(pairs.concat([['save', 'save']])) });
  const e = ferr_(r); if (e) throw new Error('บันทึกสาย ' + p.lo + '-' + p.hi + ' ใน ' + mcName + ' ไม่ผ่าน: ' + e);
}
/* run every started job one step further (or one job); safe to call again and again */
/* a job that hit a problem is not tried again by itself (it could make a second doc); only the ลองใหม่ button (retry) runs it */
/* one run at a time: the app checks every minute and เช็คเลย / other phones may call at the same moment; two runs could open the same doc twice */
function cabRun_(id, retry) {
  const C = CacheService.getScriptCache(), L = LockService.getScriptLock();
  L.waitLock(30000);
  try { const busy = +(C.get('cabrun') || 0); if (busy && Date.now() - busy < 380000) return { ok: true, busy: true, log: ['กำลังตรวจสอบอยู่แล้ว (อีกเครื่องหรือรอบก่อนยังไม่จบ) รอสักครู่แล้วกดใหม่'] }; C.put('cabrun', String(Date.now()), 400); }
  finally { L.releaseLock(); }
  try { return cabRunAll_(id, retry); } finally { C.remove('cabrun'); }
}
function cabRunAll_(id, retry) {
  const list = cabAll_().filter(b => b.started && !b.done && (!id || b.id === id) && (!b.err || (retry && b.id === id)));
  if (!list.length) return { ok: true, log: ['ไม่มีงานตัดสายที่ต้องตรวจ'] };
  const log = [], me = crmMe_();
  list.forEach((b0, bi) => {
    if (late_()) return;
    const b = JSON.parse(JSON.stringify(b0)), tag = 'ดั้ม ' + b.drum + ' ' + b.lo + '-' + b.hi;
    const pg = (t, f) => prog_(tag + ' · ' + t, (bi + f) / list.length);
    const st0 = JSON.stringify(b.steps || []);
    b.err = '';
    /* a failed read (CRM slow, plan error) only shows; it makes nothing, so the next check simply tries again */
    try { cabJob_(b, me, pg, log, tag); } catch (e) { log.push('✗ ' + tag + ': ' + e.message); }
    /* what each doc shows now (the box under the page) */
    (b.steps || []).forEach(s => log.push(tag + ' · ' + (s.mc || s.kind + ' ' + (s.kind === 'REQ' ? 'เบิก' : 'คืน')) + ' ' + s.wo + ': ' +
      (s.mcid ? (s.st || '?') + (s.doc ? ' (SAP ' + s.doc + ')' : '') : s.wait || (s.err ? 'ยังไม่ได้เปิดใบ' : 'ยังไม่เปิด รอใบก่อนหน้า Approved'))));
    if (b.done) log.push(tag + ': ครบทุกใบแล้ว');
    if (b.done || b.err !== (b0.err || '') || JSON.stringify(b.steps || []) !== st0 || b.pt !== b0.pt || b.pv !== b0.pv) cabSave_(b);
  });
  return { ok: true, log: log, more: late_() };
}
/* one job one step further; changes b in place (the caller saves it) */
function cabJob_(b, me, pg, log, tag) {
  if (!b.steps) { b.steps = cabPlan_(b); b.pv = 2; }
  /* job started before plan rule 2 (2026-12-12): add the docs the new rule needs, keep every doc already made */
  if ((b.pv || 1) < 2) {
    cabPlan_(b).forEach(f => {
      const miss = f.pieces.filter(q => !b.steps.some(s => s.wave === f.wave && s.kind === f.kind && s.wo === f.wo && s.pieces.some(p => p.lo === q.lo && p.hi === q.hi)));
      if (!miss.length || f.wave < 2) return;
      /* a RET already made must not get a twin: add the piece to it by hand (AMORN 2026-12-12: a returned doc can take more lines), so stop and say so */
      const same = b.steps.filter(s => s.wave === f.wave && s.kind === f.kind && s.wo === f.wo);
      const open = same.filter(s => !s.mcid)[0];
      if (open) { open.pieces = open.pieces.concat(miss); return; }
      if (f.kind === 'RET' && same.length) throw new Error('แผนใหม่ต้องคืนเพิ่ม ' + miss.map(q => q.hi + '-' + q.lo).join(', ') + ' ใน ' + same.map(s => s.mc).join(', ') + ' ให้เพิ่มบรรทัดในใบเดิมเอง แล้วบอก Claude แก้ข้อมูลงาน');
      b.steps.push({ wave: f.wave, kind: f.kind, wo: f.wo, pieces: miss });
    });
    b.steps = b.steps.map((s, i) => [s, i]).sort((x, y) => x[0].wave - y[0].wave || x[1] - y[1]).map(x => x[0]);
    b.pv = 2;
  }
  /* 1. status of docs already made */
  b.steps.forEach(s => { if (s.mcid && s.st !== 'Approved') { const P = mcRead_(s.mcid), was = CAB_OK_ST_.indexOf(s.st); s.st = P.status; s.doc = P.doc; s.err = '';
    /* sent back by an approver (Return/Refuse): a person fixes it in CRM; the app never approves it again by itself */
    if (was >= 2 && CAB_OK_ST_.indexOf(P.status) >= 0 && CAB_OK_ST_.indexOf(P.status) < 2) { s.back = 1; s.err = s.mc + ' ถูก Return กลับมา (' + P.status + ') ให้แก้ใน CRM แล้ว Approve เอง จากนั้นกด ลองใหม่'; b.err = s.err; log.push('✗ ' + tag + ': ' + s.err); return; }
    /* refused / cancelled in CRM: the job cannot go on by itself, say so (the person decides) */
    if (CAB_OK_ST_.indexOf(P.status) >= 2) delete s.back;
    if (CAB_OK_ST_.indexOf(P.status) < 0) { s.err = s.mc + ' สถานะ ' + P.status + ' ใน CRM'; b.err = s.err; log.push('✗ ' + tag + ': ' + s.err); } } });
  if (b.err) return;
  /* 2. next wave: only when every earlier doc is Approved */
  const w = [1, 2, 3].filter(x => b.steps.some(s => s.wave === x && s.st !== 'Approved'))[0];
  if (!w) { b.done = true; return; }
  if (!b.steps.filter(s => s.wave < w).every(s => s.st === 'Approved')) return;
  /* our part of a doc: make it, approve once, add the lines, approve again; after that it waits for the other approvers */
  if (!b.pt) b.pt = crmJson_(CRM_A + '/billofMaterials/default/GetGoodsMovementData?id=' + b.gm).productTemplate_id || '';
  b.steps.filter(s => s.wave === w && !s.back && (!s.mcid || s.st === 'Initial' || s.st === 'Pending Confirmation')).forEach(s => {
    if (late_()) return;
    try {
      s.wait = ''; s.err = '';
      /* REQ of returned pieces: wait until they show in stock (SAP sync) */
      if (s.kind === 'REQ' && s.pieces.some(p => !p.gm)) {
        const st = cabStock_(cabFind_(b.drum)).filter(r => r.drum === b.drum);
        s.pieces.forEach(p => { if (!p.gm) { const hit = st.filter(r => r.lo === p.lo && r.hi === p.hi); if (hit.length === 1) p.gm = hit[0].gm; } });
        if (s.pieces.some(p => !p.gm)) { s.wait = 'รอท่อนขึ้นในสต็อก CPN1 (ระบบซิงก์กับ SAP)'; return; }
      }
      if (!s.mcid) {
        const woId = woId_(s.wo);
        /* an earlier try saved but could not tell which doc is new: take the one doc that appeared since then, never open a second one */
        if (s.pre) {
          const now = mcIdsOnWo_(woId), f = Object.keys(now).filter(i => !s.pre[i] && now[i].indexOf(s.kind) === 0);
          if (f.length > 1) throw new Error('ใน ' + s.wo + ' มีใบ ' + s.kind + ' ใหม่ ' + f.length + ' ใบ (' + f.map(i => now[i]).join(', ') + ') ไม่รู้ใบไหนของงานนี้ ให้เช็คใน CRM');
          if (f.length === 1) { const P0 = mcRead_(f[0]); if (P0.by && P0.by !== me) throw new Error(now[f[0]] + ' เปิดโดย ' + P0.by + ' ห้ามแตะ'); s.mcid = f[0]; s.mc = now[f[0]]; log.push(tag + ': ใช้ใบที่เปิดไว้แล้ว ' + s.mc); }
        }
        if (!s.mcid) {
          s.pre = mcIdsOnWo_(woId); cabSave_(b);
          pg(s.kind + ' ' + s.wo + ' · เปิดใบ', 0.2);
          const M = mcCreate_(s.kind, s.wo, b.contractor, s.pre); s.mcid = M.id; s.mc = M.name; log.push(tag + ': เปิด ' + M.name + ' ใน ' + s.wo);
        }
        delete s.pre; cabSave_(b);
      }
      let P = mcRead_(s.mcid);
      if (P.by && P.by !== me) throw new Error(s.mc + ' เปิดโดย ' + P.by + ' ห้ามแตะ');
      if (P.status === 'Initial') { pg(s.mc + ' · Approve รอบ 1', 0.4); P = mcApprove_(s.mcid, P); }
      s.st = P.status;
      /* lines already in CRM count as done (a line saved by a try that then failed is not added twice) */
      if (P.more) throw new Error(s.mc + ' มีสายเกิน 10 บรรทัด แอปนับเองไม่ได้ ให้เช็คใน CRM');
      const have = P.lines;
      if (have > s.pieces.length) throw new Error(s.mc + ' มีสาย ' + have + ' บรรทัด มากกว่าที่ต้องมี (' + s.pieces.length + ') ให้เช็คใน CRM');
      s.pieces.forEach((p, pi) => {
        if (pi < have) return;
        pg(s.mc + ' · ใส่สาย ' + p.lo + '-' + p.hi, 0.5 + 0.3 * pi / s.pieces.length);
        mcAddLine_(s.mcid, s.mc, s.kind, p, b); s.lines = pi + 1; cabSave_(b);
      });
      P = mcRead_(s.mcid);
      if (P.lines !== s.pieces.length) throw new Error(s.mc + ' มีสาย ' + P.lines + ' บรรทัด (ต้องมี ' + s.pieces.length + ')');
      if (P.status === 'Pending Confirmation') { pg(s.mc + ' · Approve รอบ 2', 0.9); P = mcApprove_(s.mcid, P); }
      s.st = P.status; s.doc = P.doc; s.lines = P.lines;
      if (/^Pending/i.test(P.status)) apvNote_('M', s.mcid);
    } catch (e) { s.err = e.message; b.err = (s.mc || s.kind + ' ' + s.wo) + ': ' + e.message; log.push('✗ ' + tag + ': ' + b.err); }
  });
}


/* ===== อนุมัติใบงาน (AMORN 2026-12-13): ชาญวิทย์ / สุรเทพ Approve or Refuse STRF / REQ / RET from the phone =====
   The queue lives in the sheet (CRM is slow). Only ชาญวิทย์'s "ดึงใบใหม่" searches CRM: docs whose Owner is him (Owner = whoever's turn it is).
   สุรเทพ's list = docs from that list whose next turn is his. Pressing a button re-reads that one doc first: if it is no longer
   waiting for this person (done in CRM already) it is skipped and the sheet is updated. Runs as the approver's own CRM login. */
const APV_ID_ = { CW: 179, ST: 166, AP: 1397 };
const APV_MOD_ = { S: ['stockTransfers', 'StockTransfersSearchForm', 'StockTransfer_page'], M: ['materialsControls', 'MaterialsControlsSearchForm', 'MaterialsControl_page'] };
const apvWhoOf_ = owner => /ชาญวิทย์/.test(owner) ? 'CW' : /สุรเทพ/.test(owner) ? 'ST' : /อภิสิทธิ์/.test(owner) ? 'AP' : '';
/* a doc waits for someone while Pending..., or Rejected (refused back to อภิสิทธิ์, who approves it again or refuses it; AMORN 2026-12-17) */
const apvWait_ = st => /^(Pending|Rejected)/i.test(st || '');
function apvRead_(m, id) {
  const mod = APV_MOD_[m][0], h = crm_(CRM_A + '/' + mod + '/default/details?id=' + id), c = n => cell_(h, n).text;
  const owner = ((txt_(h).match(/\|\s*Owner\s+(.+?)\s*\|/) || [])[1] || '').trim(), name = c('Name');
  const rowRe = m === 'S' ? /stockTransferItems\/default\/details\?id=/ : /billofMaterials\/default\/details\?id=/, items = [];
  /* item rows: STRF = Name | TRF | RCV | Supplied | Received | Serial, REQ/RET = Name | Unit | Planned | Supply/Receive | Serial/Drum */
  const seen = {};
  const add = html => { let n = 0; html.split(/<tr[\s>]/).slice(1).filter(r => rowRe.test(r)).forEach(r => { const rid = (r.match(/details\?id=(\d+)/) || [])[1], t = tds_(r).map(txt_); if (t.length >= 5 && !seen[rid]) { seen[rid] = 1; n++; items.push(m === 'S' ? { n: t[0], q: t[3], s: t[5] || '' } : { n: t[0], q: t[3] + ' ' + t[1], s: t[4] }); } }); return n; };
  add(h);
  const pg = (h.match(/href="([^"]*(?:StockTransferItem|BillofMaterial)_page=\d+[^"]*)"/) || [])[1];
  if (pg) for (let n = 2; n <= 10; n++) { if (!add(crm_(pg.replace(/&amp;/g, '&').replace(/_page=\d+/, '_page=' + n)))) break; }
  const d = { k: m + id, m: m, id: String(id), t: m === 'S' ? 'STRF' : /^RET/i.test(name) ? 'RET' : 'REQ', name: name, status: c('Status'), owner: owner, w: apvWhoOf_(owner),
    desc: c('Description').slice(0, 400), items: items, at: new Date().toISOString(),
    canA: h.indexOf(mod + '/default/approve?id=' + id) >= 0, canR: h.indexOf(mod + '/default/refuse?id=' + id) >= 0 };
  if (m === 'S') Object.assign(d, { from: c('From Location'), to: c('To Location'), wo: c('Workorder'), site: c('Site'), by: c('Requestor') });
  else Object.assign(d, { from: c('Warehouse'), to: c('Contractor'), wo: c('Work Order'), site: '', by: c('Supervisor') });
  return d;
}
/* sheet row for a doc: kept while it waits for ชาญวิทย์ or สุรเทพ, removed otherwise */
const apvEntry_ = d => ({ sn: d.k, action: 'apq', note: d.w && apvWait_(d.status) ? JSON.stringify(Object.assign({}, d, { canA: undefined, canR: undefined })) : '', by: sysBy_('ระบบอนุมัติ'), time: new Date().toISOString() });
/* a doc the app just made and that now waits for ชาญวิทย์ / สุรเทพ goes straight into their อนุมัติใบงาน list (AMORN 2026-12-14).
   Read-only; a failure here never stops the job. */
function apvNote_(m, id) { try { if (id) logLocked_([apvEntry_(apvRead_(m, id))]); } catch (e) {} }
function apvPull_(w) {
  if (w === 'ST') return { ok: true, log: ['รายการของพี่สุรเทพมาจากใบที่พี่ชาญวิทย์ดึงไว้ ไม่ต้องดึงเอง'] };
  const known = {}; (state_().apq || []).forEach(d => known[d.k] = d);
  const out = [], log = []; let added = 0, same = 0;
  Object.keys(APV_MOD_).forEach(m => {
    const [mod, F, PG] = APV_MOD_[m];
    const url = n => CRM_A + '/' + mod + '/default/list?' + form_([[F + '[anyMixedAttributes]', ''], [F + '[dynamicClauses][0][attributeIndexOrDerivedType]', 'owner'], [F + '[dynamicClauses][0][structurePosition]', '1'], [F + '[dynamicClauses][0][owner][id]', String(APV_ID_[w])], [F + '[dynamicStructure]', '1']].concat(n > 1 ? [[PG, n]] : []));
    const rows = [];
    try {
      for (let n = 1, total = 0; n <= 30 && !late_(); n++) {
        prog_('ค้นใบที่รอ' + APV_WHO_[w] + ' (' + (m === 'S' ? 'STRF' : 'REQ/RET') + ') · หน้า ' + n, (m === 'S' ? 0 : 0.5) + 0.2 * Math.min(1, n * 10 / (total || 50)));
        const h = crm_(url(n));
        if (n === 1) total = +((h.match(/class="summary"[^>]*>([^<]*)/) || [])[1] || '').replace(/[^\d]/g, '') || 0;
        const r = rows_html_(itemsTable_(h)).map(td => ({ id: ((td.join('').match(new RegExp(mod + '/default/details\\?id=(\\d+)')) || [])[1]) || '', c: td.map(txt_) })).filter(x => x.id);
        if (!r.length) break;
        rows.push(...r);
        if (n * 10 >= total) break;
      }
    } finally { crm_(CRM_A + '/' + mod + '/default/list?clearingSearch=1'); }
    const wait = rows.filter(r => apvWait_(r.c[2]));
    wait.forEach((r, i) => {
      if (late_()) return;
      const k = m + r.id;
      if (known[k] && known[k].status === r.c[2] && known[k].w === w) { same++; return; }
      prog_('อ่านใบ ' + r.c[1], (m === 'S' ? 0.2 : 0.7) + 0.3 * i / wait.length);
      try { const d = apvRead_(m, r.id); if (d.w) { out.push(apvEntry_(d)); added++; } }
      catch (e) { log.push('✗ ' + r.c[1] + ': ' + e.message); }
    });
  });
  logLocked_(out);
  log.unshift('ใบที่รอ' + APV_WHO_[w] + ': ใหม่/เปลี่ยน ' + added + ' ใบ · มีในชีตแล้ว ' + same + ' ใบ' + (late_() ? ' · หมดเวลา กดดึงอีกครั้งเพื่อทำต่อ' : ''));
  return { ok: true, log: log };
}
function apvDo_(w, k, act, skipEmpty) {
  const m = k[0], id = k.slice(1);
  if (!APV_MOD_[m] || !/^\d+$/.test(id)) throw new Error('ไม่รู้จักใบนี้');
  const mod = APV_MOD_[m][0], P = apvRead_(m, id);
  if (P.w !== w || !P.canA) { logLocked_([apvEntry_(P)]); return { ok: true, skip: true, msg: P.name + ' ไม่ได้รอ' + APV_WHO_[w] + 'แล้ว (สถานะ ' + (P.status || '?') + ') ข้ามไป' }; }
  /* Approve many (AMORN 2026-12-14): a doc with no items is skipped, it stays in the list */
  if (skipEmpty && act === 'approve' && !(P.items || []).length) { logLocked_([apvEntry_(P)]); return { ok: true, skip: true, msg: P.name + ' ไม่มีของในใบ ข้ามไป (ยังอยู่ในรายการ)' }; }
  if (act === 'refuse' && !P.canR) throw new Error(P.name + ' ไม่มีปุ่ม Refuse');
  crm_(CRM_A + '/' + mod + '/default/' + act + '?id=' + id);
  const Q = apvRead_(m, id), moved = !(Q.status === P.status && Q.owner === P.owner);
  /* the 'apd' row goes before the 'apq' row, so state_ does not also count it from the queue change */
  logLocked_((act === 'approve' && moved ? [{ sn: k, action: 'apd', note: JSON.stringify({ k: k, m: m, id: id, t: P.t, name: P.name, wo: P.wo || '', who: w, to: Q.status || '', done: !apvWait_(Q.status) }), by: sysBy_(APV_WHO_[w]), time: new Date().toISOString() }] : []).concat([apvEntry_(Q)]));
  if (!moved) throw new Error(P.name + ' กด ' + act + ' แล้วสถานะไม่เปลี่ยน (' + (Q.status || '?') + ') ลองทำใน CRM');
  return { ok: true, done: true, msg: P.name + ' ' + (act === 'refuse' ? 'Refuse' : 'Approve') + ' แล้ว → ' + (Q.status || '?') + (Q.w ? ' (คิว' + APV_WHO_[Q.w] + ')' : '') };
}
