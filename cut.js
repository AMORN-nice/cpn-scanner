/* Runs inside the ZurmoCRM tab (bookmarklet, or injected by Claude). WRITES to CRM.
   For every item the app queued with "ตัดของเลย" (action cutreq), grouped by WO:
   1. open a Stock Transfer from the WO (same form as clicking Create in the WO's Stock Transfers box),
      or, with no WO, from Stock Transfers > Create to the destination node (Site), Description "ติดตั้ง <items> ที่ <site>"
      customer job (WO has SO)  -> To ASSET@Customer, keep the form's own autofill
      node job (WO has no SO)   -> To ASSET@ITEL_Site + Site found from the WO's Customer text
   2. Save, then Approve once (Initial -> Pending Checks)
   3. add each serial as a Stock Transfer Item (Install, 1, 1), only if CRM shows it in CPN1 and In Stock
   4. write the result back to the sheet (cut + STRF no.), items that failed stay queued.
   Shows the plan first and does nothing in CRM until "เริ่มตัด" is pressed. */
(async () => {
  if (window.__cpnCut) return; window.__cpnCut = 1;
  const A = '/app/index.php';
  const ID = { requestor: [1397, 'อภิสิทธิ์ แพงศรี 0917734518'], from: [16, 'CPN1-คลังชุมพร'], toCustomer: [470, 'ASSET@Customer'],
    toSite: [539, 'ASSET@ITEL_Site'], checked: [179, 'ชาญวิทย์ พลทอง 0917704929'], confirmed: [166, 'สุรเทพ จินดานิมิตร 091-773-5148'],
    verified: [1, 'Super User 091-773-5122'], approved: [1, 'Super User 091-773-5122'] };
  const SAP = 'ASSET_STRF_Between_StorageLocation';
  const w = ms => new Promise(r => setTimeout(r, ms));
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const get = async u => new DOMParser().parseFromString(await (await fetch(u, { credentials: 'include' })).text(), 'text/html');
  const k = s => String(s).trim().toLowerCase();
  const has = (list, sn) => list.some(x => k(x) === k(sn) || k(x).replace(/^0+/, '') === k(sn).replace(/^0+/, ''));

  let cfg = {};
  try { cfg = JSON.parse(localStorage.getItem('cpnApp') || '{}'); } catch (_) {}

  /* ---------- panel ---------- */
  const box = document.createElement('div');
  box.style.cssText = 'position:fixed;top:8px;left:50%;transform:translateX(-50%);z-index:999999;background:#fff;color:#111;border:2px solid #c0392b;border-radius:8px;padding:12px 14px;width:560px;max-height:85vh;overflow:auto;font:14px sans-serif;box-shadow:0 2px 12px rgba(0,0,0,.35)';
  box.innerHTML = '<b>ตัดของใน CRM</b><div id="cc-st" style="margin:6px 0"></div><div style="background:#eee;border-radius:4px;height:14px;overflow:hidden"><div id="cc-bar" style="height:100%;width:0;background:#c0392b;transition:width .3s"></div></div><div id="cc-body" style="margin-top:8px"></div><div id="cc-log" style="margin-top:8px;font-size:12px;white-space:pre-wrap"></div>';
  document.body.appendChild(box);
  const $ = s => box.querySelector(s);
  const T = t => $('#cc-st').textContent = t;
  const bar = p => $('#cc-bar').style.width = Math.round(p * 100) + '%';
  let fails = 0;
  /* log line; lines starting with ✗ (could not cut / wrong) stay in red */
  const L = t => { const e = document.createElement('div'); e.textContent = t; if (/^\s*✗/.test(t)) { e.style.color = '#c0392b'; e.style.fontWeight = 'bold'; fails++; } $('#cc-log').appendChild(e); };
  const close = () => { box.remove(); window.__cpnCut = 0; };
  const btn = (txt, bg) => `<button data-b="${txt}" style="margin:8px 6px 0 0;padding:8px 14px;border:0;border-radius:6px;background:${bg};color:#fff;font-size:14px;cursor:pointer">${txt}</button>`;
  const ask = (...b) => new Promise(r => { box.querySelectorAll('[data-b]').forEach(e => e.onclick = () => r(e.dataset.b)); });

  /* ---------- sheet ---------- */
  const log = async entries => {
    if (!entries.length) return;
    const r = await (await fetch(cfg.url, { method: 'POST', body: JSON.stringify({ pin: cfg.pin, action: 'log', entries }) })).json();
    if (r.error) throw 'ชีต: ' + r.error;
  };
  const E = (sn, action, note) => ({ sn, action, note: note == null ? '' : String(note), by: 'ระบบตัด', time: new Date().toISOString() });

  /* ---------- iframe helpers ---------- */
  const frame = document.createElement('iframe');
  frame.style.cssText = 'position:fixed;left:-3000px;top:0;width:1000px;height:800px';
  document.body.appendChild(frame);
  const open = url => new Promise((res, rej) => { const t = setTimeout(() => rej('โหลดหน้าไม่ขึ้น'), 60000); frame.onload = () => { clearTimeout(t); res(); }; frame.src = url; });
  const nav = (pred, ms = 60000) => new Promise((res, rej) => {
    const t0 = Date.now();
    const tick = () => { let h = ''; try { h = frame.contentWindow.location.href; } catch (_) {}
      if (pred(h) && frame.contentDocument.readyState === 'complete') return res(h);
      if (Date.now() - t0 > ms) return rej('รอนานเกินไป'); setTimeout(tick, 400); };
    tick();
  });
  const fd = () => frame.contentDocument, fw = () => frame.contentWindow;
  const until = async (fn, ms = 20000) => { const t0 = Date.now(); while (Date.now() - t0 < ms) { const v = fn(); if (v) return v; await w(300); } return null; };
  const setPick = (attr, pair) => { const d = fd(); d.querySelector(`[name="StockTransfer[${attr}][id]"]`).value = pair[0]; d.querySelector(`[name="StockTransfer_${attr}_name"]`).value = pair[1]; };
  const clickSave = () => { const b = [...fd().querySelectorAll('a,button,input[type=submit]')].find(e => (e.innerText || e.value || '').trim() === 'Save'); if (!b) throw 'ไม่เจอปุ่ม Save'; b.click(); };
  const formErrors = () => [...fd().querySelectorAll('.errorMessage,.errorSummary')].map(e => e.innerText.trim()).filter(Boolean).join(' / ');

  /* ---------- CRM reads ---------- */
  const woPage = async wo => {
    const id = (wo.match(/-(\d+)$/) || [])[1];
    if (!id) throw 'เลข WO ไม่ถูกรูปแบบ: ' + wo;
    const d = await get(`${A}/workorders/default/details?id=${id}`);
    if (!d.body.innerText.includes(wo)) throw 'เปิด ' + wo + ' ใน CRM ไม่เจอ';
    const strfs = [...d.querySelectorAll('table.items a[href*="stockTransfers/default/details"]')].map(a => ({ name: a.textContent.trim(), id: (a.getAttribute('href').match(/id=(\d+)/) || [])[1] })).filter(x => /^STRF-/.test(x.name));
    const th = [...d.querySelectorAll('th')].find(x => x.textContent.trim() === 'Customer');
    const so = [...d.querySelectorAll('th')].find(x => x.textContent.trim() === 'Service Order');
    return { id, strfs, customer: th && th.nextElementSibling ? th.nextElementSibling.textContent.trim() : '', so: so && so.nextElementSibling ? so.nextElementSibling.textContent.trim() : '' };
  };
  const strfPage = async id => {
    const d = await get(`${A}/stockTransfers/default/details?id=${id}`);
    const cell = n => { const th = [...d.querySelectorAll('th')].find(x => x.textContent.trim() === n); return th && th.nextElementSibling ? th.nextElementSibling.textContent.trim() : ''; };
    /* the Stock Transfer Items box shows 10 rows a page: read every page, or items past 10 look "not in the STRF" */
    const itemSns = doc => { const box = [...doc.querySelectorAll('table')].find(t => /Supplied/.test(t.textContent) && /Serial/.test(t.textContent));
      return box ? [...box.querySelectorAll('tbody tr')].map(r => { const c = r.querySelectorAll('td'); return c.length > 5 ? c[5].textContent.trim() : ''; }).filter(Boolean) : []; };
    const sns = itemSns(d);
    const pg = [...d.querySelectorAll('a[href*="StockTransferItem_page="]')].map(a => a.getAttribute('href'));
    const last = Math.max(1, ...pg.map(h => +(h.match(/StockTransferItem_page=(\d+)/) || [])[1] || 1));
    const tpl = pg[0];
    for (let n = 2; tpl && n <= last + 1; n++) {
      const more = itemSns(await get(tpl.replace(/StockTransferItem_page=\d+/, 'StockTransferItem_page=' + n)));
      const fresh = more.filter(x => !sns.includes(x)); if (!fresh.length) break; sns.push(...fresh);
    }
    const by = (d.body.textContent.replace(/\u00a0/g, ' ').match(/Created On[^|]*?by\s+([^|]+?)\s*\|/) || [])[1] || '';
    return { status: cell('Status'), name: cell('Name'), from: cell('From Location'), to: cell('To Location'), wo: cell('Workorder'), site: cell('Site'), by: by.trim(), sns };
  };
  /* newest STRFs in the whole system (list is newest first); the WO's own box pages at 10, so it can't be used to spot the new one */
  /* the list keeps the last search in the session (sync.js searches it), so always clear the search */
  const listPage = async n => { if (n === 1) await fetch(`${A}/stockTransfers/default/list?clearingSearch=1`, { credentials: 'include' });
    return get(`${A}/stockTransfers/default/list?StockTransfersSearchForm%5BanyMixedAttributes%5D=${n > 1 ? '&StockTransfer_page=' + n : ''}`); };
  const latestStrfs = async () => { const d = await listPage(1);
    return [...d.querySelectorAll('table.items a[href*="stockTransfers/default/details"]')].map(a => ({ name: a.textContent.trim(), id: (a.getAttribute('href').match(/id=(\d+)/) || [])[1] })).filter(x => /^STRF-/.test(x.name)); };
  /* who is logged in: only STRFs created by this user may be touched */
  let ME = '';
  const me = async () => { if (!ME) { const d = await get(`${A}/users/default/profile`); const t = [...d.querySelectorAll('h2')].flatMap(h => [...h.childNodes]).find(n => n.nodeType === 3 && /\S/.test(n.textContent));
    ME = t ? t.textContent.trim() : ''; if (!ME) throw 'อ่านชื่อผู้ล็อกอินไม่ได้'; } return ME; };
  const OPEN = ['Initial', 'Pending Checks'];
  /* newest open STRF from CPN1 that this user created and that matches the job: always reuse it instead of opening another */
  const findOpen = async match => {
    const who = await me();
    for (let n = 1; n <= 5; n++) {
      const d = await listPage(n);
      for (const r of d.querySelectorAll('table.items tbody tr')) {
        const td = [...r.querySelectorAll('td')].map(x => x.textContent.trim()), a = r.querySelector('a[href*="stockTransfers/default/details"]');
        if (!a || !OPEN.includes(td[2]) || td[3] !== ID.from[1]) continue;
        const id = (a.getAttribute('href').match(/id=(\d+)/) || [])[1], P = await strfPage(id);
        if (P.by === who && match(P)) return { name: P.name, id };
      }
    }
    return null;
  };
  const findSite = async customer => {
    const m = customer.match(/[A-Z]{3}-[A-Z0-9]{2,4}/); if (!m) return null;
    const list = await (await fetch(`${A}/sites/default/autoComplete?term=${encodeURIComponent(m[0])}`, { credentials: 'include' })).json();
    let hit = list.filter(s => s.id && customer.includes(String(s.value).trim()));
    if (!hit.length) { const c = list.filter(s => s.id && String(s.value).trim().startsWith(m[0])); if (c.length === 1) hit = c; }
    hit.sort((a, b) => String(b.value).trim().length - String(a.value).trim().length);
    if (!hit.length || (hit[1] && String(hit[1].value).trim().length === String(hit[0].value).trim().length)) return null;
    return [hit[0].id, String(hit[0].value).trim()];
  };

  try {
    let S = null, why = '';
    for (;;) {
      if (!cfg.url || !cfg.pin) {
        /* first run on this browser, or the saved link/PIN did not work: ask in the panel (prompt() is blocked in some browsers) */
        $('#cc-body').innerHTML = (why ? `<p style="color:#a00">${esc(why)}</p>` : '') + '<p>ใส่ลิงก์ Web app และ PIN (เหมือนในแท็บตั้งค่าของแอป)</p><input id="cc-u" placeholder="ลิงก์ Web app (/exec)" style="width:100%;padding:6px;margin:3px 0"><input id="cc-p" type="password" placeholder="PIN" style="width:100%;padding:6px;margin:3px 0">' + btn('บันทึก', '#1240e0') + btn('ยกเลิก', '#555');
        $('#cc-u').value = cfg.url || '';
        for (;;) {
          if (await ask() !== 'บันทึก') { close(); frame.remove(); return; }
          cfg = { url: $('#cc-u').value.trim(), pin: $('#cc-p').value.trim() };
          if (cfg.url && cfg.pin) break;
        }
        $('#cc-body').innerHTML = '';
      }
      T('กำลังโหลดคำสั่งตัดจากชีต…');
      try {
        S = await (await fetch(cfg.url + '?action=state&pin=' + encodeURIComponent(cfg.pin))).json();
        if (S.error === 'pin') { why = 'PIN ไม่ถูกต้อง ใส่ใหม่'; cfg.pin = ''; localStorage.removeItem('cpnApp'); continue; }
        if (S.error) throw S.error;
      } catch (e) { why = 'ต่อชีตไม่ได้ (' + e + ') เช็คลิงก์ Web app'; cfg.pin = ''; localStorage.removeItem('cpnApp'); continue; }
      localStorage.setItem('cpnApp', JSON.stringify(cfg)); T(''); break;
    }
    const real = {}; for (const i of S.items || []) { real[k(i.sn)] = i.sn; real[k(i.sn).replace(/^0+/, '')] = real[k(i.sn).replace(/^0+/, '')] || i.sn; }
    const stat = {};
    for (const [key, s] of Object.entries(S.status || {})) { const sn = real[key] || key; stat[sn] = { ...(stat[sn] || {}), ...s }; }
    const groups = {}, noWo = [], nameOf = {};
    for (const i of S.items || []) nameOf[i.sn] = i.name;
    for (const [sn, s] of Object.entries(stat)) {
      if (!s.cutreq || s.cut) continue;
      let wo = s.cutwo || '', dest = s.dest || ''; try { const r = JSON.parse(s.cutreq); wo = r.wo || wo; dest = r.dest || dest; } catch (_) {}
      wo = String(wo).trim().toUpperCase(); dest = String(dest).trim();
      /* no WO: open the STRF from the Stock Transfer menu to the destination node (needs a node code like CPN-SWE) */
      /* one STRF per WO + destination: one WO can send items to several nodes, each needs its own STRF/Site */
      const isW = /^WO\d{4}-\d+$/.test(wo);
      const key = isW ? (dest ? wo + ' → ' + dest : wo) : /[A-Z]{3}-[A-Z0-9]{2,4}/.test(dest) ? 'ปลายทาง ' + dest : '';
      if (!key) { noWo.push(sn); continue; }
      (groups[key] = groups[key] || []).push({ sn, s, dest, wo: isW ? wo : '' });
    }
    const wos = Object.keys(groups);
    if (!wos.length) {
      $('#cc-body').innerHTML = (noWo.length ? `<p>มี ${noWo.length} ชิ้นที่ไม่มี WO และปลายทางไม่ใช่ Node (ยังไม่รองรับ): ${esc(noWo.join(', '))}</p>` : '') + '<p>ไม่มีคำสั่งตัดที่รออยู่</p>' + btn('ปิด', '#555');
      T(''); await ask(); close(); return;
    }
    $('#cc-body').innerHTML = '<p>จะเปิด STRF ใน CRM ตามรายการนี้ (จาก CPN1-คลังชุมพร)</p>' +
      wos.map(wo => { const a = groups[wo], old = a.find(x => x.s.cutstrf); return `<div style="margin:6px 0;padding:6px;border:1px solid #ddd;border-radius:6px"><b>${esc(wo)}</b> · ${a.length} ชิ้น${old ? ` · ใช้ใบเดิม ${esc(old.s.cutstrf)}` : ''}<br><small>${esc(a.map(x => x.sn).join(', '))}</small></div>`; }).join('') +
      (noWo.length ? `<p style="color:#a00">ข้าม ${noWo.length} ชิ้นที่ไม่มี WO และปลายทางไม่ใช่ Node: ${esc(noWo.join(', '))}</p>` : '') +
      btn('เริ่มตัด', '#c0392b') + btn('ยกเลิก', '#555');
    T(`${wos.length} ใบ · ${wos.reduce((n, wo) => n + groups[wo].length, 0)} ชิ้น`);
    if (await ask() !== 'เริ่มตัด') { close(); return; }
    $('#cc-body').innerHTML = '';

    /* ---------- run ---------- */
    const total = wos.reduce((n, wo) => n + groups[wo].length + 2, 0); let done = 0;
    const step = () => bar(++done / total);
    const summary = [];
    for (let g = 0; g < wos.length; g++) {
      const items = groups[wos[g]], tag = `ใบ ${g + 1}/${wos.length} · ${wos[g]}`;
      const isWo = !!items[0].wo, wo = isWo ? items[0].wo : wos[g], dest = items[0].dest;
      try {
        const W = isWo ? await woPage(wo) : null;
        /* 1-2. STRF: reuse one this script already opened for these items, else create */
        let strf = null;
        const old = items.map(x => x.s).find(s => s.cutstrf && s.strfid);
        /* destination decides the To location: Node -> ASSET@ITEL_Site + Site, customer -> ASSET@Customer. Never guess. */
        const NODE = /[A-Z]{3}-[A-Z0-9]{2,4}/;
        let kind = '';
        if (NODE.test(dest)) kind = 'node';
        else if (/VPN/i.test(dest)) kind = 'customer';
        else if (isWo && /^Node\b/i.test(W.customer)) kind = 'node';
        else if (isWo && /^SO/i.test(W.so)) kind = 'customer';
        if (!kind) throw `บอกไม่ได้ว่าปลายทางเป็น Node หรือลูกค้า (ปลายทาง "${dest || '-'}") ไม่เดา ใส่ปลายทางในแอปก่อน`;
        if (!isWo && kind !== 'node') throw 'ไม่มี WO และปลายทางไม่ใช่ Node (ยังไม่รองรับ)';
        const site = kind === 'node' ? await findSite(NODE.test(dest) ? dest : W.customer) : null;
        if (kind === 'node' && !site) throw `หา Site ของ Node ไม่เจอ หรือเจอหลายที่ จาก "${dest || W.customer}" (ไม่เดา)`;
        const TO = kind === 'node' ? ID.toSite : ID.toCustomer;
        const fits = P => P.to === TO[1] && (isWo ? P.wo === wo : !P.wo) && (kind !== 'node' || P.site === site[1]);
        if (old) {
          strf = { name: old.cutstrf, id: old.strfid };
          /* a saved STRF for another destination is not reused: look for / open the right one below */
          if (fits(await strfPage(strf.id))) L(`${wo}: ใช้ใบเดิม ${strf.name}`);
          else { L(`${wo}: ใบ ${strf.name} ปลายทางไม่ตรง (ต้องเป็น ${TO[1]}${site ? ' / ' + site[1] : ''}) ไม่ใช้ใบนี้`); strf = null; }
        }
        if (strf) {}
        else if ((T(tag + ' · หาใบเดิมที่เปิดไว้'), strf = await findOpen(fits))) {
          await log(items.flatMap(x => [E(x.sn, 'cutstrf', strf.name), E(x.sn, 'strfid', strf.id)]));
          L(`${wo}: ใช้ใบเดิมที่เปิดไว้ ${strf.name}`);
        }
        else if (!isWo) {
          T(tag + ' · เปิดใบ STRF (ไม่มี WO)');
          await open(`${A}/stockTransfers/default/create`);
          await w(2500);
          const q = n => fd().querySelector(`[name="${n}"]`);
          if (!q('StockTransfer[name]')) throw 'ฟอร์ม STRF ไม่ขึ้น';
          q('StockTransfer[sapStockTransferType][value]').value = SAP;
          setPick('requestor', ID.requestor); setPick('fromWarehouse', ID.from); setPick('toWarehouse', ID.toSite); setPick('site', site);
          setPick('checkedBy', ID.checked); setPick('confirmedBy', ID.confirmed); setPick('verifiedBy', ID.verified); setPick('approvedBy', ID.approved);
          q('StockTransfer[description]').value = 'ติดตั้ง ' + [...new Set(items.map(x => nameOf[x.sn]).filter(Boolean))].join(', ') + ' ที่ ' + site[1];
          clickSave();
          await nav(h => /stockTransfers\/default\/details\?id=\d+/.test(h) || formErrors(), 60000).catch(() => {});
          const h = fw().location.href;
          if (!/stockTransfers\/default\/details\?id=\d+/.test(h)) throw 'บันทึกใบ STRF ไม่ผ่าน: ' + (formErrors() || 'ไม่ทราบสาเหตุ');
          const id = h.match(/id=(\d+)/)[1], P0 = await strfPage(id);
          if (!/^STRF-/.test(P0.name)) throw 'อ่านเลขใบ STRF ใหม่ไม่ได้';
          strf = { name: P0.name, id };
          await log(items.flatMap(x => [E(x.sn, 'cutstrf', strf.name), E(x.sn, 'strfid', strf.id)]));
          L(`${dest}: เปิดใบ ${strf.name} (ไม่มี WO, Site ${site[1]})`);
        }
        else {
          T(tag + ' · เปิดใบ STRF');
          await open(`${A}/stockTransfers/default/createFromRelation?relationAttributeName=workorder&relationModelId=${W.id}&relationModuleId=workorders&redirectUrl=${encodeURIComponent(`${A}/workorders/default/details?id=${W.id}`)}`);
          await w(2500);
          const d = fd(), q = n => d.querySelector(`[name="${n}"]`);
          if (!q('StockTransfer[workorder][id]') || q('StockTransfer[workorder][id]').value !== W.id) throw 'ฟอร์ม STRF ไม่ผูกกับ ' + wo;
          q('StockTransfer[sapStockTransferType][value]').value = SAP;
          setPick('requestor', ID.requestor); setPick('fromWarehouse', ID.from);
          setPick('checkedBy', ID.checked); setPick('confirmedBy', ID.confirmed); setPick('verifiedBy', ID.verified); setPick('approvedBy', ID.approved);
          setPick('toWarehouse', TO); if (site) setPick('site', site);
          const snap = new Set((await latestStrfs()).map(x => x.name));
          clickSave();
          await nav(h => /workorders\/default\/details/.test(h) || formErrors(), 60000).catch(() => {});
          if (!/workorders\/default\/details/.test(fw().location.href)) throw 'บันทึกใบ STRF ไม่ผ่าน: ' + (formErrors() || 'ไม่ทราบสาเหตุ');
          const fresh = [];
          for (const x of (await latestStrfs()).filter(x => !snap.has(x.name))) { const p = await strfPage(x.id); if (p.wo === wo && p.from === ID.from[1]) fresh.push(x); }
          if (fresh.length !== 1) throw 'หาใบ STRF ใหม่ไม่เจอ (เจอ ' + fresh.length + ' ใบ) ให้เช็คใน ' + wo + ' ก่อนกดตัดซ้ำ';
          strf = fresh[0];
          await log(items.flatMap(x => [E(x.sn, 'cutstrf', strf.name), E(x.sn, 'strfid', strf.id), E(x.sn, 'cutwo', wo)]));
          L(`${wo}: เปิดใบ ${strf.name} (${kind === 'node' ? 'งาน Node ' + site[1] : 'งานลูกค้า'})`);
        }
        step();
        let P = await strfPage(strf.id);
        if (P.by !== await me()) throw `${strf.name} เปิดโดย "${P.by || '?'}" ไม่ใช่ "${await me()}" ห้ามแตะ หยุดไว้`;
        if (!OPEN.includes(P.status)) throw `${strf.name} สถานะ ${P.status} ใส่ของเพิ่มไม่ได้ หยุดไว้`;
        if (P.from !== ID.from[1]) throw `${strf.name} ไม่ได้โอนจาก CPN1 หยุดไว้`;
        if (P.status === 'Initial') {
          T(tag + ' · Approve ครั้งแรก');
          await fetch(`${A}/stockTransfers/default/approve?id=${strf.id}`, { credentials: 'include' });
          P = await strfPage(strf.id);
        }
        if (P.status !== 'Pending Checks') throw `${strf.name} สถานะ ${P.status || '?'} (ต้องเป็น Pending Checks) หยุดไว้`;
        step();
        /* 3. items */
        const ok = [], bad = [];
        for (let n = 0; n < items.length; n++) {
          const sn = items[n].sn;
          T(`${tag} · ${strf.name} · ใส่ของ ${n + 1}/${items.length} · ${sn}`);
          try {
            if (has(P.sns, sn)) { ok.push(sn); continue; }
            await open(`${A}/stockTransferItems/default/createFromRelation?relationAttributeName=stockTransfer&relationModelId=${strf.id}&relationModuleId=stockTransfers&redirectUrl=${encodeURIComponent(`${A}/stockTransfers/default/details?id=${strf.id}`)}`);
            const $f = await until(() => fw().jQuery && fd().querySelector('#StockTransferItem_warehouseManagement_SelectLink') && fw().jQuery);
            if (!$f) throw 'เปิดฟอร์มใส่ของไม่ขึ้น';
            $f('#StockTransferItem_warehouseManagement_SelectLink').click();
            if (!await until(() => fd().querySelector('#WarehouseManagementsSearchForm_anyMixedAttributes'))) throw 'หน้าค้นหาไม่ขึ้น';
            await w(500);
            $f('#WarehouseManagementsSearchForm_anyMixedAttributes').val(sn); $f('#search-formmodal').submit();
            const rows = await until(() => { const r = [...fd().querySelectorAll('#modalContainer-edit-form table.items tbody tr')]; return r.length && r.every(x => x.innerText.includes(sn)) ? r : null; });
            if (!rows) throw 'ไม่เจอในคลัง (อาจไม่ In Stock แล้ว)';
            /* a serial can show several rows (its old transfer history); use the one row that is Active + CPN1 + In Stock, never guess between several */
            const heads = [...fd().querySelectorAll('#modalContainer-edit-form table.items thead th')].map(t => t.textContent.trim());
            const ai = heads.indexOf('Active');
            const active = r => { if (ai < 0) return true; const td = r.querySelectorAll('td')[ai]; if (!td) return false;
              const cb = td.querySelector('input[type=checkbox]'); return cb ? cb.checked : /1|yes|true|✓|✔/i.test(td.textContent.trim()) || !!td.querySelector('img,.checked,[class*=check]'); };
            const exact = rows.filter(r => [...r.querySelectorAll('td')].some(td => td.textContent.trim() === sn));
            const good = exact.filter(r => /CPN1/.test(r.innerText) && /In Stock/.test(r.innerText) && active(r));
            if (good.length !== 1) throw (good.length ? 'เจอแถว Active ใน CPN1 หลายแถว ไม่เดา' : 'ไม่มีแถวที่ Active + CPN1 + In Stock') + ' · ' + exact.map(r => r.innerText.replace(/\s+/g, ' ')).join(' | ');
            const row = good[0];
            const wm = (row.querySelector('a').getAttribute('href').match(/warehouseManagement_id':(\d+)/) || [])[1];
            if (!wm) throw 'อ่านรหัสของไม่ได้';
            $f('#StockTransferItem_warehouseManagement_name').val(row.querySelector('a').textContent.trim());
            $f('#StockTransferItem_warehouseManagement_id').val(wm).trigger('change');
            if (!await until(() => fd().querySelector('[name="StockTransferItem[identityNumber]"]').value === sn && fd().querySelector('[name="StockTransferItem[name]"]').value)) throw 'ข้อมูลของไม่เติมให้อัตโนมัติ';
            const rs = fd().querySelector('[name="StockTransferItem[reason][value]"]');
            rs.value = [...rs.options].find(o => o.text === 'Install').value; $f(rs).trigger('change');
            for (const f of ['suppliedQuantity', 'receivedQuantity']) { const e = fd().querySelector(`[name="StockTransferItem[${f}]"]`); if (e.value !== '1') e.value = '1'; }
            clickSave();
            await nav(h => /stockTransfers\/default\/details/.test(h) || formErrors(), 60000).catch(() => {});
            if (!/stockTransfers\/default\/details/.test(fw().location.href)) throw 'บันทึกไม่ผ่าน: ' + (formErrors() || 'ไม่ทราบสาเหตุ');
            ok.push(sn);
          } catch (e) { bad.push(sn); L(`  ✗ ${sn}: ${e}`); }
          step();
        }
        /* 4. verify on CRM and write back */
        P = await strfPage(strf.id);
        const really = ok.filter(sn => has(P.sns, sn)), missing = ok.filter(sn => !has(P.sns, sn));
        for (const sn of missing) L(`  ✗ ${sn}: บันทึกแล้วแต่ไม่ขึ้นในใบ`);
        await log(really.flatMap(sn => [E(sn, 'cut'), E(sn, 'cutstrf', strf.name), E(sn, 'strfid', strf.id), isWo ? E(sn, 'cutwo', wo) : null, E(sn, 'strfst', P.status), E(sn, 'cutreq', '')].filter(Boolean)));
        summary.push(`${wo} → ${strf.name}: ใส่ของแล้ว ${really.length}/${items.length}` + (bad.length + missing.length ? ` · ไม่สำเร็จ ${bad.length + missing.length} (ยังค้างคำสั่งตัดไว้)` : ''));
        L('✓ ' + summary[summary.length - 1]);
      } catch (e) {
        summary.push(`${wo}: หยุด · ${e}`); L('✗ ' + wo + ': ' + e);
        done = Math.max(done, wos.slice(0, g + 1).reduce((n, x) => n + groups[x].length + 2, 0)); bar(done / total);
      }
    }
    /* green bar = everything went in; red bar + red lines = something could not be cut */
    bar(1); $('#cc-bar').style.background = fails ? '#c0392b' : '#1e9e4a';
    T(fails ? `เสร็จแล้ว แต่มี ${fails} รายการที่ไม่สำเร็จ (ตัวแดง)` : 'เสร็จเรียบร้อย'); $('#cc-st').style.color = fails ? '#c0392b' : '#1e9e4a'; $('#cc-st').style.fontWeight = 'bold';
    $('#cc-body').innerHTML = '<b>สรุป</b><br>' + summary.map(x => /หยุด|ไม่สำเร็จ/.test(x) ? `<span style="color:#c0392b;font-weight:bold">${esc(x)}</span>` : esc(x)).join('<br>') + '<p>ใบที่เปิดจะไปขึ้นในแท็บ "รอ Approve" ของแอป</p>' + btn('ปิด', '#555');
    window.__cpnCutResult = summary;
    await ask(); close();
  } catch (e) {
    $('#cc-bar').style.background = '#c0392b'; bar(1); T('ผิดพลาด: ' + e); $('#cc-st').style.color = '#c0392b'; $('#cc-body').innerHTML = btn('ปิด', '#555'); window.__cpnCutResult = ['ผิดพลาด: ' + e]; await ask(); close();
  } finally { frame.remove(); }
})();
