/* Runs inside the ZurmoCRM tab (bookmarklet "รับของเข้า", or injected by Claude). READ-ONLY on CRM.
   Lists Stock Transfers whose To Location is CPN1-คลังชุมพร and that are not finished yet (not Approved / Rejected),
   reads each one (status, from, WO/SO, site, description, items) and writes the list to the sheet (action rx),
   so the app's "รับของเข้า" tab can show what is coming in. STRFs no longer waiting are removed from the list. */
(async () => {
  if (window.__cpnRx) return; window.__cpnRx = 1;
  const A = '/app/index.php';
  const CPN1 = 16, MAXPAGES = 60;
  const DONE = /^(Approved|Rejected|Cancel)/i;
  const esc = v => String(v ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const get = async u => new DOMParser().parseFromString(await (await fetch(u, { credentials: 'include' })).text(), 'text/html');

  let cfg = {};
  try { cfg = JSON.parse(localStorage.getItem('cpnApp') || '{}'); } catch (_) {}

  const box = document.createElement('div');
  box.style.cssText = 'position:fixed;top:8px;left:50%;transform:translateX(-50%);z-index:999999;background:#fff;color:#111;border:2px solid #1240e0;border-radius:8px;padding:12px 14px;width:520px;max-height:85vh;overflow:auto;font:14px sans-serif;box-shadow:0 2px 12px rgba(0,0,0,.35)';
  box.innerHTML = '<b>รับของเข้า · ดึงใบที่โอนเข้า CPN1</b><div id="rx-st" style="margin:6px 0"></div><div style="background:#eee;border-radius:4px;height:14px;overflow:hidden"><div id="rx-bar" style="height:100%;width:0;background:#1240e0;transition:width .3s"></div></div><div id="rx-body" style="margin-top:8px"></div>';
  document.body.appendChild(box);
  const $ = s => box.querySelector(s);
  const T = t => $('#rx-st').textContent = t;
  const bar = (p, c) => { $('#rx-bar').style.width = Math.round(p * 100) + '%'; if (c) $('#rx-bar').style.background = c; };
  const close = () => { box.remove(); window.__cpnRx = 0; };
  const btn = (txt, bg) => `<button data-b="${txt}" style="margin:8px 6px 0 0;padding:8px 14px;border:0;border-radius:6px;background:${bg};color:#fff;font-size:14px;cursor:pointer">${txt}</button>`;
  const ask = () => new Promise(r => { box.querySelectorAll('[data-b]').forEach(e => e.onclick = () => r(e.dataset.b)); });

  /* the STRF list remembers the last search in the session: always clear it when done */
  const listUrl = n => {
    const P = 'StockTransfersSearchForm', q = new URLSearchParams();
    q.set(P + '[anyMixedAttributes]', '');
    q.set(P + '[dynamicClauses][0][attributeIndexOrDerivedType]', 'toWarehouse');
    q.set(P + '[dynamicClauses][0][structurePosition]', '1');
    q.set(P + '[dynamicClauses][0][toWarehouse][id]', String(CPN1));
    q.set(P + '[dynamicStructure]', '1');
    if (n > 1) q.set('StockTransfer_page', n);
    return `${A}/stockTransfers/default/list?${q}`;
  };
  const clearSearch = () => fetch(`${A}/stockTransfers/default/list?clearingSearch=1`, { credentials: 'include' }).catch(() => {});

  const details = async id => {
    const d = await get(`${A}/stockTransfers/default/details?id=${id}`);
    const cell = n => { const th = [...d.querySelectorAll('th')].find(x => x.textContent.trim() === n); return th && th.nextElementSibling ? th.nextElementSibling.textContent.trim().replace(/\s+/g, ' ') : ''; };
    const itemsOf = doc => {
      const box = [...doc.querySelectorAll('table')].find(t => /Supplied/.test(t.textContent) && /Serial/.test(t.textContent));
      if (!box) return [];
      const h = [...box.querySelectorAll('thead th')].map(t => t.textContent.trim()), at = n => h.indexOf(n);
      return [...box.querySelectorAll('tbody tr')].map(r => {
        const c = [...r.querySelectorAll('td')], tx = n => (c[at(n)] ? c[at(n)].textContent.trim() : ''), cb = n => !!(c[at(n)] && c[at(n)].querySelector('input:checked'));
        return { name: tx('Name'), sn: tx('Serial'), qty: tx('Supplied'), rcv: cb('RCV') ? 1 : 0 };
      }).filter(x => x.name || x.sn);
    };
    const items = itemsOf(d);
    /* the items box shows 10 rows a page */
    const pg = [...d.querySelectorAll('a[href*="StockTransferItem_page="]')].map(a => a.getAttribute('href'));
    const last = Math.max(1, ...pg.map(h => +(h.match(/StockTransferItem_page=(\d+)/) || [])[1] || 1));
    for (let n = 2; pg[0] && n <= last + 1; n++) {
      const more = itemsOf(await get(pg[0].replace(/StockTransferItem_page=\d+/, 'StockTransferItem_page=' + n)));
      const seen = new Set(items.map(x => x.name + '|' + x.sn));
      const fresh = more.filter(x => !seen.has(x.name + '|' + x.sn)); if (!fresh.length) break; items.push(...fresh);
    }
    const cr = d.body.textContent.replace(/ /g, ' ').match(/Created On\s*([^|]*?)\s*by\s+([^|]+?)\s*\|/) || [];
    return { status: cell('Status'), from: cell('From Location'), date: cell('Created Date'), requestor: cell('Requestor'), wo: cell('Workorder'), so: cell('Service Order'),
      site: cell('Site'), desc: cell('Description').slice(0, 600), createdBy: (cr[2] || '').trim(), items };
  };

  try {
    let S = null, why = '';
    for (;;) {
      if (!cfg.url || !cfg.pin) {
        $('#rx-body').innerHTML = (why ? `<p style="color:#a00">${esc(why)}</p>` : '') + '<p>ใส่ลิงก์ Web app และ PIN (เหมือนในแท็บตั้งค่าของแอป)</p><input id="rx-u" placeholder="ลิงก์ Web app (/exec)" style="width:100%;padding:6px;margin:3px 0"><input id="rx-p" type="password" placeholder="PIN" style="width:100%;padding:6px;margin:3px 0">' + btn('บันทึก', '#1240e0') + btn('ยกเลิก', '#555');
        $('#rx-u').value = cfg.url || '';
        for (;;) {
          if (await ask() !== 'บันทึก') { close(); return; }
          cfg = { url: $('#rx-u').value.trim(), pin: $('#rx-p').value.trim() };
          if (cfg.url && cfg.pin) break;
        }
        $('#rx-body').innerHTML = '';
      }
      T('กำลังโหลดจากชีต…');
      try {
        S = await (await fetch(cfg.url + '?action=state&pin=' + encodeURIComponent(cfg.pin))).json();
        if (S.error === 'pin') { why = 'PIN ไม่ถูกต้อง ใส่ใหม่'; cfg.pin = ''; localStorage.removeItem('cpnApp'); continue; }
        if (S.error) throw S.error;
      } catch (e) { why = 'ต่อชีตไม่ได้ (' + e + ') เช็คลิงก์ Web app'; cfg.pin = ''; localStorage.removeItem('cpnApp'); continue; }
      localStorage.setItem('cpnApp', JSON.stringify(cfg)); break;
    }
    if (!Array.isArray(S.rx)) throw 'ชีตยังไม่รองรับรับของเข้า: ต้องวางโค้ด Code.gs ใหม่แล้ว Deploy ก่อน';

    /* 1. scan the list of STRFs to CPN1 (newest first). After the first full pull only the STRFs newer than the
       newest one seen last time are read (rxTop); the ones already in the list are re-read one by one below. */
    const top = S.rxTop || '', open = [];
    let total = 0, newest = '', reached = false;
    for (let n = 1; n <= MAXPAGES && !reached; n++) {
      T(`ค้นใบที่โอนเข้า CPN1 · หน้า ${n}`); bar(n / MAXPAGES * 0.5);
      const d = await get(listUrl(n));
      if (n === 1) total = +((d.querySelector('.summary') || {}).textContent || '').replace(/[^\d]/g, '') || 0;
      const rows = [...d.querySelectorAll('table.items tbody tr')].filter(r => r.querySelector('a[href*="stockTransfers/default/details"]'));
      if (!rows.length) break;
      for (const r of rows) {
        const td = [...r.querySelectorAll('td')].map(x => x.textContent.trim()), a = r.querySelector('a[href*="stockTransfers/default/details"]');
        if (!newest) newest = td[1];
        if (top && td[1] <= top) { reached = true; break; }
        if (!/CPN1/.test(td[4] || '')) continue;
        if (!DONE.test(td[2] || '')) open.push({ name: td[1], id: (a.getAttribute('href').match(/id=(\d+)/) || [])[1], status: td[2], from: td[3] });
      }
      if (n * 10 >= total) break;
    }
    await clearSearch();
    /* STRFs already in the list: re-read them too (status may have moved on) */
    for (const x of S.rx) if (!open.some(o => o.name === x.name)) open.push({ name: x.name, id: x.id, status: x.status, from: x.from });

    /* 2. read each waiting STRF; drop it if it is finished now */
    const out = [];
    for (let i = 0; i < open.length; i++) {
      const o = open[i];
      T(`อ่านใบ ${i + 1}/${open.length} · ${o.name}`); bar(0.5 + (i + 1) / Math.max(1, open.length) * 0.45);
      const D = await details(o.id);
      if (!DONE.test(D.status)) out.push({ ...o, ...D, name: o.name, id: o.id, seen: new Date().toISOString() });
    }

    /* 3. write: every waiting STRF, and remove ones that are no longer waiting */
    T('บันทึกลงชีต…');
    const time = new Date().toISOString(), E = (sn, action, note) => ({ sn, action, note, by: 'รับของเข้า', time });
    const now = new Set(out.map(x => x.name));
    const entries = [...out.map(x => E(x.name, 'rx', JSON.stringify(x))), ...S.rx.filter(x => !now.has(x.name)).map(x => E(x.name, 'rx', '')), E('rx', 'rxat', newest > top ? newest : top)];
    const r = await (await fetch(cfg.url, { method: 'POST', body: JSON.stringify({ pin: cfg.pin, action: 'log', entries }) })).json();
    if (r.error) throw 'ชีต: ' + r.error;
    bar(1, '#1e9e4a');
    T(`เสร็จแล้ว · ใบรอรับ ${out.length} ใบ` + (top ? ` (ดูเพิ่มจากที่ดึงไว้ล่าสุด ${top})` : ` (ดึงครั้งแรก จากใบที่โอนเข้า CPN1 ${total} ใบ)`));
    $('#rx-body').innerHTML = (out.length ? out.map(x => `<div>${esc(x.name)} · ${esc(x.status)} · จาก ${esc(x.from)} · ${x.items.length} รายการ</div>`).join('') : '<div>ไม่มีใบที่รออยู่</div>') + btn('ปิด', '#555');
    setTimeout(close, 20000); await ask(); close();
  } catch (e) {
    await clearSearch();
    bar(1, '#c0392b'); T('ไม่สำเร็จ: ' + e);
    $('#rx-body').innerHTML = btn('ปิด', '#555'); await ask(); close();
  }
})();
