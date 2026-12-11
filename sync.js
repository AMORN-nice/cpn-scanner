/* Runs inside the ZurmoCRM tab (bookmarklet). Read-only on CRM.
   For every cut item in the Google Sheet that has an STRF and is not yet Approved,
   reads the STRF status in CRM and writes it back to the sheet (actions strfst / strfid). */
(async () => {
  let cfg = {};
  try { cfg = JSON.parse(localStorage.getItem('cpnApp') || '{}'); } catch (_) {}
  if (!cfg.url || !cfg.pin) {
    cfg.url = (prompt('วางลิงก์ Web app ของ Apps Script', cfg.url || '') || '').trim();
    cfg.pin = (prompt('ใส่ PIN', cfg.pin || '') || '').trim();
    if (!cfg.url || !cfg.pin) return;
    localStorage.setItem('cpnApp', JSON.stringify(cfg));
  }
  const box = document.createElement('div');
  box.style.cssText = 'position:fixed;top:8px;left:50%;transform:translateX(-50%);z-index:999999;background:#fff;color:#111;border:2px solid #1240e0;border-radius:8px;padding:10px 14px;width:440px;font:14px sans-serif;box-shadow:0 2px 10px rgba(0,0,0,.3)';
  document.body.appendChild(box);
  const T = t => box.textContent = t;
  try {
    T('กำลังโหลดรายการจากชีต…');
    const S = await (await fetch(cfg.url + '?action=state&pin=' + encodeURIComponent(cfg.pin))).json();
    if (S.error) throw S.error;
    const by = {};
    for (const [k, s] of Object.entries(S.status || {})) if (s.cut && s.cutstrf && s.strfst !== 'Approved') (by[s.cutstrf] = by[s.cutstrf] || []).push(k);
    const strfs = Object.keys(by);
    const out = [], res = [];
    const sn = {}; for (const i of S.items || []) sn[String(i.sn).trim().toLowerCase()] = i.sn;
    for (let n = 0; n < strfs.length; n++) {
      const name = strfs[n];
      T(`เช็คสถานะ STRF ใน CRM ${n + 1}/${strfs.length}: ${name}`);
      const h = await (await fetch('/app/index.php/stockTransfers/default/list?StockTransfersSearchForm%5BanyMixedAttributes%5D=' + encodeURIComponent(name), { credentials: 'include' })).text();
      const d = new DOMParser().parseFromString(h, 'text/html');
      const a = [...d.querySelectorAll('table.items a[href*="stockTransfers/default/details"]')].find(x => x.textContent.trim() === name);
      if (!a) { res.push(name + ': ไม่เจอ'); continue; }
      const id = (a.getAttribute('href').match(/id=(\d+)/) || [])[1];
      const p = new DOMParser().parseFromString(await (await fetch(a.getAttribute('href'), { credentials: 'include' })).text(), 'text/html');
      const th = [...p.querySelectorAll('th')].find(x => x.textContent.trim() === 'Status');
      const st = th && th.nextElementSibling ? th.nextElementSibling.textContent.trim() : '';
      res.push(name + ': ' + (st || '?'));
      const time = new Date().toISOString();
      for (const k of by[name]) out.push({ sn: sn[k] || k, action: 'strfst', note: st, by: 'sync', time }, { sn: sn[k] || k, action: 'strfid', note: id || '', by: 'sync', time });
    }
    if (out.length) { const r = await (await fetch(cfg.url, { method: 'POST', body: JSON.stringify({ pin: cfg.pin, action: 'log', entries: out }) })).json(); if (r.error) throw r.error; }
    T(strfs.length ? 'อัปเดตสถานะแล้ว · ' + res.join(' · ') : 'ไม่มีใบที่รอ Approve');
  } catch (e) { T('ไม่สำเร็จ: ' + e); }
  setTimeout(() => box.remove(), 15000);
})();
