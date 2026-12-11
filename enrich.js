/* Runs inside the ZurmoCRM tab (loaded by the bookmarklet).
   Looks up each serial of the current round: Asset Managements -> latest Stock Transfer,
   classifies installed / spare / unsure, and writes results to the Google Sheet. Read-only on CRM. */
(async () => {
  const WH = 'CPN1';
  if (window.__cpnEnrichRunning) { alert('กำลังทำงานอยู่แล้ว'); return; }
  if (!/warehouseManagements|materialsControls|index\.php/.test(location.href)) { alert('เปิดหน้า CRM (ล็อกอินแล้ว) ก่อนกดปุ่มนี้'); return; }
  let cfg = {};
  try { cfg = JSON.parse(localStorage.getItem('cpnApp') || '{}'); } catch (_) {}
  if (!cfg.url || !cfg.pin) {
    cfg.url = (prompt('วางลิงก์ Web app ของ Apps Script', cfg.url || '') || '').trim();
    cfg.pin = (prompt('ใส่ PIN', cfg.pin || '') || '').trim();
    if (!cfg.url || !cfg.pin) return;
    localStorage.setItem('cpnApp', JSON.stringify(cfg));
  }
  const all = confirm('กด OK = เช็คใหม่ทุกตัวในรอบนี้\nกด Cancel = เช็คเฉพาะตัวที่ยังไม่เคยเช็ค');
  window.__cpnEnrichRunning = true;

  const box = document.createElement('div');
  box.style.cssText = 'position:fixed;top:8px;left:50%;transform:translateX(-50%);z-index:999999;background:#fff;color:#111;border:2px solid #1240e0;border-radius:8px;padding:10px 14px;width:440px;font:14px sans-serif;box-shadow:0 2px 10px rgba(0,0,0,.3)';
  box.innerHTML = '<div id="cpnT">กำลังเริ่ม…</div><div style="background:#e0e0e0;border-radius:4px;height:14px;margin-top:6px"><div id="cpnF" style="background:#1240e0;height:14px;border-radius:4px;width:0"></div></div><div style="margin-top:6px;color:#666;font-size:12px">อย่าปิดหรือเปลี่ยนหน้าแท็บนี้จนกว่าจะเสร็จ</div>';
  document.body.appendChild(box);
  const T = t => box.querySelector('#cpnT').textContent = t;

  const api = async (body) => (await fetch(cfg.url, { method: 'POST', body: JSON.stringify(Object.assign({ pin: cfg.pin }, body)) })).json();
  let sns;
  try {
    const r = await (await fetch(cfg.url + '?action=pending&pin=' + encodeURIComponent(cfg.pin) + (all ? '&all=1' : ''))).json();
    if (r.error) throw r.error;
    sns = r.sns;
  } catch (e) { T('ต่อชีตไม่ได้: ' + e + ' (ลบค่าที่จำไว้ได้โดยรัน localStorage.removeItem("cpnApp"))'); window.__cpnEnrichRunning = false; return; }
  if (!sns.length) { T('ไม่มีรายการที่ต้องเช็ค'); window.__cpnEnrichRunning = false; return; }

  const P = new DOMParser(), cache = {};
  const base = location.href.split('/index.php')[0] + '/index.php';
  async function strf(url) {
    if (cache[url]) return cache[url];
    const d = P.parseFromString(await (await fetch(url)).text(), 'text/html');
    const get = l => { const th = [...d.querySelectorAll('th,td')].find(x => x.innerText.trim() === l); return th && th.nextElementSibling ? th.nextElementSibling.innerText.trim() : ''; };
    return cache[url] = { name: get('Name'), created: get('Created Date'), from: get('From Location'), wo: get('Workorder'), so: get('Service Order'), desc: get('Description').replace(/\s+/g, ' ') };
  }
  async function lookup(s) {
    const u = base + '/warehouseManagements/default/list?' + new URLSearchParams({ 'WarehouseManagementsSearchForm[anyMixedAttributes]': s, 'WarehouseManagementsSearchForm[anyMixedAttributesScope][]': 'identityNumber', ajax: 'list-view' });
    const d = P.parseFromString(await (await fetch(u)).text(), 'text/html');
    const rows = [...d.querySelectorAll('table.items tbody tr')].map(tr => { const c = [...tr.cells].map(x => x.innerText.trim()); const st = [...tr.querySelectorAll('a')].map(a => a.getAttribute('href')).find(h => h && h.includes('stockTransfers')); return { avail: c[2], wh: c[5], strf: c[6], id: c[9], url: st }; }).filter(r => r.id && r.id.toLowerCase() === s.toLowerCase());
    const latest = rows[0], ws = rows.find(r => r.url);
    const st = ws ? await strf(ws.url) : null;
    return classify(rows.length, latest, ws, st, s);
  }
  const SPARE = /spare|สแปร|คืน|เก็บอุปกรณ์กลับ|เก็บกลับ|ยกเลิกใช้งาน/i, INST = /ติดตั้ง|ใช้ 2 ตัว|replace|ทดแทนตัวเสีย/i;
  function classify(n, latest, ws, st, sn) {
    const o = { sn, crm_wh: latest ? latest.wh : '', strf: st ? st.name : '', strf_date: st ? st.created : '', from: st ? st.from : '', wo: st ? st.wo : '', so: st ? st.so : '', desc: st ? st.desc.slice(0, 500) : '' };
    const desc = o.desc, set = (res, why) => Object.assign(o, { res, why });
    if (!n) set('ไม่มั่นใจ', 'ค้น Serial ในเว็บไม่เจอ');
    else if (!o.crm_wh.startsWith(WH)) set('ไม่มั่นใจ', 'แถวล่าสุดในเว็บแสดง ' + o.crm_wh + ' (Available ' + latest.avail + ')');
    else if (!st) set('Spare', 'ไม่มีเลข STRF');
    else if (o.from.startsWith('BKK6')) set('ไม่มั่นใจ', 'โอนมาจากคลังแผนก O&M น่าจะเป็นเครื่องมือ');
    else if (o.from.startsWith('ASSET@')) { if (/ติดตั้งปลายทาง/.test(desc) && !/เปลี่ยน/.test(desc)) set('ไม่มั่นใจ', 'โอนกลับจาก ' + o.from + ' แต่ Description เขียนว่าติดตั้ง'); else set('Spare', 'โอนกลับจาก ' + o.from + ' (คืนกลับมา)'); }
    else if (SPARE.test(desc) && INST.test(desc)) set('ไม่มั่นใจ', 'Description มีทั้งติดตั้งและ Spare ในใบเดียวกัน');
    else if (SPARE.test(desc)) set('Spare', 'Description ระบุ Spare/คืน');
    else if (o.wo || o.so) set('ติดตั้ง', 'มี WO/SO ต้องใช้กับงานนี้เท่านั้น');
    else if (desc) set('ติดตั้ง', 'Description ระบุงาน');
    else set('ไม่มั่นใจ', 'STRF ไม่มี Description / WO / SO');
    if (latest && ws && latest !== ws) o.why += '; แถวล่าสุดไม่มี STRF ใช้ STRF ก่อนหน้า';
    return o;
  }

  let done = 0, errs = 0, buf = [];
  const t0 = Date.now(), queue = sns.slice();
  const flush = async () => { if (!buf.length) return; const b = buf; buf = []; try { const r = await api({ action: 'enrich', items: b }); if (r.error) throw r.error; } catch (e) { errs += b.length; } };
  async function worker() {
    while (queue.length) {
      const s = queue.shift();
      try { buf.push(await lookup(s)); } catch (e) { errs++; }
      done++;
      const left = Math.ceil((Date.now() - t0) / done * (sns.length - done) / 60000);
      T(`เช็คใน CRM แล้ว ${done} / ${sns.length} · เหลือประมาณ ${left} นาที${errs ? ' · ผิดพลาด ' + errs : ''}`);
      box.querySelector('#cpnF').style.width = (done / sns.length * 100) + '%';
      if (buf.length >= 10) await flush();
    }
  }
  await Promise.all([worker(), worker()]);
  await flush();
  T(`เสร็จแล้ว ${done} ตัว${errs ? ' (ผิดพลาด ' + errs + ' ตัว กดปุ่มอีกครั้งแล้วเลือก Cancel เพื่อเช็คเฉพาะที่ค้าง)' : ''} · กลับไปดูผลในแอปได้เลย`);
  window.__cpnEnrichRunning = false;
})();
