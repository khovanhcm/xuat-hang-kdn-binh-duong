/* Xuất hàng KDN Bình Dương – tự động logistic.thegioididong.com
   Tool chỉ điền và chọn sẵn. Các nút chốt (Tạo YC, Hoàn tất bàn giao, Tạo và in bill) do người dùng tự bấm. */
(() => {
  const BASE = 'https://khovanhcm.github.io/xuat-hang-kdn-binh-duong/';
  if (window.__kdnLoaded) { window.__kdnShow && window.__kdnShow(); return; } window.__kdnLoaded = true;
  const store = { get: async () => { try { return { kdn: JSON.parse(localStorage.getItem('kdn-xuat-hang') || 'null') }; } catch (e) { return {}; } }, set: async o => { try { localStorage.setItem('kdn-xuat-hang', JSON.stringify(o.kdn)); } catch (e) {} } };
  const needXLSX = () => window.XLSX ? Promise.resolve() : new Promise((ok, no) => { const s = document.createElement('script'); s.src = BASE + 'lib/xlsx.full.min.js'; s.onload = ok; s.onerror = () => no(new Error('Không tải được thư viện đọc Excel')); document.head.appendChild(s); });

  const DEF_SET = { ncc: 'Mutosi', w: 35, d: 37, r: 44, c: 109, dim: 'stack', doiTac: '561', hinhThuc: '105', khoLV: '50439', banIn: 1, autoKiem: true, delay: 900 };
  let S = { templet: [], seri: {}, co: [], route: {}, status: {}, set: { ...DEF_SET }, files: {} };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const norm = s => String(s ?? '').toUpperCase().replace(/\s+/g, ' ').trim();
  const num = s => { const m = String(s ?? '').match(/\d+/); return m ? String(+m[0]) : ''; };
  const txt = el => (el.innerText ?? el.textContent) || '';
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));

  async function load() { const d = await store.get(); if (d.kdn) S = { ...S, ...d.kdn, set: { ...DEF_SET, ...(d.kdn.set || {}) } }; }
  function save() { return store.set({ kdn: S }); }

  /* ---------- Đọc file Excel ---------- */
  function rowsOf(wb) { return wb.SheetNames.map(n => ({ name: n, rows: XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', raw: false }) })); }
  function findHeader(rows, need) { return rows.findIndex(r => need.every(k => r.some(c => norm(c).startsWith(norm(k))))); }
  function col(H, key) { return H.findIndex(c => norm(c).startsWith(norm(key))); }

  function parseFile(name, wb) {
    const out = [];
    for (const sh of rowsOf(wb)) {
      const R = sh.rows;
      let h;
      if ((h = findHeader(R, ['Mã OD', 'Thông tin liên hệ người nhận'])) >= 0) {
        const H = R[h], g = k => col(H, k);
        const iK = g('Chuỗi'), iT = g('Tên điểm bán'), iL = g('Thông tin liên hệ'), iPO = g('Số PO'), iSO = g('Mã SO'), iDO = g('Mã OD'), iHD = g('Số hóa đơn'), iX = g('Số Phiếu XK'), iSP = g('Mã SP'), iQ = g('Số lượng'), iKi = g('Tổng kiện');
        const list = R.slice(h + 1).filter(r => num(r[iK]) && num(r[iDO])).map(r => {
          const lh = String(r[iL]).split('-').map(x => x.trim()).filter(Boolean);
          return { kho: num(r[iK]), ten: r[iT], msnv: lh[0] || '', sdt: (lh[lh.length - 1] || '').replace(/\D/g, ''), po: String(r[iPO]).trim(), so: String(r[iSO]).trim(), do: String(r[iDO]).trim(), hd: r[iHD], pxk: String(r[iX]).trim(), sp: r[iSP], qty: +r[iQ] || 0, kien: +r[iKi] || +r[iQ] || 0 };
        });
        S.templet = list; S.files.templet = `${name} (${list.length} DO)`; out.push(`TEMPLET: ${list.length} DO`);
      } else if ((h = findHeader(R, ['Delivery', 'ID Serial'])) >= 0) {
        const H = R[h], iD = col(H, 'Delivery'), iS = col(H, 'ID Serial'), seri = {};
        let n = 0; for (const r of R.slice(h + 1)) { const d = String(r[iD]).trim(), s = String(r[iS]).trim(); if (d && s) { (seri[d] = seri[d] || []).push(s); n++; } }
        S.seri = seri; S.files.seri = `${name} (${Object.keys(seri).length} DO, ${n} serial)`; out.push(`LIST SERI: ${n} serial`);
      } else if ((h = findHeader(R, ['Mã yêu cầu chuyển kho', 'Số lượng'])) >= 0) {
        const H = R[h], iC = col(H, 'Mã yêu cầu chuyển kho'), iG = col(H, 'Ghi chú'), iN = col(H, 'Kho nhận'), iP = col(H, 'Tên sản phẩm'), iQ = col(H, 'Số lượng');
        const list = R.slice(h + 1).filter(r => r[iC]).map(r => ({ co: String(r[iC]).trim(), shop: num(String(r[iG]).trim() || r[iN]), sp: r[iP], qty: +r[iQ] || 0 }));
        S.co = list; S.files.co = `${name} (${new Set(list.map(x => x.co)).size} CO)`; out.push(`Lệnh CO: ${new Set(list.map(x => x.co)).size} mã CO`);
      } else if ((h = findHeader(R, ['Mã kho nhận'])) >= 0) {
        const H = R[h], iS = col(H, 'Mã kho nhận'), iT = col(H, 'Tên kho nhận'), iK = H.findIndex(c => norm(c).includes('KHO TT')), iTu = col(H, 'Tuyến');
        if (iK < 0) continue;
        const route = {}; for (const r of R.slice(h + 1)) { const s = num(r[iS]); if (s && /^\d+$/.test(String(r[iS]).trim())) route[s] = { ten: r[iT], ktt: String(r[iK]).trim(), tuyen: iTu >= 0 ? r[iTu] : '' }; }
        S.route = route; S.files.route = `${name} (${Object.keys(route).length} shop)`; out.push(`Lộ trình: ${Object.keys(route).length} shop`);
      }
    }
    return out;
  }

  /* ---------- Thao tác trên trang ---------- */
  const visible = el => el && el.offsetParent !== null;
  function setVal(el, v) {
    const proto = el.tagName === 'TEXTAREA' ? HTMLTextAreaElement.prototype : HTMLInputElement.prototype;
    Object.getOwnPropertyDescriptor(proto, 'value').set.call(el, v);
    for (const t of ['input', 'change', 'keyup', 'blur']) el.dispatchEvent(new Event(t, { bubbles: true }));
  }
  function pressEnter(el) {
    for (const t of ['keydown', 'keypress', 'keyup']) el.dispatchEvent(new KeyboardEvent(t, { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
  }
  function byText(sel, text, root = document) { const t = norm(text); return [...root.querySelectorAll(sel)].filter(visible).find(e => norm(e.textContent).includes(t)); }
  function fieldAfter(root, label) {
    const L = norm(label); const w = document.createTreeWalker(root, NodeFilter.SHOW_ELEMENT); let hit = false, n;
    while ((n = w.nextNode())) {
      if (!hit && n.children.length === 0 && norm(n.textContent).startsWith(L)) { hit = true; continue; }
      if (hit && /^(INPUT|SELECT|TEXTAREA)$/.test(n.tagName) && n.type !== 'hidden' && n.type !== 'checkbox') return n;
    }
    return null;
  }
  async function setSelect(sel, token) {
    if (!sel) return false;
    const opt = [...sel.options].find(o => norm(o.text).includes(norm(token)));
    if (opt) { sel.value = opt.value; sel.dispatchEvent(new Event('change', { bubbles: true })); return true; }
    // select2 tải theo từ khoá
    const box = sel.nextElementSibling && sel.nextElementSibling.querySelector('.select2-selection, .chosen-single');
    if (!box) return false;
    box.dispatchEvent(new MouseEvent('mousedown', { bubbles: true })); box.click(); await sleep(400);
    const s = document.querySelector('.select2-container--open .select2-search__field, .chosen-with-drop input');
    if (s) { setVal(s, token); await sleep(1200); }
    const r = [...document.querySelectorAll('.select2-results__option, .chosen-results li')].find(o => norm(o.textContent).includes(norm(token)));
    if (r) { r.dispatchEvent(new MouseEvent('mouseup', { bubbles: true })); r.click(); return true; }
    return false;
  }

  /* ---------- Bước 1: Yêu cầu lấy hàng – tick CO theo lộ trình ---------- */
  function coForKtt(ktt) {
    const shops = new Set(Object.entries(S.route).filter(([, v]) => !ktt || v.ktt === ktt).map(([k]) => k));
    return [...new Set(S.co.filter(x => !ktt || shops.has(x.shop)).map(x => x.co))];
  }
  function tickCO(codes) {
    let ok = 0; const miss = [];
    for (const c of codes) {
      const cell = [...document.querySelectorAll('td, div, span, a')].find(e => e.children.length === 0 && e.textContent.trim().startsWith(c));
      const row = cell && cell.closest('tr');
      const cb = row && row.querySelector('input[type=checkbox]');
      if (cb) { if (!cb.checked) cb.click(); ok++; } else miss.push(c);
    }
    return { ok, miss };
  }

  /* ---------- Bước 5: Kiểm hàng – tự nhập serial theo DO ---------- */
  function doOnPage() {
    const t = txt(document.body); const i = t.indexOf('Nơi nhận');
    const seg = i >= 0 ? t.slice(i, i + 300) : t;
    const m = seg.match(/-{2,}\s*(\d{10})/) || seg.match(/\b(5\d{9})\b/);
    return m ? m[1] : '';
  }
  function scanInput() { return [...document.querySelectorAll('input')].filter(visible).find(e => /mã kiện|kiện\/sp|kiện\/ sp/i.test(e.placeholder || '')); }
  async function kiemHang(doNo, log) {
    const list = S.seri[doNo];
    if (!list || !list.length) return log(`Không có serial cho DO ${doNo} trong file LIST SERI.`, 'err');
    const inp = scanInput(); if (!inp) return log('Không thấy ô "Nhập/quét mã kiện/sp".', 'err');
    let n = 0;
    for (const s of list) {
      if (txt(document.body).includes(s)) { log(`Đã có: ${s}`); n++; continue; }
      inp.focus(); setVal(inp, s); pressEnter(inp); await sleep(S.set.delay);
      if (!txt(document.body).includes(s)) {
        const btn = inp.parentElement && [...inp.parentElement.querySelectorAll('button, a, span.input-group-btn button')].find(visible);
        if (btn) { btn.click(); await sleep(S.set.delay); }
      }
      if (txt(document.body).includes(s)) { n++; log(`✓ ${s}`); } else log(`✗ Chưa nhận: ${s}`, 'err');
    }
    log(`Đã nhập ${n}/${list.length} serial của DO ${doNo}.`, n === list.length ? 'ok' : 'err');
    if (n === list.length) {
      S.status[doNo] = { ...(S.status[doNo] || {}), kiem: Date.now() }; await save();
      if (S.set.autoKiem) { const b = byText('button, a', 'Hoàn tất kiểm hàng'); if (b) { await sleep(500); b.click(); log('Đã bấm "Hoàn tất kiểm hàng". Anh/chị kiểm tra rồi tự bấm "Hoàn tất bàn giao".', 'ok'); } }
    }
  }

  /* ---------- Bước 6: Tạo chứng từ vận chuyển ---------- */
  function voucherModal() {
    const h = [...document.querySelectorAll('h1,h2,h3,h4,h5,div,span')].filter(visible).find(e => e.children.length === 0 && norm(e.textContent).startsWith('TẠO CHỨNG TỪ VẬN CHUYỂN'));
    if (!h) return null; let m = h; while (m && !(m.querySelector('textarea') && m.querySelectorAll('input').length > 3)) m = m.parentElement; return m;
  }
  function khoOfVoucher() {
    const rows = [...document.querySelectorAll('tr')].filter(r => { const c = r.querySelector('input[type=checkbox]'); return c && c.checked; });
    for (const r of rows) { const m = txt(r).match(/\b(\d{3,6})\s*-\s*\1\b/); if (m) return String(+m[1]); }
    const g = txt(document.body).match(/\b(\d{3,6})\s*-\s*\1\s*-\s*[A-Z]{2,4}_/); return g ? String(+g[1]) : '';
  }
  async function dienChungTu(log, khoManual) {
    const md = voucherModal(); if (!md) return log('Chưa mở form "Tạo chứng từ vận chuyển". Chọn Mã SC rồi bấm "Tạo chứng từ" trước.', 'err');
    const kho = khoManual || khoOfVoucher(); if (!kho) return log('Không xác định được mã kho nhận. Nhập tay mã kho rồi bấm lại.', 'err');
    let rows = S.templet.filter(x => x.kho === kho);
    if (!rows.length) return log(`Kho ${kho} không có trong file TEMPLET.`, 'err');
    const note = fieldAfter(md, 'Ghi chú'); const pre = note ? note.value : '';
    const mN = pre.match(/-\s*(\d+)\s*\]/); const nSys = mN ? +mN[1] : 0;
    const pending = rows.filter(x => S.status[x.do]?.kiem && !S.status[x.do]?.ct);
    if (pending.length) rows = pending;
    rows.sort((a, b) => (!!S.status[a.do]?.ct - !!S.status[b.do]?.ct) || ((S.status[a.do]?.kiem || 9e15) - (S.status[b.do]?.kiem || 9e15)));
    let N = rows.reduce((a, x) => a + x.qty, 0);
    if (nSys && nSys !== N) {
      const pick = []; let s = 0; for (const x of rows) { if (s + x.qty <= nSys) { pick.push(x); s += x.qty; } if (s === nSys) break; }
      log(`Lưu ý: hệ thống ghi ${nSys} SP, kho ${kho} trong TEMPLET có ${N} SP (${rows.length} DO). Đã chọn DO ${pick.map(x => x.do).join(', ')} — anh/chị kiểm tra dòng PO – DO trong ghi chú.`, 'err');
      if (s === nSys) rows = pick; N = nSys;
    }
    const kien = N, st = S.set;
    const D = st.dim === 'stack' ? st.d * N : st.d;
    const fill = (lb, v) => { const f = fieldAfter(md, lb); if (f) setVal(f, String(v)); else log(`Không thấy ô "${lb}"`, 'err'); };
    fill('Trọng lượng', st.w * N); fill('Số lượng kiện', kien); fill('Dài', D); fill('Rộng', st.r); fill('Cao', st.c);
    const dk = fieldAfter(md, 'Đóng kiện'); if (dk && dk.tagName === 'SELECT') await setSelect(dk, 'gỗ');
    if (!(await setSelect(fieldAfter(md, 'Đối tác vận chuyển'), st.doiTac))) log(`Chưa chọn được Đối tác ${st.doiTac}`, 'err');
    await sleep(600);
    if (!(await setSelect(fieldAfter(md, 'Hình thức vận chuyển'), st.hinhThuc))) log(`Chưa chọn được Hình thức ${st.hinhThuc}`, 'err');
    const r0 = rows[0]; fill('Họ Tên Người nhận', r0.msnv); fill('SĐT Người nhận', r0.sdt);
    if (note) {
      const first = (pre.split('\n')[0] || `Hàng hóa [${st.ncc} - ${N}]`).trim();
      const ktt = S.route[kho]?.ktt;
      const lines = [first, ...rows.map(x => `${x.po}- ${x.do} - ${x.pxk}`), `Kho ${kho}${ktt ? ' - KTT ' + ktt : ''}`];
      setVal(note, lines.join('\n'));
    }
    if (!(await setSelect(fieldAfter(md, 'Chọn kho làm việc'), st.khoLV))) log(`Chưa chọn được kho làm việc ${st.khoLV}`, 'err');
    fill('Số bản in', st.banIn);
    const btn = byText('button, a', 'Tạo và in bill', md);
    if (btn && !btn.__kdn) { btn.__kdn = 1; btn.addEventListener('click', () => { rows.forEach(x => S.status[x.do] = { ...(S.status[x.do] || {}), ct: Date.now() }); save(); }); }
    log(`Đã điền chứng từ kho ${kho}: ${N} SP, ${st.w * N} kg, ${D}×${st.r}×${st.c}, DO ${rows.map(x => x.do).join(', ')}. Anh/chị kiểm tra lại rồi tự bấm "Tạo và in bill".`, 'ok');
  }

  /* ---------- Giao diện ---------- */
  const host = document.createElement('div'); host.id = 'kdn-host'; document.documentElement.appendChild(host);
  const root = host.attachShadow({ mode: 'open' });
  root.innerHTML = `<style>
  :host{all:initial}
  *{box-sizing:border-box;font-family:system-ui,"Segoe UI",sans-serif}
  .fab{position:fixed;right:16px;bottom:16px;font-size:15px!important;z-index:2147483646;background:#16288a;color:#ffd200;border:0;border-radius:24px;padding:10px 16px;font:700 14px system-ui;cursor:pointer;box-shadow:0 4px 14px #0005}
  .pn{position:fixed;right:16px;bottom:64px;z-index:2147483647;width:380px;max-height:78vh;display:flex;flex-direction:column;background:#fff;color:#0d1640;border-radius:14px;box-shadow:0 10px 40px #0006;font-size:14px;overflow:hidden}
  .hd{display:flex;align-items:center;gap:10px;padding:10px 12px;border-bottom:1px solid #e3e7f3}
  .hd img{height:30px;border-radius:5px}.hd b{flex:1;font-size:14px}.hd button{background:none;border:0;font-size:20px;cursor:pointer;color:#5a6488}
  .tabs{display:flex;border-bottom:1px solid #e3e7f3}.tabs button{flex:1;padding:9px;border:0;background:none;cursor:pointer;font:600 13px system-ui;color:#5a6488}.tabs button.on{color:#16288a;box-shadow:inset 0 -3px #ffd200}
  .bd{padding:12px;overflow:auto;flex:1}
  .btn{background:#16288a;color:#fff;border:0;border-radius:8px;padding:9px 12px;font:600 13px system-ui;cursor:pointer;width:100%;margin-top:8px}
  .btn.g{background:#fff;color:#16288a;border:1px solid #c9d0ea}
  label{display:block;font-size:12px;color:#5a6488;margin:8px 0 3px}
  input,select{width:100%;padding:7px 9px;border:1px solid #c9d0ea;border-radius:7px;font:14px system-ui}
  .row{display:grid;grid-template-columns:1fr 1fr;gap:8px}.row3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px}
  .ctx{background:#f3f6ff;border-radius:10px;padding:10px;margin-bottom:6px}.ctx h4{margin:0 0 4px;font-size:13px}
  .f{font-size:12px;color:#5a6488;margin:3px 0}.f b{color:#0d1640}
  .log{margin-top:10px;font-size:12px;max-height:180px;overflow:auto;border-top:1px solid #e3e7f3;padding-top:6px}
  .log div{padding:2px 0}.ok{color:#1a7f4b}.err{color:#c2255c}
  .chk{display:flex;gap:8px;align-items:center;margin-top:8px;font-size:13px}.chk input{width:auto}
  </style>
  <button class="fab" id="fab">⚡ Tự động KDN</button>
  <div class="pn" id="pn" hidden>
    <div class="hd"><img id="logo" alt="Thợ Điện máy XANH"><b>Xuất hàng KDN Bình Dương</b><button id="x" title="Đóng">×</button></div>
    <div class="tabs"><button data-t="page" class="on">Trang này</button><button data-t="data">Dữ liệu</button><button data-t="set">Cài đặt</button></div>
    <div class="bd">
      <div data-p="page"><div id="ctx"></div><div class="log" id="log"></div></div>
      <div data-p="data" hidden>
        <label>Chọn file Excel (TEMPLET, LIST SERI, Lệnh CO, Lộ trình) – chọn nhiều file cùng lúc</label>
        <input type="file" id="files" multiple accept=".xlsx,.xls,.csv">
        <div id="fs" style="margin-top:8px"></div>
        <button class="btn g" id="clr">Xoá dữ liệu đã nạp</button>
      </div>
      <div data-p="set" hidden>
        <label>Nhà cung cấp</label><input id="s_ncc">
        <div class="row3"><div><label>Trọng lượng 1 SP (kg)</label><input id="s_w" type="number"></div><div><label>Dài (cm)</label><input id="s_d" type="number"></div><div><label>Rộng (cm)</label><input id="s_r" type="number"></div></div>
        <div class="row"><div><label>Cao (cm)</label><input id="s_c" type="number"></div><div><label>Kích thước khi nhiều SP</label><select id="s_dim"><option value="stack">Dài × số SP</option><option value="one">Giữ kích thước 1 kiện</option></select></div></div>
        <div class="row"><div><label>Mã đối tác vận chuyển</label><input id="s_doiTac"></div><div><label>Mã hình thức vận chuyển</label><input id="s_hinhThuc"></div></div>
        <div class="row"><div><label>Kho làm việc</label><input id="s_khoLV"></div><div><label>Số bản in</label><input id="s_banIn" type="number"></div></div>
        <label>Thời gian chờ giữa 2 lần nhập serial (ms)</label><input id="s_delay" type="number">
        <div class="chk"><input type="checkbox" id="s_autoKiem"> Tự bấm "Hoàn tất kiểm hàng" khi đủ serial</div>
        <button class="btn" id="sv">Lưu cài đặt</button>
      </div>
    </div>
  </div>`;
  const $ = id => root.getElementById(id);
  $('logo').src = BASE + 'logo.jpg';
  $('logo').onerror = () => $('logo').remove();
  $('fab').onclick = () => { $('pn').hidden = !$('pn').hidden; if (!$('pn').hidden) renderCtx(); };
  $('x').onclick = () => $('pn').hidden = true;
  root.querySelectorAll('.tabs button').forEach(b => b.onclick = () => {
    root.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x === b));
    root.querySelectorAll('[data-p]').forEach(p => p.hidden = p.dataset.p !== b.dataset.t);
    if (b.dataset.t === 'page') renderCtx(); if (b.dataset.t === 'data') renderFiles(); if (b.dataset.t === 'set') renderSet();
  });
  function log(msg, cls = '') { const d = document.createElement('div'); d.className = cls; d.textContent = new Date().toLocaleTimeString('vi-VN') + ' · ' + msg; $('log').prepend(d); }

  function renderFiles() {
    const f = S.files, k = (key, lb) => `<div class="f">${lb}: <b>${esc(f[key] || 'chưa nạp')}</b></div>`;
    const done = Object.values(S.status).filter(x => x.kiem).length, ct = Object.values(S.status).filter(x => x.ct).length;
    $('fs').innerHTML = k('templet', 'TEMPLET') + k('seri', 'LIST SERI') + k('co', 'Lệnh CO') + k('route', 'Lộ trình') + `<div class="f">Tiến độ: <b>${done}</b> DO đã kiểm · <b>${ct}</b> DO đã tạo chứng từ</div>`;
  }
  $('files').onchange = async e => {
    for (const file of e.target.files) {
      try { await needXLSX(); const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' }); const r = parseFile(file.name, wb); log(`${file.name}: ${r.join(', ') || 'không nhận dạng được'}`, r.length ? 'ok' : 'err'); }
      catch (er) { log(`${file.name}: lỗi ${er.message}`, 'err'); }
    }
    if (S.templet.length) S.status = Object.fromEntries(Object.entries(S.status).filter(([k]) => S.templet.some(x => x.do === k)));
    await save(); renderFiles(); e.target.value = '';
  };
  $('clr').onclick = async () => { S = { ...S, templet: [], seri: {}, co: [], route: {}, status: {}, files: {} }; await save(); renderFiles(); };

  const SK = ['ncc', 'w', 'd', 'r', 'c', 'dim', 'doiTac', 'hinhThuc', 'khoLV', 'banIn', 'delay'];
  function renderSet() { SK.forEach(k => $('s_' + k).value = S.set[k]); $('s_autoKiem').checked = !!S.set.autoKiem; }
  $('sv').onclick = async () => { SK.forEach(k => { const v = $('s_' + k).value; S.set[k] = $('s_' + k).type === 'number' ? +v : v; }); S.set.autoKiem = $('s_autoKiem').checked; await save(); log('Đã lưu cài đặt.', 'ok'); };

  function renderCtx() {
    const p = location.pathname.toLowerCase(), c = $('ctx');
    if (p.includes('requestpreparegoods')) {
      const ktts = [...new Set(Object.values(S.route).map(v => v.ktt))].filter(Boolean).sort();
      c.innerHTML = `<div class="ctx"><h4>Bước 1 · Chọn CO theo lộ trình</h4><div class="f">Tìm kiếm danh sách "Chưa tạo YC" trước, rồi chọn Kho TT phụ trách.</div>
        <label>Kho TT phụ trách (từ file lộ trình)</label><select id="ktt"><option value="">Tất cả CO trong file lệnh CO</option>${ktts.map(k => `<option>${esc(k)}</option>`).join('')}</select>
        <button class="btn" id="go">Tick các CO thuộc lộ trình</button><div class="f">Sau đó anh/chị tự bấm "Tạo yêu cầu" và chọn nhân viên soạn.</div></div>`;
      c.querySelector('#go').onclick = () => {
        if (!S.co.length) return log('Chưa nạp file Lệnh CO.', 'err');
        const codes = coForKtt(c.querySelector('#ktt').value), r = tickCO(codes);
        log(`Đã tick ${r.ok}/${codes.length} CO.${r.miss.length ? ' Không thấy trên trang: ' + r.miss.join(', ') : ''}`, r.miss.length ? 'err' : 'ok');
      };
    } else if (p.includes('tmsdeliverypallet') && scanInput()) {
      const d = doOnPage(), list = S.seri[d] || [];
      c.innerHTML = `<div class="ctx"><h4>Bước 5 · Kiểm hàng theo pallet</h4><label>Mã DO (tự đọc từ "Nơi nhận")</label><input id="do" value="${esc(d)}">
        <div class="f">Serial trong file: <b>${list.length}</b> ${list.map(esc).join(', ')}</div>
        <button class="btn" id="go">Tự nhập serial</button></div>`;
      c.querySelector('#go').onclick = () => kiemHang(c.querySelector('#do').value.trim(), log);
    } else if (p.includes('createtransportvoucher')) {
      const k = khoOfVoucher();
      c.innerHTML = `<div class="ctx"><h4>Bước 6 · Tạo chứng từ vận chuyển</h4><div class="f">Tick Mã SC → bấm "Tạo chứng từ" để mở form, rồi bấm nút dưới.</div>
        <label>Mã kho nhận (tự đọc, sửa nếu sai)</label><input id="kho" value="${esc(k)}">
        <button class="btn" id="go">Điền chứng từ</button></div>`;
      c.querySelector('#go').onclick = () => dienChungTu(log, c.querySelector('#kho').value.trim());
    } else {
      c.innerHTML = `<div class="ctx"><h4>Chưa có thao tác cho trang này</h4><div class="f">Tool hỗ trợ 3 trang: Yêu cầu lấy hàng · Kiểm hàng theo pallet (TMSDeliveryPallet) · Tạo chứng từ vận chuyển hàng Pallet.</div></div>`;
    }
  }

  window.__kdnShow = () => { $('pn').hidden = false; renderCtx(); };
  load().then(() => { window.__kdnShow(); let last = ''; setInterval(() => { const k = location.href + (scanInput() ? 1 : 0) + (voucherModal() ? 1 : 0); if (k !== last) { last = k; if (!$('pn').hidden) renderCtx(); } }, 1500); });
})();
