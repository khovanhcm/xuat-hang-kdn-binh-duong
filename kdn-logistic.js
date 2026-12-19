/* Xuất hàng KDN Bình Dương – chạy tự động trên logistic.thegioididong.com (nạp bằng bookmark).
   Mở khung điều khiển phủ màn hình: bên trái là bảng điều khiển, bên phải là trang Logistic chạy trong khung.
   Lượt 1: tìm và tick CO, chọn sẵn NV soạn → người dùng bấm xác nhận tạo yêu cầu.
   Lượt 2: chạy lần lượt từng pallet: tạo đợt bàn giao → quét serial → hoàn tất kiểm hàng → hoàn tất bàn giao
           → tạo chứng từ vận chuyển → tạo và in bill. */
(() => {
  const BASE = 'https://khovanhcm.github.io/xuat-hang-kdn-binh-duong/';
  if (window.__kdnLoaded) { window.__kdnShow && window.__kdnShow(); return; }
  if (!/logistic\.thegioididong\.com$/.test(location.hostname)) { alert('Hãy mở trang Logistic rồi bấm lại bookmark.'); return; }
  window.__kdnLoaded = true;

  const KEY = 'kdn-xuat-hang';
  const DEF_SET = { ncc: 'Mutosi', khoXuat: '50439', nvSoan: '83281', w: 35, d: 37, r: 44, c: 109, dim: 'stack', doiTac: '561', hinhThuc: '105', khoIn: '50439', banIn: 1, sheetUrl: '' };
  let S = { templet: [], seri: {}, co: [], route: {}, done: {}, track: [], hist: [], set: { ...DEF_SET }, files: {} };
  try { const d = JSON.parse(localStorage.getItem(KEY) || 'null'); if (d) S = { ...S, ...d, set: { ...DEF_SET, ...(d.set || {}) }, done: d.done || {}, track: d.track || [], hist: d.hist || [] }; } catch (e) {}
  const save = () => { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) {} };
  const sleep = ms => new Promise(r => setTimeout(r, ms));
  const norm = s => String(s ?? '').toUpperCase().replace(/\s+/g, ' ').trim();
  const num = s => { const m = String(s ?? '').match(/\d+/); return m ? String(+m[0]) : ''; };
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const needLib = (name, test) => test() ? Promise.resolve() : new Promise((ok, no) => { const s = document.createElement('script'); s.src = BASE + 'lib/' + name; s.onload = ok; s.onerror = () => no(new Error('Không tải được ' + name)); document.head.appendChild(s); });
  const needXLSX = () => window.XLSX ? Promise.resolve() : new Promise((ok, no) => { const s = document.createElement('script'); s.src = BASE + 'lib/xlsx.full.min.js'; s.onload = ok; s.onerror = () => no(new Error('Không tải được thư viện đọc Excel')); document.head.appendChild(s); });

  /* ================= ĐỌC FILE EXCEL ================= */
  const findHeader = (R, need) => R.findIndex(r => need.every(k => r.some(c => norm(c).startsWith(norm(k)))));
  const col = (H, k) => H.findIndex(c => norm(c).startsWith(norm(k)));
  function parseFile(name, wb) {
    const out = [];
    for (const n of wb.SheetNames) {
      const R = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', raw: false }); let h;
      if ((h = findHeader(R, ['Mã OD', 'Thông tin liên hệ người nhận'])) >= 0) {
        const H = R[h], g = k => col(H, k), iK = g('Chuỗi'), iT = g('Tên điểm bán'), iL = g('Thông tin liên hệ'), iPO = g('Số PO'), iDO = g('Mã OD'), iX = g('Số Phiếu XK'), iQ = g('Số lượng'),
          iTG = g('Thời gian gửi'), iDC = g('Địa Chỉ Giao Hàng'), iTi = g('Tỉnh giao hàng đến'), iHD = g('Số hóa đơn'), iSP = g('Mã SP'), iTen = g('Tên hàng hóa'), iHan = g('Hạn PO');
        const v = (r, i) => i >= 0 ? String(r[i]).trim() : '';
        S.templet = R.slice(h + 1).filter(r => num(r[iK]) && num(r[iDO])).map(r => {
          const lh = String(r[iL]).split('-').map(x => x.trim()).filter(Boolean);
          return { kho: num(r[iK]), ten: r[iT], msnv: lh[0] || '', sdt: (lh[lh.length - 1] || '').replace(/\D/g, ''), po: String(r[iPO]).trim(), do: String(r[iDO]).trim(), pxk: String(r[iX]).trim(), qty: +r[iQ] || 0,
            ngayBk: v(r, iTG), diachi: v(r, iDC), tinh: v(r, iTi), hd: v(r, iHD), masp: v(r, iSP), tensp: v(r, iTen), hanpo: v(r, iHan) };
        });
        S.files.templet = `${name} (${S.templet.length} DO)`; out.push(`PO/TEMPLET: ${S.templet.length} DO`);
      } else if ((h = findHeader(R, ['Delivery', 'ID Serial'])) >= 0) {
        const H = R[h], iD = col(H, 'Delivery'), iS = col(H, 'ID Serial'), seri = {}; let c = 0;
        for (const r of R.slice(h + 1)) { const d = String(r[iD]).trim(), s = String(r[iS]).trim(); if (d && s) { (seri[d] = seri[d] || []).push(s); c++; } }
        S.seri = seri; S.files.seri = `${name} (${c} serial)`; out.push(`LIST SERI: ${c} serial`);
      } else if ((h = findHeader(R, ['Mã yêu cầu chuyển kho', 'Số lượng'])) >= 0) {
        const H = R[h], iC = col(H, 'Mã yêu cầu chuyển kho'), iG = col(H, 'Ghi chú'), iN = col(H, 'Kho nhận');
        S.co = R.slice(h + 1).filter(r => r[iC]).map(r => ({ co: String(r[iC]).trim(), shop: num(String(r[iG]).trim() || r[iN]) }));
        S.files.co = `${name} (${new Set(S.co.map(x => x.co)).size} CO)`; out.push(`Lệnh CO: ${new Set(S.co.map(x => x.co)).size} CO`);
      } else if ((h = findHeader(R, ['Mã kho nhận'])) >= 0) {
        const H = R[h], iS = col(H, 'Mã kho nhận'), iK = H.findIndex(c => norm(c).includes('KHO TT'));
        if (iK < 0) continue; const route = {};
        for (const r of R.slice(h + 1)) if (/^\d+$/.test(String(r[iS]).trim())) route[num(r[iS])] = String(r[iK]).trim();
        S.route = route; S.files.route = `${name} (${Object.keys(route).length} shop)`; out.push(`Lộ trình: ${Object.keys(route).length} shop`);
      }
    }
    return out;
  }

  let pdfFiles = [];
  /* ================= GIAO DIỆN ================= */
  const ov = document.createElement('div'); ov.id = 'kdn-ov';
  ov.style.cssText = 'position:fixed;inset:0;z-index:2147483646;display:flex;background:#0b1640';
  document.body.appendChild(ov);
  const side = document.createElement('div'); side.style.cssText = 'width:390px;flex:none;height:100%;background:#fff';
  const frame = document.createElement('iframe'); frame.style.cssText = 'flex:1;height:100%;border:0;background:#fff';
  ov.append(side, frame);
  const root = side.attachShadow({ mode: 'open' });
  root.innerHTML = `<style>
  *{box-sizing:border-box;font-family:system-ui,"Segoe UI",Arial,sans-serif}
  .w{display:flex;flex-direction:column;height:100vh;color:#14213d;font-size:14px}
  .hd{display:flex;align-items:center;gap:10px;padding:10px 12px;border-bottom:3px solid #f7c600}
  .hd img{height:34px;border-radius:6px}.hd b{flex:1;font-size:15px;color:#13306b}
  .hd button{border:0;background:#eef1fa;border-radius:6px;padding:6px 9px;cursor:pointer;font-size:12px;font-weight:700;color:#13306b}
  .tabs{display:flex;border-bottom:1px solid #e3e7f3}.tabs button{flex:1;padding:9px;border:0;background:none;cursor:pointer;font-weight:700;font-size:13px;color:#5a6488}.tabs .on{color:#13306b;box-shadow:inset 0 -3px #f7c600}
  .bd{flex:1;overflow:auto;padding:12px}
  h4{margin:4px 0 6px;color:#13306b;font-size:14px}.box{border:1px solid #e3e7f3;border-radius:10px;padding:10px;margin-bottom:10px}
  .btn{display:block;width:100%;margin-top:8px;padding:9px;border:0;border-radius:8px;background:#13306b;color:#fff;font-weight:700;cursor:pointer;font-size:13px}
  .btn.y{background:#f7c600;color:#13306b}.btn.r{background:#c2255c}.btn.g{background:#fff;color:#13306b;border:1px solid #c9d0ea}.btn:disabled{opacity:.5;cursor:default}
  label{display:block;font-size:12px;color:#5a6488;margin:7px 0 3px}input,select{width:100%;padding:6px 8px;border:1px solid #c9d0ea;border-radius:7px;font-size:14px}
  .g2{display:grid;grid-template-columns:1fr 1fr;gap:8px}.g3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px}
  .f{font-size:12px;color:#5a6488;margin:3px 0}.f b{color:#14213d}
  table{width:100%;border-collapse:collapse;font-size:12px}th,td{border-bottom:1px solid #eef1fa;padding:4px 3px;text-align:left;vertical-align:top}th{color:#5a6488}
  td input{width:auto}.ok{color:#1a8a52}.err{color:#c2255c}.st{font-weight:700}
  .log{font-size:12px;border-top:1px solid #e3e7f3;max-height:32vh;overflow:auto;padding:6px 12px}.log div{padding:1px 0}
  </style>
  <div class="w">
    <div class="hd"><img id="logo" alt="Thợ Điện máy XANH"><b>Xuất hàng KDN Bình Dương</b><button id="mini" title="Thu nhỏ để thao tác trên Logistic">Thu nhỏ</button><button id="close">Đóng</button></div>
    <div class="tabs"><button data-t="run" class="on">Chạy</button><button data-t="tool">Tiện ích</button><button data-t="data">Dữ liệu</button><button data-t="set">Cài đặt</button></div>
    <div class="bd">
      <div data-p="run">
        <div class="box"><h4>Lượt 1 · Tạo yêu cầu lấy hàng</h4>
          <label>Kho TT phụ trách (từ kế hoạch chốt)</label><select id="ktt"></select>
          <button class="btn" id="r1">Tìm CO & tick sẵn</button>
          <div class="f">Tool tick CO và chọn sẵn NV soạn. Anh/chị kiểm tra trong khung bên phải rồi bấm xác nhận tạo yêu cầu. Sau đó soạn, chia hàng trên app.</div></div>
        <div class="box"><h4>Lượt 2 · Bàn giao & chứng từ (sau khi chia hàng)</h4>
          <button class="btn" id="r2a">1. Tải danh sách pallet chờ bàn giao</button>
          <div id="plist"></div>
          <button class="btn y" id="r2b" disabled>2. Bắt đầu chạy tự động</button>
          <button class="btn r" id="stop" disabled>Dừng</button></div>
      </div>
      <div data-p="tool" hidden>
        <div class="box"><h4>Gộp file PDF bill / chứng từ</h4>
          <label>Chọn các file PDF tải từ Logistic (có thể chọn nhiều lần, gộp theo thứ tự trong danh sách)</label>
          <input type="file" id="pdfs" multiple accept="application/pdf,.pdf"><div id="pdflist"></div>
          <button class="btn" id="pdfgo" disabled>Gộp thành 1 file PDF & tải về</button><button class="btn g" id="pdfclr">Xoá danh sách</button></div>
        <div class="box"><h4>Tracking theo NCC</h4>
          <div class="f" id="trinfo"></div>
          <button class="btn" id="trpo">Gửi data file PO đã nạp lên tracking</button>
          <button class="btn" id="trsend">Gửi kết quả pallet đã chạy lên tracking</button>
          <button class="btn g" id="trcopy">Copy toàn bộ (dán vào Excel/Sheet)</button>
          <button class="btn g" id="trclr">Xoá các dòng đã gửi</button>
          <div class="f" style="margin-top:6px">Tự up: nạp file PO là tự gửi lên tracking; chạy xong Lượt 2 tự gửi kết quả pallet.</div></div>
        <div class="box"><h4>Lịch sử up lên tracking (trên máy này)</h4><div id="hist"></div><button class="btn g" id="hclr">Xoá lịch sử</button></div>
      </div>
      <div data-p="data" hidden>
        <label>Chọn cùng lúc các file Excel: PO phân tuyến/TEMPLET, LIST SERI, Lệnh CO, Kế hoạch chốt</label>
        <input type="file" id="files" multiple accept=".xlsx,.xls,.csv"><div id="fs" style="margin-top:8px"></div>
        <button class="btn g" id="clr">Xoá dữ liệu đã nạp</button>
      </div>
      <div data-p="set" hidden>
        <div class="g2"><div><label>Kho xuất / bàn giao</label><input id="s_khoXuat"></div><div><label>NV soạn hàng</label><input id="s_nvSoan"></div></div>
        <div class="g2"><div><label>Nhà cung cấp</label><input id="s_ncc"></div><div><label>Trọng lượng 1 SP (kg)</label><input id="s_w" type="number"></div></div>
        <div class="g3"><div><label>Dài</label><input id="s_d" type="number"></div><div><label>Rộng</label><input id="s_r" type="number"></div><div><label>Cao</label><input id="s_c" type="number"></div></div>
        <label>Kích thước khi nhiều SP</label><select id="s_dim"><option value="stack">Dài × số SP</option><option value="one">Giữ kích thước 1 kiện</option></select>
        <div class="g3"><div><label>Đối tác VC</label><input id="s_doiTac"></div><div><label>Hình thức</label><input id="s_hinhThuc"></div><div><label>Số bản in</label><input id="s_banIn" type="number"></div></div>
        <label>Kho chọn máy in</label><input id="s_khoIn">
        <label>Link Apps Script của sheet tracking (Web app URL)</label><input id="s_sheetUrl" placeholder="https://script.google.com/macros/s/…/exec">
        <button class="btn" id="sv">Lưu cài đặt</button>
      </div>
    </div>
    <div class="log" id="log"></div>
  </div>`;
  const $ = id => root.getElementById(id);
  $('logo').src = BASE + 'logo.jpg'; $('logo').onerror = () => $('logo').remove();
  const log = (m, c = '') => { const d = document.createElement('div'); d.className = c; d.textContent = new Date().toLocaleTimeString('vi-VN') + ' · ' + m; $('log').prepend(d); };
  let mini = false;
  $('mini').onclick = () => { mini = !mini; ov.style.inset = mini ? 'auto 12px 12px auto' : '0'; ov.style.width = mini ? '390px' : ''; ov.style.height = mini ? '70vh' : ''; frame.style.display = mini ? 'none' : ''; $('mini').textContent = mini ? 'Mở rộng' : 'Thu nhỏ'; };
  $('close').onclick = () => { if (running && !confirm('Đang chạy, đóng sẽ dừng. Đóng?')) return; stopReq = true; ov.style.display = 'none'; };
  window.__kdnShow = () => { ov.style.display = 'flex'; };
  root.querySelectorAll('.tabs button').forEach(b => b.onclick = () => {
    root.querySelectorAll('.tabs button').forEach(x => x.classList.toggle('on', x === b));
    root.querySelectorAll('[data-p]').forEach(p => p.hidden = p.dataset.p !== b.dataset.t);
    renderAll();
  });
  function renderAll() {
    const f = S.files, k = (key, lb) => `<div class="f">${lb}: <b>${esc(f[key] || 'chưa nạp')}</b></div>`;
    $('fs').innerHTML = k('templet', 'PO phân tuyến / TEMPLET') + k('seri', 'LIST SERI') + k('co', 'Lệnh CO') + k('route', 'Kế hoạch chốt (lộ trình)');
    const ktts = [...new Set(Object.values(S.route))].filter(Boolean).sort();
    $('ktt').innerHTML = `<option value="">Tất cả CO trong file lệnh CO</option>` + ktts.map(x => `<option>${esc(x)}</option>`).join('');
    Object.keys(DEF_SET).forEach(k => { const e = $('s_' + k); if (e) e.value = S.set[k]; });
    const nw = S.track.filter(r => !r.sent).length;
    $('trinfo').innerHTML = `Đã ghi nhận <b>${S.track.length}</b> pallet · chưa gửi lên sheet: <b>${nw}</b>${S.set.sheetUrl ? '' : '<br>Chưa có link Apps Script (tab Cài đặt).'}`;
    $('hist').innerHTML = S.hist.length ? `<table><thead><tr><th>Thời gian</th><th>Nội dung</th><th>Dòng</th><th>Kết quả</th></tr></thead><tbody>${S.hist.map(h => `<tr><td>${esc(h.at)}</td><td>${esc(h.kind)}<div class="f">${esc(h.file)}</div></td><td>${h.n}</td><td class="${h.ok ? 'ok' : 'err'}">${esc(h.res)}</td></tr>`).join('')}</tbody></table>` : '<div class="f">Chưa có lần nào.</div>';
    $('pdflist').innerHTML = pdfFiles.map((f, i) => `<div class="f">${i + 1}. ${esc(f.name)}</div>`).join('');
    $('pdfgo').disabled = pdfFiles.length < 1;
  }

  $('files').onchange = async e => {
    const before = S.files.templet;
    for (const file of e.target.files) {
      try { await needXLSX(); const r = parseFile(file.name, XLSX.read(await file.arrayBuffer(), { type: 'array' })); log(`${file.name}: ${r.join(', ') || 'không nhận dạng được'}`, r.length ? 'ok' : 'err'); }
      catch (er) { log(`${file.name}: lỗi ${er.message}`, 'err'); }
    }
    save(); renderAll(); e.target.value = '';
    if (S.files.templet && S.files.templet !== before && S.templet.length) { log('Tự up data file PO lên tracking…'); await upload('File PO', S.files.templet, poRows()); }
  };
  $('clr').onclick = () => { S = { ...S, templet: [], seri: {}, co: [], route: {}, files: {} }; save(); renderAll(); };
  $('sv').onclick = () => { Object.keys(DEF_SET).forEach(k => { const e = $('s_' + k); if (e) S.set[k] = e.type === 'number' ? +e.value : e.value.trim(); }); save(); log('Đã lưu cài đặt.', 'ok'); };
  /* ---------- Gộp PDF ---------- */
  $('pdfs').onchange = e => { pdfFiles.push(...e.target.files); e.target.value = ''; renderAll(); };
  $('pdfclr').onclick = () => { pdfFiles = []; renderAll(); };
  $('pdfgo').onclick = async () => {
    try {
      $('pdfgo').disabled = true; log(`Đang gộp ${pdfFiles.length} file PDF…`);
      await needLib('pdf-lib.min.js', () => window.PDFLib);
      const out = await PDFLib.PDFDocument.create(); let pages = 0;
      for (const f of pdfFiles) {
        const src = await PDFLib.PDFDocument.load(await f.arrayBuffer(), { ignoreEncryption: true });
        const cp = await out.copyPages(src, src.getPageIndices()); cp.forEach(p => out.addPage(p)); pages += cp.length;
      }
      const blob = new Blob([await out.save()], { type: 'application/pdf' });
      const d = new Date(), stamp = `${String(d.getDate()).padStart(2, '0')}-${String(d.getMonth() + 1).padStart(2, '0')}-${d.getFullYear()}_${String(d.getHours()).padStart(2, '0')}${String(d.getMinutes()).padStart(2, '0')}`;
      const a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = `Bill_KDN_${S.set.ncc}_${stamp}.pdf`; document.body.appendChild(a); a.click(); a.remove();
      log(`Đã gộp ${pdfFiles.length} file, ${pages} trang → ${a.download}`, 'ok');
    } catch (e) { log('Gộp PDF lỗi: ' + e.message, 'err'); }
    renderAll();
  };
  /* ---------- Tracking ---------- */
  const TR_COLS = ['Ngày', 'NCC', 'Pallet', 'DO', 'PO', 'Phiếu XK', 'Kho nhận', 'Tên kho', 'KTT phụ trách', 'SL', 'Serial', 'Kg', 'Kích thước (cm)', 'Mã đợt bàn giao', 'Mã chứng từ VC'];
  const trRow = r => [r.ngay, r.ncc, r.pal, r.do, r.po, r.pxk, r.kho, r.tenkho, r.ktt, r.sl, r.serial, r.kg, r.kt, r.did, r.ct];
  $('trcopy').onclick = async () => {
    const t = [TR_COLS, ...S.track.map(trRow)].map(r => r.join('\t')).join('\n');
    try { await navigator.clipboard.writeText(t); log(`Đã copy ${S.track.length} dòng tracking.`, 'ok'); } catch (e) { log('Không copy được: ' + e.message, 'err'); }
  };
  $('trclr').onclick = () => { const n = S.track.length; S.track = S.track.filter(r => !r.sent); save(); renderAll(); log(`Đã xoá ${n - S.track.length} dòng đã gửi.`); };
  async function post(rows) {
    const r = await fetch(S.set.sheetUrl, { method: 'POST', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ rows }) });
    let j = null; try { j = await r.json(); } catch (e) {}
    if (j && !j.ok) throw new Error(j.error || 'Apps Script báo lỗi');
    return j && j.result ? j.result.join(' · ') : 'đã gửi';
  }
  async function upload(kind, file, rows) {
    const at = new Date().toLocaleString('vi-VN');
    const h = { at, kind, file, n: rows.length, ok: false, res: '' };
    if (!S.set.sheetUrl) h.res = 'Chưa có link Apps Script (tab Cài đặt)';
    else try { h.res = await post(rows); h.ok = true; } catch (e) { h.res = 'Lỗi: ' + e.message; }
    S.hist.unshift(h); S.hist = S.hist.slice(0, 60); save(); renderAll();
    log(`Up tracking · ${kind}: ${h.res}`, h.ok ? 'ok' : 'err');
    return h.ok;
  }
  const poRows = () => S.templet.map(t => ({ ncc: S.set.ncc, ngayBk: t.ngayBk || '', po: t.po, kho: t.kho, tenkho: t.ten, diachi: t.diachi || '', tinh: t.tinh || '', do: t.do, pxk: t.pxk, hd: t.hd || '', masp: t.masp || '', tensp: t.tensp || '', sl: t.qty, kg: (S.set.w || 0) * t.qty, hanpo: t.hanpo || '', ktt: S.route[t.kho] || '' }));
  $('hclr').onclick = () => { S.hist = []; save(); renderAll(); };
  $('trpo').onclick = async () => {
    if (!S.templet.length) return log('Chưa nạp file PO phân tuyến/TEMPLET (tab Dữ liệu).', 'err');
    if (!S.set.sheetUrl) return log('Chưa có link Apps Script (tab Cài đặt).', 'err');
    $('trpo').disabled = true; log(`Đang gửi ${S.templet.length} DO lên tracking…`);
    await upload('File PO', S.files.templet || '', poRows());
    $('trpo').disabled = false;
  };
  async function sendTrack() {
    const rows = S.track.filter(r => !r.sent);
    if (!rows.length) return log('Chưa có pallet nào chạy xong ở Lượt 2. Muốn đẩy data file PO thì bấm "Gửi data file PO đã nạp lên tracking".');
    const ok = await upload('Kết quả pallet', rows.map(r => r.pal).join(', '), rows.map(r => ({ ...r, note: `Pallet ${r.pal} · Đợt BG ${r.did} · KTT ${r.ktt} · ${r.kt} cm · Serial: ${r.serial}` })));
    if (ok) { rows.forEach(r => r.sent = Date.now()); save(); renderAll(); }
  }
  $('trsend').onclick = sendTrack;
  renderAll();

  /* ================= ĐIỀU KHIỂN KHUNG LOGISTIC ================= */
  let running = false, stopReq = false, lastAlert = '';
  const W = () => frame.contentWindow, D = () => frame.contentDocument;
  async function waitFor(fn, ms = 30000, step = 300) {
    const t = Date.now();
    while (Date.now() - t < ms) { if (stopReq) throw new Error('Đã dừng theo yêu cầu'); try { const v = fn(); if (v) return v; } catch (e) {} await sleep(step); }
    throw new Error('Quá thời gian chờ trang Logistic phản hồi');
  }
  function hookFrame() {
    const w = W(); if (!w || w.__kdnHook) return; w.__kdnHook = 1;
    w.alert = m => { lastAlert = String(m); log('Logistic: ' + m); };
    w.confirm = m => { log('Xác nhận: ' + String(m).slice(0, 120)); return true; };
  }
  function open(path) {
    return new Promise((ok, no) => {
      const t = setTimeout(() => no(new Error('Không mở được ' + path)), 60000);
      frame.onload = () => { clearTimeout(t); hookFrame(); ok(); };
      frame.src = path;
    });
  }
  const scopeOf = sel => { const w = W(), e = D().querySelector(sel); return e && w.angular ? w.angular.element(e).scope() : null; };
  const apply = sc => { try { sc.$apply(); } catch (e) {} };
  const injector = () => { const w = W(), d = D(); const el = d.querySelector('[ng-app]') || d.querySelector('.ng-scope') || d.querySelector('[ng-model]'); return w.angular.element(el).injector(); };
  function call(factory, name, param) { return new Promise((ok, no) => { try { injector().get(factory).CallServer(name, param, r => r ? ok(r) : no(new Error('Lỗi kết nối máy chủ'))); } catch (e) { no(e); } }); }
  // khi trang tự chuyển (location.href), chờ trang mới tải xong
  function nextLoad(ms = 60000) { return new Promise((ok, no) => { const t = setTimeout(() => no(new Error('Trang không chuyển tiếp')), ms); frame.onload = () => { clearTimeout(t); hookFrame(); ok(); }; }); }
  // chờ trang chuyển tiếp; nếu không chuyển mà có thông báo lỗi thì báo lỗi
  async function navOrAlert(nav, ms = 60000) {
    let done = false; nav.then(() => done = true, () => {});
    const t = Date.now();
    while (!done) { if (Date.now() - t > ms) throw new Error(lastAlert || 'Trang không chuyển tiếp'); if (stopReq) throw new Error('Đã dừng theo yêu cầu'); await sleep(300); }
  }
  const doOf = txt => { const m = String(txt || '').match(/-{2,}\s*(\d{10})/) || String(txt || '').match(/\b(5\d{9})\b/); return m ? m[1] : ''; };
  frame.addEventListener('load', hookFrame);
  open('/WareHouse/PaletManage');

  /* ---------- Lượt 1 ---------- */
  $('r1').onclick = async () => {
    if (!S.co.length) return log('Chưa nạp file Lệnh CO.', 'err');
    const ktt = $('ktt').value, shops = new Set(Object.entries(S.route).filter(([, v]) => !ktt || v === ktt).map(([k]) => k));
    const codes = new Set(S.co.filter(x => !ktt || shops.has(x.shop)).map(x => x.co));
    try {
      stopReq = false; log(`Lượt 1: tìm ${codes.size} CO…`);
      await open('/RequestPrepare/RequestPrepareGoods');
      const sc = await waitFor(() => { const s = scopeOf('[ng-model="filter.requestType"]'); return s && s.filter && s.handlePagingGetStoreChangeData ? s : null; });
      sc.filter.requestType = '2'; try { sc.handlePickupTypeChange(); } catch (e) {}
      sc.filter.creationStatusID = '0'; if (S.set.khoXuat) sc.filter.FromStoreID = S.set.khoXuat;
      apply(sc); await sleep(500);
      sc.model.lstRequestPrepare = null; sc.handlePagingGetStoreChangeData(1); apply(sc);
      const lst = await waitFor(() => Array.isArray(sc.model.lstRequestPrepare) && sc.model.lstRequestPrepare, 40000);
      let n = 0; const found = new Set();
      for (const it of lst) {
        const vs = (it.VoucherConcerns || []).map(v => String(v.VoucherConcern || '').trim());
        if (vs.some(v => codes.has(v))) { vs.forEach(v => found.add(v)); if (!it.checkItem) { it.checkItem = true; try { sc.handleCheckItem(it); } catch (e) {} } n++; }
      }
      apply(sc);
      const miss = [...codes].filter(c => !found.has(c));
      log(`Đã tick ${n} dòng (${found.size}/${codes.size} CO).${miss.length ? ' Không thấy: ' + miss.slice(0, 15).join(', ') + (miss.length > 15 ? '…' : '') : ''}`, miss.length ? 'err' : 'ok');
      // chọn sẵn NV soạn khi popup chọn nhân viên mở
      const w = W(); const t0 = Date.now();
      const iv = setInterval(() => {
        try {
          if (Date.now() - t0 > 600000 || W() !== w) return clearInterval(iv);
          if (sc.model.toggleModalShowPickingUser && String(sc.model.PickingUser) !== S.set.nvSoan) {
            const j = w.jQuery('#ddlListUserID'); const opt = [...(j[0]?.options || [])].find(o => o.value.replace(/^U/, '') === S.set.nvSoan || o.text.includes(S.set.nvSoan));
            if (opt) { j.val(opt.value).trigger('change'); } sc.model.PickingUser = opt ? opt.value : S.set.nvSoan; apply(sc);
            log(`Đã chọn sẵn NV soạn ${S.set.nvSoan}. Anh/chị bấm Xác nhận.`, 'ok');
          }
        } catch (e) {}
      }, 700);
      log('Kiểm tra danh sách bên phải rồi bấm "Tạo yêu cầu", tool sẽ chọn sẵn NV soạn.', 'ok');
    } catch (e) { log('Lượt 1 lỗi: ' + e.message, 'err'); }
  };

  /* ---------- Lượt 2 ---------- */
  let plan = [];
  $('r2a').onclick = async () => {
    try {
      stopReq = false; $('r2a').disabled = true; log('Đang tải danh sách pallet…');
      await open('/WareHouse/PaletManage');
      const sc = await waitFor(() => { const s = scopeOf('[ng-click^="SearchlstPaletIntoStore"]'); return s && s.SearchlstPaletIntoStore ? s : null; });
      sc.model.lstPaletReportBO = null; sc.SearchlstPaletIntoStore(+S.set.khoXuat); apply(sc);
      const L = await waitFor(() => Array.isArray(sc.model.lstPaletReportBO) && sc.model.lstPaletReportBO.length && sc.model.lstPaletReportBO, 40000);
      const pals = L.filter(x => x.RPSTATUS === 'NEW' && x.VOUCHERCONCERN).sort((a, b) => a.LOCATIONSYMBOL.localeCompare(b.LOCATIONSYMBOL));
      log(`${pals.length} pallet chờ bàn giao. Đang đọc thông tin từng pallet…`);
      await open('/TMSDelivery/TMSDeliveryPallet?deliveryid=-1');
      await waitFor(() => scopeOf('[ng-model="model.strPallet"]'));
      plan = [];
      for (const p of pals) {
        const r = await call('TMSDeliveryFactory', 'TMSDelivery_GetDataCreate_ByPallet', { strPallet: p.LOCATIONSYMBOL, DeliveryStoreId: +S.set.khoXuat }).catch(e => ({ IsError: true, Message: e.message }));
        const pk = r.Data && r.Data.lstpack && r.Data.lstpack[0];
        const DO = pk ? doOf(pk.storename) : '';
        const t = S.templet.find(x => x.do === DO), ser = S.seri[DO] || [];
        let st = '', ok = true;
        if (r.IsError) { st = r.Message; ok = false; }
        else if (r.Data.deliveryid > 0) { st = 'Đã có đợt bàn giao ' + r.Data.deliveryid; ok = false; }
        else if (!t) { st = 'DO không có trong file PO'; ok = false; }
        else if (ser.length !== (pk.dequantity || p.QUANTITY)) { st = `Serial ${ser.length}/${pk.dequantity || p.QUANTITY}`; ok = false; }
        plan.push({ pal: p.LOCATIONSYMBOL, rp: p.VOUCHERCONCERN, qty: p.QUANTITY, DO, t, ser, ok, st, sel: ok, res: '' });
      }
      renderPlan(); $('r2b').disabled = !plan.some(x => x.sel);
      log(`Sẵn sàng ${plan.filter(x => x.ok).length}/${plan.length} pallet. Kiểm tra bảng rồi bấm "Bắt đầu chạy tự động".`, 'ok');
    } catch (e) { log('Lỗi tải pallet: ' + e.message, 'err'); }
    $('r2a').disabled = false;
  };
  function renderPlan() {
    $('plist').innerHTML = `<table><thead><tr><th></th><th>Pallet</th><th>Kho nhận / DO</th><th>SL</th><th>Trạng thái</th></tr></thead><tbody>${plan.map((x, i) =>
      `<tr><td><input type="checkbox" data-i="${i}" ${x.sel ? 'checked' : ''} ${x.ok ? '' : 'disabled'}></td><td>${esc(x.pal)}</td><td>${esc(x.t ? x.t.kho + ' · ' + x.t.msnv : '')}<div class="f">${esc(x.DO)}</div></td><td>${x.qty}</td><td class="st ${x.res === 'Xong' ? 'ok' : (!x.ok || /Lỗi/.test(x.res)) ? 'err' : ''}">${esc(x.res || x.st || 'Chờ')}</td></tr>`).join('')}</tbody></table>`;
    $('plist').querySelectorAll('input[data-i]').forEach(c => c.onchange = () => { plan[+c.dataset.i].sel = c.checked; $('r2b').disabled = running || !plan.some(x => x.sel); });
  }

  $('r2b').onclick = async () => {
    const todo = plan.filter(x => x.sel && x.ok && x.res !== 'Xong');
    if (!todo.length) return;
    if (!confirm(`Chạy tự động ${todo.length} pallet (${todo.reduce((a, x) => a + x.qty, 0)} SP)?\nTool sẽ tự Hoàn tất bàn giao và Tạo + in bill cho từng pallet.`)) return;
    running = true; stopReq = false; $('r2b').disabled = true; $('stop').disabled = false; $('r2a').disabled = true;
    let okN = 0;
    for (const x of todo) {
      if (stopReq) break;
      try { x.res = 'Đang chạy…'; renderPlan(); await runPallet(x); x.res = 'Xong'; okN++; S.done[x.pal] = { do: x.DO, at: Date.now(), ct: x.ct || '' }; save(); }
      catch (e) { x.res = 'Lỗi: ' + e.message; log(`${x.pal}: ${e.message}`, 'err'); renderPlan(); if (!stopReq && !confirm(`${x.pal} lỗi: ${e.message}\nBỏ qua pallet này và chạy tiếp?`)) break; }
      renderPlan();
    }
    running = false; $('stop').disabled = true; $('r2a').disabled = false; $('r2b').disabled = !plan.some(x => x.sel && x.ok && x.res !== 'Xong');
    log(`Hoàn thành ${okN}/${todo.length} pallet.`, okN === todo.length ? 'ok' : 'err');
    if (okN && S.set.sheetUrl) await sendTrack();
  };
  $('stop').onclick = () => { stopReq = true; log('Đang dừng sau bước hiện tại…', 'err'); };

  async function runPallet(x) {
    const set = S.set, t = x.t;
    log(`▶ ${x.pal} · DO ${x.DO} · kho ${t.kho} · ${x.qty} SP`);
    // 1. Tạo đợt bàn giao
    await open('/TMSDelivery/TMSDeliveryPallet?deliveryid=-1');
    let sc = await waitFor(() => { const s = scopeOf('[ng-model="model.strPallet"]'); return s && s.TMSDelivery_GetDataCreate_ByPallet ? s : null; });
    sc.model.DeliveryStoreId = +set.khoXuat; sc.model.strPallet = x.pal; sc.model.DeliveryData = null; lastAlert = '';
    let nav = nextLoad(); sc.TMSDelivery_GetDataCreate_ByPallet(); apply(sc);
    let navd = false; nav.then(() => navd = true, () => {});
    const got = await waitFor(() => navd ? 'nav' : (sc.model.DeliveryData || lastAlert) ? 'data' : null, 30000);
    if (lastAlert && got !== 'nav') throw new Error(lastAlert);
    if (got === 'data') {
      const pk = sc.model.DeliveryData.lstpack || [];
      if (!pk.length || doOf(pk[0].storename) !== x.DO) throw new Error('Thông tin pallet không khớp DO ' + x.DO);
      nav = nextLoad(); sc.TMSDelivery_Create_ByPallet(); apply(sc);
      await navOrAlert(nav, 60000);
    }
    x.did = new URL(frame.contentWindow.location.href).searchParams.get('deliveryid') || '';
    log(`  Đã tạo đợt bàn giao: ${x.did}`);
    // 2. Quét serial cho từng dòng chưa đủ
    for (let loop = 0; loop < 5; loop++) {
      sc = await waitFor(() => { const s = scopeOf('[ng-click="CallbackToManager()"]'); return s && s.model && s.model.DeliveryData && s.model.DeliveryData.lstpack ? s : null; });
      const item = sc.model.DeliveryData.lstpack.find(p => p.quantity !== p.dequantity && p.status !== 'EXPORTED');
      if (!item) break;
      const DO = doOf(item.storename), ser = S.seri[DO] || [];
      if (!ser.length) throw new Error('Không có serial cho DO ' + DO);
      sc.btnOpenPopupCheckDetail(item); apply(sc);
      await waitFor(() => sc.model.LstProductDetail && sc.model.LstProductDetail.length, 30000);
      await sleep(400);
      for (const s of ser) {
        lastAlert = ''; sc.model.barcode = s; sc.btnScanProduct(); apply(sc); await sleep(450);
        if (lastAlert) throw new Error(`Quét ${s}: ${lastAlert}`);
      }
      const chk = sc.model.LstProductDetailReceip || [];
      const tot = chk.reduce((a, r) => a + (+r.inputquantity || 0), 0);
      if (tot !== item.dequantity) throw new Error(`Mới quét ${tot}/${item.dequantity} SP cho DO ${DO}`);
      log(`  Đã quét ${tot} serial, hoàn tất kiểm hàng`);
      lastAlert = ''; nav = nextLoad(); sc.btnFinishStore(); apply(sc);
      await navOrAlert(nav, 60000);
    }
    // 3. Hoàn tất bàn giao
    sc = await waitFor(() => { const s = scopeOf('[ng-click="CallbackToManager()"]'); return s && s.model && s.model.DeliveryData ? s : null; });
    if (!sc.model.isComplete) {
      const pk = sc.model.DeliveryData.lstpack || [];
      if (pk.some(p => p.quantity !== p.dequantity)) throw new Error('Còn dòng chưa quét đủ, không hoàn tất bàn giao');
      lastAlert = ''; sc.Finish(); apply(sc);
      log('  Đã bấm Hoàn tất bàn giao, chờ xuất hàng…');
      const t0 = Date.now();
      while (true) {
        await sleep(4000);
        if (stopReq) throw new Error('Đã dừng theo yêu cầu');
        sc = scopeOf('[ng-click="CallbackToManager()"]') || sc;
        if (sc.model.MessageQueue && sc.model.MessageQueue.length) throw new Error('Lỗi xuất hàng: ' + JSON.stringify(sc.model.MessageQueue).slice(0, 200));
        if (sc.model.isComplete && !sc.model.isProcessing) break;
        if (Date.now() - t0 > 180000) throw new Error('Xuất hàng quá 3 phút chưa xong, kiểm tra lại trên Logistic');
        try { sc.Init(sc.model.DeliveryID); apply(sc); } catch (e) {}
      }
    }
    log('  Xuất hàng thành công, tạo chứng từ vận chuyển');
    // 4. Tạo chứng từ vận chuyển
    nav = nextLoad(); sc.CreateBillPallet(); apply(sc); await nav;
    sc = await waitFor(() => { const s = scopeOf('[ng-click="GetStoreChangeByDelivery()"]'); return s && s.model && s.model.groupedData && Object.keys(s.model.groupedData).length ? s : null; }, 40000);
    const items = Object.values(sc.model.groupedData).flat();
    if (!items.length) throw new Error('Không có Mã SC để tạo chứng từ');
    items.forEach(i => i.isselected = true); apply(sc);
    sc.model.ListTransportType = null; sc.toggleModalShowCreate(true); apply(sc);
    await waitFor(() => Array.isArray(sc.model.ListTransportType) && sc.model.ListTransportType.length, 30000);
    const c = sc.model.create, mN = String(c.note || '').match(/-\s*(\d+)\s*\]/), N = mN ? +mN[1] : x.qty;
    if (!sc.model.ListTransportType.some(o => String(o.TransportTypeID) === set.doiTac)) throw new Error('Không có đối tác ' + set.doiTac + ' cho kho này');
    c.transporttypeid = String(set.doiTac); sc.handleSetTransportShipingExternal(); apply(sc);
    if (!(sc.model.ListTransportShippingType || []).some(o => String(o.TransportShippingTypeID) === set.hinhThuc)) throw new Error('Không có hình thức ' + set.hinhThuc);
    c.transportshippingtypeid = String(set.hinhThuc); sc.handleSetPartnerTransportShiping();
    const wood = [...D().querySelectorAll('[ng-model="model.create.cus_iswood"] option')].find(o => /gỗ/i.test(o.text) && !/không/i.test(o.text));
    if (wood) c.cus_iswood = wood.value;
    const L = set.dim === 'stack' ? set.d * N : set.d;
    c.weight = set.w * N; c.packagenumber = N; c.totallength = L; c.totalwidth = set.r; c.totalheight = set.c;
    c.size = +(L * set.r * set.c / 1e6).toFixed(4);
    c.Receiver = t.msnv; c.ReceiverPhone = t.sdt; c.reportnumber = +set.banIn || 1;
    const dos = [...new Set([x.DO])].map(d => S.templet.find(r => r.do === d)).filter(Boolean);
    const ktt = S.route[t.kho];
    c.note = [String(c.note || '').trim(), ...dos.map(r => `${r.po}- ${r.do} - ${r.pxk}`), `Kho ${t.kho}${ktt ? ' - KTT ' + ktt : ''}`].join('\n');
    apply(sc);
    try { const w = W(); ['model.create.transporttypeid', 'model.create.transportshippingtypeid', 'model.create.cus_iswood'].forEach(m => w.jQuery(`[ng-model="${m}"]`).trigger('change.select2')); } catch (e) {}
    // chọn kho để lấy máy in
    try {
      const pe = D().querySelector('suggestselect[resultmodel="objStore"]'); const ps = pe && W().angular.element(pe).scope();
      if (ps && set.khoIn) { ps.objStore = { STOREID: +set.khoIn, STORENAME: String(set.khoIn), BRANDID: -1, COMPANYID: -1 }; ps.StoreChange(); apply(ps); await sleep(1500); }
    } catch (e) { log('  Chưa chọn được kho máy in: ' + e.message, 'err'); }
    log(`  Chứng từ: ${N} SP · ${c.weight} kg · ${L}×${set.r}×${set.c} · NV ${t.msnv} · ${t.sdt}`);
    lastAlert = ''; sc.CreateTransportVoucher(); apply(sc);
    const res = await waitFor(() => {
      if (lastAlert) throw new Error(lastAlert);
      const tt = D().querySelector('.swal2-title'), hc = D().querySelector('.swal2-html-container, #swal2-html-container, .swal2-content');
      return tt && /thành công/i.test(tt.textContent) ? (hc ? hc.textContent : 'OK') : null;
    }, 60000).catch(e => { throw new Error('Tạo chứng từ: ' + e.message); });
    x.ct = (String(res).match(/\[([^\]]+)\]/) || [])[1] || res;
    log(`  ✓ ${x.pal}: tạo chứng từ ${x.ct}`, 'ok');
    const dd = new Date();
    S.track.push({ ngay: `${String(dd.getDate()).padStart(2, '0')}/${String(dd.getMonth() + 1).padStart(2, '0')}/${dd.getFullYear()}`, ncc: set.ncc, pal: x.pal, do: x.DO, po: t.po, pxk: t.pxk, kho: t.kho, tenkho: t.ten, ktt: ktt || '', sl: N,
      ngayBk: t.ngayBk || '', diachi: t.diachi || '', tinh: t.tinh || '', hd: t.hd || '', masp: t.masp || '', tensp: t.tensp || '', hanpo: t.hanpo || '', serial: (S.seri[x.DO] || []).join(', '), kg: c.weight, kt: `${L}x${set.r}x${set.c}`, did: x.did || '', ct: x.ct, sent: 0 });
    save();
    await sleep(2500);
  }
})();
