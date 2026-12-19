/**
 * Ghi tracking xuất hàng KDN Bình Dương lên file tracking của từng NCC.
 * Nhận dữ liệu từ công cụ "Xuất hàng KDN" (bookmark trên Logistic).
 * File tổng TRACKING MIỀN HCM KV ANH THỊNH, tab "1.LINK THEO DÕI TRACKKING": cột TÊN NCC + LINK (hyperlink) → file NCC.
 * Mỗi dòng: tìm theo "Mã OD/ Mã SO". Có rồi thì cập nhật các ô còn trống, chưa có thì thêm dòng mới.
 * Triển khai: Deploy → New deployment → Web app · Execute as: Me · Who has access: Anyone → copy Web app URL vào tab Cài đặt của công cụ.
 */
const MASTER_ID = '1pLgpKoVPVcRTqWd_7Wlehp7CytVM0PD0VwnUFSzjyhU';
const MASTER_TAB = '1.LINK THEO DÕI TRACKKING';

// tiêu đề cột trong file NCC → trường dữ liệu công cụ gửi lên
const FIELDS = [
  ['NGÀY BOOKING', 'ngayBk'], ['NGÀY LẤY HÀNG', 'ngay'], ['MÃ PO', 'po'], ['MÃ KHO', 'kho'],
  ['TÊN KHO', 'tenkho'], ['ĐỊA CHỈ KHO GIAO', 'diachi'], ['TỈNH THÀNH', 'tinh'], ['MÃ OD', 'do'],
  ['PHIẾU XUẤT KHO', 'pxk'], ['HÓA ĐƠN', 'hd'], ['MÃ SP KH', 'masp'], ['TÊN SẢN PHẨM', 'tensp'],
  ['SỐ LƯỢNG BOOKING', 'sl'], ['TỔNG CBM', 'kg'], ['HẠN PO', 'hanpo'], ['MÃ BILL GIAO HÀNG', 'ct'],
  ['GHI CHÚ THEO DÕI', 'note'], ['KHÁCH HÀNG', 'kho']
];
const norm = s => String(s == null ? '' : s).toUpperCase().replace(/\s+/g, ' ').trim();

function nccMap_() {
  const sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(MASTER_TAB);
  const rng = sh.getRange(1, 1, sh.getLastRow(), 6);
  const vals = rng.getValues(), rich = rng.getRichTextValues(), map = {};
  let hr = vals.findIndex(r => r.some(c => norm(c) === 'TÊN NCC'));
  const cN = vals[hr].findIndex(c => norm(c) === 'TÊN NCC'), cL = vals[hr].findIndex(c => norm(c).startsWith('LINK'));
  for (let i = hr + 1; i < vals.length; i++) {
    const name = norm(vals[i][cN]); const url = rich[i][cL] && rich[i][cL].getLinkUrl();
    const m = url && url.match(/\/d\/([\w-]+)/); if (name && m) map[name] = m[1];
  }
  return map;
}

function doPost(e) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const body = JSON.parse(e.postData.contents), map = nccMap_(), out = [];
    const groups = {};
    (body.rows || []).forEach(r => (groups[norm(r.ncc)] = groups[norm(r.ncc)] || []).push(r));
    Object.keys(groups).forEach(ncc => {
      const id = map[ncc] || map[Object.keys(map).find(k => k.replace(/\s/g, '') === ncc.replace(/\s/g, ''))];
      if (!id) { out.push(ncc + ': không tìm thấy link file NCC'); return; }
      const sh = SpreadsheetApp.openById(id).getSheets()[0];
      const lastCol = sh.getLastColumn(), head = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(norm);
      const colOf = name => head.findIndex(h => h.startsWith(norm(name)));
      const cDO = colOf('MÃ OD');
      const lastRow = Math.max(sh.getLastRow(), 1);
      const dos = lastRow > 1 ? sh.getRange(2, cDO + 1, lastRow - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
      let add = 0, upd = 0;
      groups[ncc].forEach(r => {
        const i = dos.indexOf(String(r.do));
        if (i >= 0) {
          const row = i + 2, cur = sh.getRange(row, 1, 1, lastCol).getValues()[0];
          FIELDS.forEach(([h, k]) => { const c = colOf(h); if (c >= 0 && r[k] !== undefined && r[k] !== '' && (cur[c] === '' || k === 'ct' || k === 'ngay' || k === 'note')) cur[c] = r[k]; });
          sh.getRange(row, 1, 1, lastCol).setValues([cur]); upd++;
        } else {
          const nr = new Array(lastCol).fill('');
          FIELDS.forEach(([h, k]) => { const c = colOf(h); if (c >= 0 && r[k] !== undefined) nr[c] = r[k]; });
          sh.appendRow(nr); dos.push(String(r.do)); add++;
        }
      });
      out.push(`${ncc}: thêm ${add}, cập nhật ${upd}`);
    });
    return ContentService.createTextOutput(JSON.stringify({ ok: true, result: out })).setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) })).setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function doGet() { return ContentService.createTextOutput('Tracking KDN OK: ' + Object.keys(nccMap_()).join(', ')); }
