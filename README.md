# Xuất hàng KDN Bình Dương

Web tĩnh (HTML + JS) trên GitHub Pages, chạy bằng nút bookmark ngay trên trang Logistic. Không cần cài tiện ích, không cần server.

Trang: https://khovanhcm.github.io/xuat-hang-kdn-binh-duong/

## Cách dùng
1. Mở trang trên, kéo nút **⚡ Xuất hàng KDN** lên thanh bookmark (1 lần mỗi máy).
2. Mở logistic.thegioididong.com, đăng nhập, bấm bookmark → khung công cụ mở góc phải dưới.
3. Tab **Dữ liệu**: chọn cùng lúc các file Excel (TEMPLET/PO phân tuyến, LIST SERI, Lệnh CO, Kế hoạch chốt). Tự nhận dạng, nhớ trên máy.
4. Tab **Trang này** trên từng trang Logistic:
   - Yêu cầu lấy hàng: tick CO theo Kho TT phụ trách. Tự bấm Tạo yêu cầu.
   - Kiểm hàng theo pallet (TMSDeliveryPallet): tự nhập serial theo DO, bấm Hoàn tất kiểm hàng. Tự bấm Hoàn tất bàn giao.
   - Tạo chứng từ vận chuyển hàng Pallet: tự điền form. Tự bấm Tạo và in bill.
   Soạn hàng (DMX WORK) và chia hàng (MWG WHS) trên app làm tay.

## Quy tắc đang áp dụng
- 1 SP = 35 kg, 37 × 44 × 109 cm; nhiều SP: trọng lượng × SL, số kiện = SL, dài × SL.
- Đối tác VC 561, hình thức 105, kho làm việc 50439, 1 bản in.
- Họ tên người nhận = MSNV, SĐT lấy từ cột "Thông tin liên hệ người nhận".
- Ghi chú: dòng hệ thống tự sinh + `PO- DO - Số phiếu XK` từng DO + `Kho <mã> - KTT <kho TT phụ trách>`. Không ghi hoá đơn.

## Tiện ích
- **Gộp PDF**: tab Tiện ích → chọn các file PDF bill/chứng từ → gộp thành 1 file `Bill_KDN_<NCC>_<ngày>.pdf`.
- **Tracking theo NCC**: mỗi pallet chạy xong được ghi nhận; hết lượt tool tự gửi lên file tracking của NCC (tìm qua file TRACKING MIỀN HCM KV ANH THỊNH, tab 1.LINK THEO DÕI TRACKKING). Ghi theo cột Mã OD: có rồi thì cập nhật, chưa có thì thêm dòng. Pallet, đợt bàn giao, KTT, kích thước, serial ghi vào cột GHI CHÚ THEO DÕI.
- Apps Script nhận dữ liệu: `apps-script/Code.gs` (Deploy dạng Web app, dán URL vào tab Cài đặt).

## Cấu trúc
- `index.html` — trang hướng dẫn + nút bookmark.
- `kdn-logistic.js` — script chạy trong trang Logistic (nạp bằng bookmark).
- `lib/xlsx.full.min.js` — SheetJS 0.18.5.
- `lib/pdf-lib.min.js` — pdf-lib 1.17.1 (gộp PDF).
- `apps-script/Code.gs` — Apps Script ghi tracking.
- `logo.jpg` — logo Thợ Điện máy XANH.
