# Xuất hàng KDN Bình Dương – Tự động logistic

Tiện ích Chrome hỗ trợ xuất hàng Kinh Doanh Ngoài (Mutosi, Sao Việt, TITANI) trên logistic.thegioididong.com.

## Cài đặt (1 lần)
1. Giải nén file zip vào một thư mục cố định, ví dụ `D:\Tool\xuat-hang-kdn`.
2. Mở Chrome, vào `chrome://extensions`, bật **Developer mode** (góc phải trên).
3. Bấm **Load unpacked**, chọn thư mục vừa giải nén.
4. Mở logistic.thegioididong.com, góc phải dưới có nút **⚡ Tự động KDN**.

## Mỗi đợt xuất hàng
1. Bấm **⚡ Tự động KDN**, vào tab **Dữ liệu**, chọn cùng lúc các file Excel: TEMPLET (người nhận, PO, DO), LIST SERI (DO → serial), Lệnh CO, Lộ trình. Tool tự nhận dạng từng file.
2. **Yêu cầu lấy hàng**: tìm danh sách "Chưa tạo YC", chọn Kho TT phụ trách, bấm "Tick các CO thuộc lộ trình". Sau đó tự bấm Tạo yêu cầu và chọn nhân viên soạn.
3. Soạn hàng, chia hàng trên app DMX WORK / MWG WHS: làm tay như bình thường.
4. **Kiểm hàng theo pallet** (TMSDeliveryPallet): tool tự đọc mã DO ở dòng "Nơi nhận", bấm "Tự nhập serial". Đủ serial thì tool bấm "Hoàn tất kiểm hàng" (tắt được trong Cài đặt). Anh/chị tự bấm **Hoàn tất bàn giao**.
5. **Tạo chứng từ vận chuyển**: tick Mã SC, bấm "Tạo chứng từ", rồi bấm "Điền chứng từ" trên tool. Tool điền trọng lượng (35 kg × SL), số kiện, kích thước, đối tác 561, hình thức 105, MSNV, SĐT, ghi chú PO – DO – phiếu XK, kho làm việc. Anh/chị kiểm tra rồi tự bấm **Tạo và in bill**.

## Cài đặt mặc định (tab Cài đặt)
- 1 SP: 35 kg, 37 × 44 × 109 cm. Nhiều SP: Dài × số SP (đổi được sang "giữ kích thước 1 kiện").
- Đối tác 561, hình thức 105, kho làm việc 50439, 1 bản in.

Dữ liệu chỉ lưu trong Chrome của máy đang dùng.
