# Tài chính TVTL: hướng dẫn cài đặt

App là web app cài được (PWA). Nó chạy trên điện thoại Android, iPhone và máy tính, không cần lên CH Play hay App Store.

## 1. Dùng thử ngay (không cần cấu hình)

Đưa thư mục này lên bất kỳ máy chủ web nào (xem mục 3) rồi mở bằng trình duyệt.

Khi `FIREBASE_CONFIG` trong `js/config.js` còn để `null`, app chạy ở **chế độ dùng thử**: dữ liệu chỉ lưu trên trình duyệt của máy đang mở.

Để xem app có dữ liệu, vào **Cài đặt → Tạo dữ liệu mẫu**. Thư mục `mau-thu/` có 3 file sao kê mẫu (Excel, PDF có tiêu đề cột, PDF không có tiêu đề) để thử chức năng nhập.

## 2. Firebase (đã cấu hình sẵn)

- Dự án Firebase: `tvtl-taichinh`, đăng nhập bằng Email/Password, Firestore đặt ở Singapore (asia-southeast1). Tên miền `nmcsam.github.io` đã được cho phép.
- Cấu hình nằm trong `js/config.js`.
- Email được toàn quyền nằm trong luật bảo mật (Firebase → Firestore → Rules, hàm `isOwnerEmail`). Muốn thêm email thì sửa danh sách ở đó rồi bấm **Publish**. File `firestore.rules` là bản sao để tham khảo.

### Thứ tự đăng ký tài khoản

- **Viện chủ đăng ký trước**, bằng đúng email đã khai báo. Tài khoản này tự động có toàn quyền.
- **Những người khác** (thủ quỹ, kế toán…) tự đăng ký sau. Tài khoản mới ở trạng thái "Chờ cấp quyền" cho đến khi viện chủ vào **Cài đặt → Người dùng & phân quyền** và chọn quyền.

| Quyền | Được làm |
|---|---|
| Viện chủ | Mọi việc, kể cả phân quyền và khôi phục dữ liệu |
| Kế toán | Nhập liệu, duyệt, sửa, xóa giao dịch; lập ngân sách; sửa danh mục |
| Thủ quỹ | Nhập sao kê, lập phiếu. Giao dịch do thủ quỹ nhập ở trạng thái chờ duyệt |
| Chỉ xem | Xem số liệu và xuất báo cáo |

Gói miễn phí của Firebase (50.000 lượt đọc/ngày, 1 GB dữ liệu) dư sức cho khoảng 100–300 giao dịch mỗi tháng.

## 3. Đưa app lên web (GitHub Pages, miễn phí)

1. Tạo repo mới trên GitHub, ví dụ `tvtl-taichinh`.
2. Tải **toàn bộ nội dung thư mục này** lên nhánh `main`. File `index.html` phải nằm ở gốc repo.
3. Vào **Settings → Pages → Source: Deploy from a branch → main / (root) → Save**.
4. Sau khoảng 1 phút app có ở `https://ten-ban.github.io/tvtl-taichinh/`.

Repo công khai thì ai cũng xem được code, nhưng **không ai xem được dữ liệu**: dữ liệu nằm ở Firebase và được bảo vệ bằng đăng nhập cùng luật bảo mật. Phần `apiKey` của Firebase được thiết kế để công khai.

Mỗi lần sửa code, tăng số `VERSION` trong `sw.js` để máy người dùng nhận bản mới.

## 4. Cài lên thiết bị

- **Android (Chrome):** mở link, bấm ⋮ → **Thêm vào màn hình chính** (hoặc **Cài đặt ứng dụng**).
- **iPhone/iPad (Safari):** mở link, bấm nút **Chia sẻ** → **Thêm vào MH chính**.
- **Máy tính (Chrome/Edge):** bấm biểu tượng cài đặt ở cuối thanh địa chỉ.

## 5. Cách dùng hằng tháng

1. **Nhập liệu → Sao kê ngân hàng:** chọn file sao kê (Excel hoặc PDF gốc tải từ internet banking).
   - App đọc file, phân loại tiền vào (cúng dường) và tiền ra (theo từ khóa), tự bỏ qua các dòng đã nhập.
   - Kiểm tra cột **Loại** và **Mục** rồi bấm **Lưu**.
   - Rút tiền mặt, ATM được xếp vào "Chuyển quỹ" và không tính là chi.
2. **Phiếu chi:** dùng cho khoản chi tiền mặt; có thể chụp hóa đơn kèm theo. Phiếu chi chuyển khoản sẽ tự khớp khi nhập sao kê có cùng số tiền, lệch tối đa 5 ngày.
3. **Ngân sách:** đặt kế hoạch thu và hạn mức từng mục. Có thể dùng **Chép từ tháng trước** và **Áp dụng đến hết năm**.
4. **Biến động:** so sánh tháng trước, tháng này, tháng sau (kế hoạch) và lũy kế, kèm cảnh báo bất thường. Ngưỡng cảnh báo sửa trong Cài đặt.
5. **Báo cáo:** xuất PDF theo tháng, quý hoặc năm, có phần ký duyệt. Có thể xuất thêm sổ giao dịch ra Excel.
6. **Sao lưu:** định kỳ vào **Cài đặt → Tải bản sao lưu (.json)**.

## Về sao kê PDF

- Chỉ đọc được **PDF gốc có lớp chữ** (tải trực tiếp từ ngân hàng). PDF scan hoặc chụp ảnh thì không đọc được.
- Nếu PDF của ngân hàng có bố cục lạ, app vẫn hiện bảng xem trước để sửa tay cột Thu/Chi trước khi lưu. Khi đó nên ưu tiên dùng file Excel.
