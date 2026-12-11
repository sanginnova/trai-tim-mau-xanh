# HƯỚNG DẪN TRIỂN KHAI WEB APP "TRÁI TIM MÀU XANH" (TẤT CẢ TRONG 1)

Hệ thống gồm **2 file nguồn** (`Code.gs` và `Index.html`), chạy hoàn toàn miễn phí trên **Google Sheets + Google Apps Script**, không cần thuê máy chủ, tự động nạp sẵn danh sách 35 lớp từ file kế hoạch và kết nối trực tiếp với thư mục Google Drive nộp thuyết minh của trường.

---

## BƯỚC 1: Tạo Google Sheets quản lý dữ liệu
1. Truy cập Google Drive của BTC/Trường, bấm **Mới (New) -> Google Trang tính (Google Sheets)**.
2. Đặt tên file: `CSDL Triển Lãm Trái Tim Màu Xanh 2026`.
3. Trên thanh menu của Google Sheets, chọn **Tiện ích mở rộng (Extensions) -> Apps Script**.

---

## BƯỚC 2: Dán mã nguồn vào Apps Script
1. Trong trình soạn thảo Apps Script vừa mở, xóa hết mã mặc định trong file **`Code.gs`**, copy toàn bộ nội dung file `Code.gs` trong thư mục này dán vào và bấm **Lưu (Ctrl+S)**.
2. Bấm dấu **`+`** bên cạnh mục **Tệp (Files)** -> chọn **HTML** -> đặt tên chính xác là **`Index`** *(viết hoa chữ `I`, Apps Script tự lưu thành `Index.html`)*.
3. Xóa hết nội dung mặc định trong `Index.html`, copy toàn bộ nội dung file `Index.html` trong thư mục này dán vào và bấm **Lưu (Ctrl+S)**.

---

## BƯỚC 3: Khởi tạo 5 bảng dữ liệu (1 lần duy nhất)
1. Chọn lại file `Code.gs`.
2. Trên thanh công cụ phía trên, chọn hàm **`initSystem`** -> bấm **Chạy (Run)**.
3. Lần đầu chạy, Google sẽ hỏi cấp quyền truy cập Google Sheets & Google Drive:
   * Bấm **Xem lại quyền (Review permissions)** -> chọn tài khoản Google của thầy/cô.
   * Nếu hiện cảnh báo *"Ứng dụng chưa được xác minh"*: bấm **Nâng cao (Advanced)** -> **Đi tới ... (không an toàn)** -> **Cho phép (Allow)**.
4. Quay lại tab Google Sheets sẽ thấy tự động tạo đủ 5 sheet:
   * `Cau_Hinh`: Chỉnh sửa quy tắc bình chọn (mặc định tối đa `3` lượt/người, tỷ trọng `70%` BGK + `30%` Bình chọn, mã PIN BTC mặc định `221226`).
   * `DS_BGK`: Điền đầy đủ tên các thầy cô Giám khảo và đổi mã PIN riêng cho từng người.
   * `Tac_Pham`: Danh sách 35 lớp (`10D1`–`12B6`).
   * `Binh_Chon`: Tự động lưu từng lượt quét QR của HS/GV/PHHS.
   * `Diem_BGK`: Tự động lưu bảng điểm chi tiết 5 tiêu chí của từng Giám khảo.

---

## BƯỚC 4: Xuất bản thành Web App (Deploy)
1. Ở góc trên bên phải Apps Script, bấm **Triển khai (Deploy) -> Triển khai mới (New deployment)**.
2. Bấm biểu tượng bánh răng ở mục **Chọn loại (Select type)** -> chọn **Ứng dụng web (Web app)**.
3. Cấu hình như sau:
   * **Thực thi dưới dạng (Execute as)**: `Tôi (Me)` *(tài khoản chủ Google Sheets)*.
   * **Ai có quyền truy cập (Who has access)**: **`Bất kỳ ai (Anyone)`** *(bắt buộc chọn mục này để Phụ huynh và Học sinh quét QR không bị lỗi đăng nhập)*.
4. Bấm **Triển khai (Deploy)** -> Copy **URL Ứng dụng web (Web app URL)** (có dạng `https://script.google.com/macros/s/.../exec`).

---

## BƯỚC 5: Đồng bộ Thuyết minh & In 35 Thẻ QR dán lên giá tranh
1. Mở **URL Ứng dụng web** vừa copy -> bấm sang tab **`🛠️ BTC & In 35 Thẻ QR`** -> nhập PIN BTC (mặc định **`221226`**).
2. Bấm nút **`🔄 Đồng bộ Thuyết minh Drive`**: Hệ thống tự quét thư mục Google Drive nộp bài của trường (`1ztP5BRzATbtEpbhIgdPNdNfeeHRHB-b6`), khớp tên file theo mã lớp (`10D1`, `11B2`, ...) và tự bật quyền xem công khai để người quét QR đọc được ngay.
3. Dùng nút **`Sửa`** trên bảng để điền bổ sung tên tác phẩm của 7 lớp còn thiếu (`10D2`, `10D8`, `10D14`, `11B3`, `11B5`, `11B9`, `11B12`) hoặc gắn thêm link ảnh chụp tranh sau khi dựng xong sảnh A1 (15/12).
4. Bấm **`🖨️ Tạo & In 35 Thẻ QR`** -> dán đường link Web App URL ở Bước 4 -> bấm **`Tạo 35 Mã QR Ngay`** -> bấm **`🖨️ In / Lưu PDF (A4)`**.
   * Mỗi thẻ QR đều trỏ thẳng về lớp tương ứng (`?lop=10D1`, `?lop=10D2`, ...). Khách tham quan chỉ cần giơ camera điện thoại quét là mở ngay thông tin tác phẩm + file thuyết minh + nút bình chọn!

---

## Mẹo xem thử giao diện ngay lập tức trên máy tính
Thầy/cô có thể **nhấp đúp mở trực tiếp file `Index.html`** bằng Chrome/Edge ngay bây giờ (không cần chờ cài Google Sheets) để xem trước toàn bộ giao diện 4 tab, thử chấm điểm BGK (PIN demo `1111`), thử bình chọn và xem mẫu 35 thẻ QR in A4!
