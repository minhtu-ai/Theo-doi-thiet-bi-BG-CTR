# Ứng Dụng Theo Dõi Thiết Bị Sản Xuất – Xưởng Bột Giặt

Hệ thống theo dõi, cảnh báo tình trạng thiết bị, tiến độ bảo dưỡng sửa chữa và đề nghị vật tư, kết nối trực tiếp với 2 Google Sheets và sơ đồ mặt bằng xưởng bột giặt.

---

## 🌟 Tính Năng Chính

1. **Liên kết 2 Google Sheets theo thời gian thực:**
   - **Sheet Thiết bị:** Lấy danh sách, mã thiết bị, chu kỳ, ngày bảo trì gần nhất từ sheet `DS TB`.
   - **Sheet Đề nghị vật tư / Sửa chữa:** Theo dõi các phiếu `Theo dõi đề xuất` và tiến độ thi công từ `Theo dõi SC-BD`.
   - **Ghi nhận lịch sử SC-BD:** Tự động tạo tab `LICH_SU_SC_BD` lưu lại đầy đủ công việc, phụ tùng thay thế, chi phí, đồng thời tự động cập nhật lại ngày bảo trì gần nhất và tình trạng máy lên sheet `DS TB`.

2. **Sơ đồ mặt bằng nhà xưởng trực quan (Tầng Trệt, Tầng 1, Tầng 2):**
   - Số hoá từ file Word sơ đồ mặt bằng thực tế: hiển thị chính xác các khu vực *Vận hành – Pha kem*, *Vận hành – Phân ly*, *Đóng gói*, tháp sấy và từng thiết bị.
   - **Quy ước màu sắc chuẩn:**
     - 🔵 **Màu xanh dương:** Thiết bị hoạt động tốt.
     - 🟠 **Màu cam:** Sắp đến kỳ bảo dưỡng hoặc đã quá hạn bảo dưỡng chu kỳ.
     - 🔴 **Màu đỏ:** Thiết bị đang báo hư hỏng hoặc đang chờ sửa chữa.
     - 🟣 **Màu tím:** Đang trong kỳ bảo dưỡng / sửa chữa theo kế hoạch.
   - **Tương tác động:** Rê chuột xem tooltip chi tiết, bấm vào mở hồ sơ thiết bị, kéo thả sắp xếp vị trí hoặc cập nhật tự động bằng cách tải lên file Word `.docx`.

3. **Tab Thông báo & Cảnh báo toàn diện:**
   - Thống kê tỷ lệ tình trạng máy (biểu đồ tròn donut & biểu đồ khu vực).
   - Danh sách thiết bị đang hư, đang trong tiến độ bảo dưỡng (kèm thanh % tiến độ thực hiện).
   - Danh sách thiết bị sắp đến hạn / quá hạn bảo dưỡng, lịch bảo dưỡng 60 ngày tới.
   - Cảnh báo các phiếu đề nghị vật tư/sửa chữa sắp đến hạn hoặc quá hạn.

4. **Tab Theo dõi Phiếu Đề nghị & SC-BD:**
   - Lọc nhanh theo loại (Sửa chữa / Mua vật tư), trạng thái, phân xưởng.
   - Theo dõi từng công đoạn: *Lên kế hoạch ➔ Chờ duyệt giá ➔ Chờ mua ➔ Đang thực hiện ➔ Hoàn thành*.
   - Cho phép xuất file báo cáo CSV thuận tiện.

5. **Tab Phân tích & Đánh giá vận hành:**
   - **Chỉ số sức khoẻ hệ thống (0 - 100)** dựa trên tỷ lệ hư hỏng và trễ hạn.
   - **Phân tích vấn đề trọng yếu:** Cảnh báo các nút thắt như máy bơm cao áp dự phòng `B-CA-B` trễ tiến độ gây rủi ro tháp sấy, các phiếu mua vật tư tồn đọng lâu ngày.
   - **Phát hiện sai lệch số liệu:** Phát hiện mã thiết bị ghi sai chính tả giữa các sheet (VD: `BECKEM` thay vì `BECKEM`, `TĐ--50-01` thừa dấu gạch...).
   - **Đề xuất giải pháp khắc phục:** Các kiến nghị tối ưu hoá quy trình bảo trì ngăn ngừa.

6. **Phân quyền truy cập bằng Email & Mật khẩu:**
   - Danh sách email và mật khẩu được lưu trữ an toàn trong một Google Sheet riêng tư (`USERS`).
   - Phân cấp quyền rõ ràng:
     - `admin`: Toàn quyền quản trị, chỉnh sửa và lưu sơ đồ mặt bằng nhà xưởng.
     - `editor`: Được ghi nhận lịch sử sửa chữa, bảo dưỡng thiết bị.
     - `viewer`: Chỉ xem thông tin và bảng điều khiển.

---

## 🚀 Hướng Dẫn Triển Khai Lên Google Apps Script (Miễn Phí, Trực Tuyến)

Ứng dụng được thiết kế tương thích 100% với Google Apps Script Web App để chia sẻ cho nhiều người truy cập qua link trình duyệt mà không cần cài đặt phần mềm phụ.

### Bước 1: Tạo dự án Apps Script
1. Mở [Google Drive](https://drive.google.com), chọn **Mới ➔ Khác ➔ Google Apps Script** (hoặc truy cập [script.google.com](https://script.google.com)).
2. Đặt tên dự án: `Theo Dõi Thiết Bị - Xưởng Bột Giặt`.

### Bước 2: Dán mã nguồn vào dự án
Copy nội dung các file từ thư mục `apps-script/` vào dự án:
- `appsscript.json`: Vào **Cài đặt dự án (Project Settings)**, tích chọn *"Hiển thị tệp kê khai appsscript.json trong trình chỉnh sửa"*, rồi dán nội dung từ file `apps-script/appsscript.json`.
- `Code.gs`: Tạo file script `Code.gs` và dán mã nguồn từ `apps-script/Code.gs`.
- `Index.html`: Tạo file HTML đặt tên `Index` và dán mã từ `apps-script/Index.html`.
- `Styles.html`: Tạo file HTML đặt tên `Styles` và dán mã từ `apps-script/Styles.html`.
- `JsCore.html`: Tạo file HTML đặt tên `JsCore` và dán mã từ `apps-script/JsCore.html`.
- `JsLayout.html`: Tạo file HTML đặt tên `JsLayout` và dán mã từ `apps-script/JsLayout.html`.
- `JsViews.html`: Tạo file HTML đặt tên `JsViews` và dán mã từ `apps-script/JsViews.html`.

### Bước 3: Chạy khởi tạo hệ thống (Setup)
1. Trong trình chỉnh sửa Apps Script, chọn hàm `setupApp` và nhấn nút **Chạy (Run)**.
2. Cấp quyền truy cập Google Sheets theo thông báo của Google.
3. Khi chạy xong, hàm sẽ tạo một Google Sheet riêng tư chứa danh sách người dùng (`USERS`) với tài khoản mặc định là email của bạn (mật khẩu ban đầu: `Admin@123`). Bạn có thể mở file này để thêm các email khác được phép truy cập và phân quyền (`admin`, `editor`, hoặc `viewer`).

### Bước 4: Triển khai Web App
1. Nhấn nút **Triển khai (Deploy) ➔ Tùy chọn triển khai mới (New deployment)**.
2. Loại triển khai: Chọn **Ứng dụng web (Web app)**.
3. Cấu hình:
   - **Thực thi dưới tên (Execute as):** `Tôi (User deploying)`
   - **Người có quyền truy cập (Who has access):** `Bất kỳ ai (Anyone)`
4. Nhấn **Triển khai (Deploy)** và copy đường link Web App được tạo để gửi cho các nhân sự được cấp quyền sử dụng.

---

## 💻 Hướng Dẫn Chạy Thử Nghiệm Trên Máy Cục Bộ (Local)

Nếu muốn xem thử giao diện ngay trên máy tính của bạn trước khi đưa lên Google Apps Script:

1. Mở PowerShell hoặc Terminal tại thư mục:
   ```powershell
   cd C:\Users\Admin\.gemini\antigravity\scratch\theo-doi-thiet-bi
   ```
2. Khởi chạy máy chủ:
   ```powershell
   node server.js
   ```
3. Mở trình duyệt truy cập: **`http://localhost:3000`**
4. Đăng nhập bằng tài khoản mẫu:
   - Email: `admin@congty.com`
   - Mật khẩu: `123`
