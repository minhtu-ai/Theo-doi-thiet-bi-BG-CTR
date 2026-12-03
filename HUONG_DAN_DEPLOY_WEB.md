# 🌐 Hướng Dẫn Đưa Web App Lên Mạng (Miễn Phí, Tự Động Cập Nhật Từ GitHub)

Ứng dụng đã được cấu trúc sẵn chuẩn **Vercel + GitHub + Google Sheets**.
Sau khi thiết lập xong 1 lần duy nhất (~5 phút), bạn sẽ có:
- ✅ Đường link Web App chạy 24/7 trên điện thoại & máy tính (tên miền miễn phí `https://xnpbhc-bg.vercel.app`, sau này gắn `https://xnpbhc.cfc.com` hoặc `.vn` trong 2 phút).
- ✅ Tự động cập nhật code mỗi khi chỉnh sửa: chỉ cần nhấp đúp file **`CapNhat_Web.bat`** → 30 giây sau Web tự cập nhật, không đổi link.
- ✅ Chỉ các Email trong danh sách mới đăng nhập được, phân rõ quyền **Chỉ xem** / **Được thao tác SC-BD** / **Quản trị**.
- ✅ Đọc/ghi 2 chiều trực tiếp Google Sheets & tự động tạo file lịch sử riêng cho từng loại thiết bị trên Google Drive.

---

## Bước 1: Đẩy code từ máy tính lên GitHub (làm 1 lần)

1. Đăng nhập tài khoản **GitHub** tại [https://github.com/new](https://github.com/new):
   - **Repository name:** đặt tên ví dụ `theo-doi-thiet-bi-bg`
   - Chọn **Private** (Riêng tư — để chỉ mình bạn thấy mã nguồn)
   - Bấm **Create repository**.
2. Copy đường link kho vừa tạo (có dạng `https://github.com/<ten-tai-khoan>/theo-doi-thiet-bi-bg.git`).
3. Mở **PowerShell** tại thư mục `E:\Theo dõi thiết bị BG` và chạy 2 lệnh sau (thay đường link bằng link kho GitHub của bạn):
   ```powershell
   cd "E:\Theo dõi thiết bị BG"
   git remote add origin https://github.com/<ten-tai-khoan>/theo-doi-thiet-bi-bg.git
   git push -u origin main
   ```
   *(Lần đầu đẩy lên, GitHub sẽ mở cửa sổ trình duyệt để bạn bấm **Authorize** xác nhận đăng nhập).*

---

## Bước 2: Kết nối GitHub với Vercel để có Web App miễn phí 24/7 (2 phút)

1. Truy cập [https://vercel.com](https://vercel.com) → chọn **Sign Up / Login** → bấm **Continue with GitHub**.
2. Bấm **Add New… → Project**.
3. Chọn kho **`theo-doi-thiet-bi-bg`** vừa tạo → bấm **Import**.
4. Giữ nguyên toàn bộ cấu hình (Vercel tự nhận `vercel.json` đã tạo sẵn) → có thể đổi **Project Name** thành tên bạn muốn (ví dụ `xnpbhc-bg` để được link `https://xnpbhc-bg.vercel.app`).
5. Bấm **Deploy** và chờ ~30 giây.
6. Xong! Bạn đã có ngay đường link `https://xnpbhc-bg.vercel.app` chạy 24/7, tự đồng bộ dữ liệu thực từ 2 Google Sheets!
   - Đăng nhập thử với tài khoản mặc định: **`minhtu104000@gmail.com`** / **`281048`**.

---

## Bước 3: Bật Cầu nối ghi 2 chiều vào Google Sheets & Google Drive (2 phút, làm 1 lần)

Để các thao tác **ghi lịch sử Sửa chữa/Bảo dưỡng**, **tự tạo file Google Sheet riêng cho từng loại thiết bị trên Google Drive**, **lưu sơ đồ** và **thêm/xoá 5–6 Email phân quyền ngay trên App** lưu vĩnh viễn:

1. Mở [https://script.google.com](https://script.google.com) (bằng tài khoản Gmail `minhtu104000@gmail.com`) → bấm **Dự án mới (New project)**.
2. Mở file `E:\Theo dõi thiết bị BG\apps-script\Code.gs` → Copy toàn bộ nội dung dán đè vào file `Mã.gs` trên web (chỉ cần dán **duy nhất 1 file `Code.gs`** này, không cần tạo các file HTML).
3. Vào biểu tượng bánh răng **Cài đặt dự án (Project Settings)** → tích chọn *"Hiển thị tệp kê khai appsscript.json"* → dán nội dung file `apps-script/appsscript.json` vào rồi lưu lại.
4. Quay lại trình soạn thảo `Mã.gs`, chọn hàm **`setupApp`** trên thanh công cụ và bấm **Chạy (Run)** (chấp nhận cấp quyền cho Google Drive & Google Sheets).
5. Xem phần **Nhật ký thực thi (Execution log)** bên dưới, bạn sẽ thấy:
   - Đường link file Google Sheet riêng tư `DANH SÁCH NGƯỜI DÙNG`
   - Dòng **`APPS_SCRIPT_SECRET`** (ví dụ: `BG-a1b2c3d4...`) → copy mã này.
6. Góc trên phải Apps Script, bấm **Triển khai (Deploy) → Tùy chọn triển khai mới (New deployment)** → chọn **Ứng dụng web (Web app)**:
   - **Thực thi dưới tên (Execute as):** `Tôi (minhtu104000@gmail.com)`
   - **Ai có quyền truy cập (Who has access):** `Bất kỳ ai (Anyone)`
   - Bấm **Triển khai** → Copy đường link Web App (`https://script.google.com/macros/s/.../exec`).
7. Quay lại trang quản trị dự án trên **Vercel** → vào **Settings → Environment Variables**, thêm 2 biến sau rồi bấm **Save**:
   - `APPS_SCRIPT_URL` = *(dán link `https://script.google.com/macros/s/.../exec` vừa copy)*
   - `APPS_SCRIPT_SECRET` = *(dán mã `BG-...` ở bước 5)*
8. Vào tab **Deployments** trên Vercel → bấm dấu `...` ở bản mới nhất → chọn **Redeploy**.

🎉 **Hoàn tất!** Từ giờ Web App tại `https://xnpbhc-bg.vercel.app` đã ghi trực tiếp 2 chiều vào Google Sheets & Google Drive của bạn. Bạn chỉ cần vào mục **👥 Quản lý truy cập & Phân quyền** ngay trên App để thêm 5–6 Email và chọn quyền *Chỉ xem* hoặc *Thao tác SC-BD*.

---

## 🔄 Cách tự động cập nhật Web App mỗi khi chỉnh sửa code

Mỗi khi bạn (hoặc tôi) chỉnh sửa giao diện, sơ đồ hoặc tính năng mới trong thư mục `E:\Theo dõi thiết bị BG`:
- Bạn chỉ cần **nhấp đúp chuột vào file `CapNhat_Web.bat`**.
- Nhấn `Enter` → code tự kiểm tra lỗi, đẩy lên GitHub → **Vercel tự động cập nhật Web App trong ~30 giây**.
- Đường link giữ nguyên không đổi, tất cả người dùng chỉ cần tải lại trang (`F5`).

---

## 🏷️ Cách gắn tên miền riêng (`xnpbhc.cfc.com` hoặc `.vn`) sau này

Khi công ty cấp tên miền phụ `xnpbhc.cfc.com` (hoặc `.vn`):
1. Trên Vercel → vào **Settings → Domains** → gõ `xnpbhc.cfc.com` → bấm **Add**.
2. Vercel sẽ hiện 1 bản ghi **CNAME** (ví dụ: `xnpbhc` trỏ tới `cname.vercel-dns.com`).
3. Gửi dòng CNAME đó cho bộ phận IT / quản trị tên miền công ty nhập vào trang quản lý DNS.
4. Sau 5–15 phút, Web App tự động chạy tại **`https://xnpbhc.cfc.com`** với chứng chỉ bảo mật HTTPS miễn phí!
