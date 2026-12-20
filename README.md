# PHYSI-ZONE 11 – Ôn tập Vật lí 11 (Kết nối tri thức, Chương II. Sóng)

Giáo viên: Nguyễn Thị Thuận · Trường THPT Gia Viễn B

## Tải lên GitHub (khoảng 5 phút)
1. Đăng nhập GitHub → bấm **+** (góc phải) → **New repository**.
2. Repository name: `PHYSI-ZONE-11` → chọn **Public** → **Create repository**.
3. Bấm **uploading an existing file** → kéo thả **toàn bộ nội dung thư mục này** (index.html, README.md, thư mục `mau`, thư mục `may-chu`) → **Commit changes**.
4. Vào **Settings → Pages** → Source: **Deploy from a branch** → Branch: **main**, thư mục **/(root)** → **Save**.
5. Sau 1–2 phút, link app là: `https://<tên-tài-khoản>.github.io/PHYSI-ZONE-11/`
   (ví dụ: `https://nguyenthithuandhsphn-tech.github.io/PHYSI-ZONE-11/`)

## Để cả lớp dùng chung dữ liệu (làm 1 lần, khoảng 10 phút)
Nếu chưa làm bước này, app chạy **chế độ thử**: dữ liệu chỉ lưu trên máy đang mở.

Cách dễ nhất: mở app → bấm dòng **“Giáo viên: nối Google Sheet để cả lớp dùng chung”** (dải màu cam ở đầu trang) hoặc trang Giáo viên → **Cài đặt → Mở trợ lý nối Google Sheet**. Trợ lý có 5 bước kèm hình minh hoạ:
1. Tạo Google Sheet (mở `sheets.new`) → **Tiện ích mở rộng → Apps Script**.
2. Đặt mật khẩu giáo viên → bấm **Sao chép mã máy chủ** → trong Apps Script: Ctrl + A, Ctrl + V, Ctrl + S.
3. **Triển khai → Tùy chọn triển khai mới → Ứng dụng web**; Thực thi với tư cách **Tôi**; Người có quyền truy cập **Bất kỳ ai** → **Triển khai** → cấp quyền (nếu hiện “Google chưa xác minh”: **Nâng cao → Đi tới … → Cho phép**).
4. Dán đường dẫn `…/exec` vào trợ lý → **Kiểm tra kết nối**.
5. Bấm **Tải index.html đã gắn máy chủ** → trên GitHub: **Add file → Upload files** → kéo thả file mới (ghi đè) → **Commit changes**.

(File `may-chu/Code.gs` là bản mã máy chủ dự phòng, mật khẩu mặc định `doi-mat-khau-nay`.)

## Gửi học sinh
Trang Giáo viên → **Lớp học** → nhập danh sách (file mẫu trong thư mục `mau`) → **Sao chép hướng dẫn gửi lớp** → gửi vào nhóm lớp.

## Dùng hằng ngày
- **Phiếu ôn tập**: 10 phiếu có sẵn 18 câu. Mở phiếu → Xem trước → sửa nếu cần → **Duyệt và lưu** → chọn **Đang mở** cho lớp.
- **Thống kê**: tỉ lệ đúng từng câu, câu sai nhiều nhất, phổ điểm, đúng/sai từng học sinh, tổng hợp 10 phiếu và ĐTB.
- **Vinh danh**: bục top 3, học sinh xuất sắc; **Công bố cho học sinh**; **Xuất giấy khen PDF**.
- **Báo cáo**: Excel bảng điểm cả lớp; PDF báo cáo cá nhân gửi phụ huynh.
- **Cuối trang**: dòng “Sản phẩm được tạo bởi giáo viên Nguyễn Thị Thuận” và bộ đếm lượt truy cập (tổng và hôm nay; đếm chung khi đã nối Google Sheet).
- **Cài đặt**: ma trận Biết – Hiểu, tính 0 hay cho làm bù, ngưỡng vinh danh, đổi mật khẩu.
