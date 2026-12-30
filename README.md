# PHYSI-ZONE 11 – Ôn tập Vật lí 11 (Kết nối tri thức, 4 chương)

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
- **Phiếu đã giao** (trang đầu của Giáo viên): mỗi thẻ là một phiếu đã giao cho một lớp, có ngày giao, hạn nộp, số bài đã nộp x/y, ĐTB; nút **Thống kê** và **Xem phiếu** (đáp án, giải thích, tỉ lệ đúng và lựa chọn của học sinh từng câu).
- **Phiếu ôn tập**: 35 phiếu đánh số liên tục theo SGK, chọn ở thanh công cụ: Chương I (Phiếu 1–8), Chương II (Phiếu 9–18, có sẵn câu hỏi), **Học kì I** (Phiếu 19–20), Chương III (Phiếu 21–27), Chương IV (Phiếu 28–33), **Học kì II** (Phiếu 34–35). Phiếu chương I, III, IV đang trống: tải file câu hỏi (Chế độ B) hoặc nhờ Claude soạn.
- **Đề ôn tập học kì** (Phiếu 19–20: Chương I + II; Phiếu 34–35: Chương III + IV, đã có sẵn câu hỏi): theo cấu trúc đề thi tốt nghiệp THPT từ 2025, 50 phút, 28 câu. Phần I: 18 câu nhiều lựa chọn × 0,25 điểm. Phần II: 4 câu Đúng/Sai, mỗi câu đúng 1 ý 0,1; 2 ý 0,25; 3 ý 0,5; 4 ý 1 điểm. Phần III: 6 câu trả lời ngắn × 0,25 điểm. Mức độ Biết – Hiểu – Vận dụng.
- **Tạo đề mới**: ở Phiếu ôn tập, chọn chương rồi bấm **+ Tạo đề mới** → chọn mẫu đề (Mẫu 1 – Phiếu ôn bài 18 câu, 20 phút; Mẫu 2 – Cấu trúc thi TN THPT 28 câu, 50 phút) → đặt tên → tải file câu hỏi hoặc thêm từng câu → **Duyệt và lưu**. Đề tạo thêm được đánh số tiếp theo (Phiếu 36, 37, …), có nhãn “Đề bổ sung” và xoá được khi chưa có học sinh làm. Quy ước mẫu đề chuẩn xem ở mục “Quy ước mẫu đề chuẩn môn Vật lí” ngay trên thanh chọn chương.
- **Đề ôn tập theo mức độ** (mục riêng trong mỗi chương): mỗi bài SGK (Bài 1–26) có 3 đề, tổng 78 đề, khoảng 1 480 câu, tự nạp khi giáo viên đăng nhập lần đầu. **Trung bình**: 20 phút, 12 câu nhiều lựa chọn × 0,5; 2 câu Đúng/Sai × 0,25/ý; 4 câu trả lời ngắn × 0,5. **Khá**: 30 phút, 10 câu × 0,4; 3 câu Đúng/Sai (0,1 – 0,25 – 0,5 – 1); 6 câu trả lời ngắn × 0,5. **Giỏi**: 45 phút, 8 câu × 0,25; 4 câu Đúng/Sai (0,1 – 0,25 – 0,5 – 1); 8 câu trả lời ngắn × 0,5. Giáo viên xem, sửa, **Duyệt và lưu** rồi giao cho lớp như các phiếu khác.
- **Nhận xét sau bài làm**: học sinh nộp bài xong thấy nhận xét ngắn: số câu/ý đúng từng phần, tỉ lệ đúng theo mức Biết – Hiểu – Vận dụng, và mục **Sai lầm cần chú ý** (em chọn gì, đáp án đúng, các lỗi hay gặp như sai dấu, đổi đơn vị, làm tròn). Giáo viên ghi thêm “Sai lầm thường gặp” cho từng câu trong trình soạn câu hỏi.
- **Giao phiếu cho lớp**: mở phiếu → **Duyệt và lưu** → ở danh sách bấm **Giao cho lớp** → đánh dấu lớp, đặt **hạn nộp** nếu cần (hết hạn phiếu tự đóng). Học sinh lớp đó thấy phiếu ngay trong chương tương ứng.
- **Lưu ý quan trọng**: khi chưa nối Google Sheet, app chạy bản thử, dữ liệu chỉ nằm trên máy đang dùng, nên học sinh ở máy khác **không thấy phiếu**. Hãy nối Google Sheet (mục ở trên) trước khi giao phiếu thật.
- **Thống kê**: tỉ lệ đúng từng câu, câu sai nhiều nhất, phổ điểm, đúng/sai từng học sinh, tổng hợp các phiếu đã giao và ĐTB.
- **Vinh danh**: bục top 3, học sinh xuất sắc; **Công bố cho học sinh**; **Xuất giấy khen PDF**.
- **Báo cáo**: Excel bảng điểm cả lớp; PDF báo cáo cá nhân gửi phụ huynh.
- **Cuối trang**: dòng “Sản phẩm được tạo bởi giáo viên Nguyễn Thị Thuận” và bộ đếm lượt truy cập (tổng và hôm nay; đếm chung khi đã nối Google Sheet).
- **Cài đặt**: ma trận Biết – Hiểu, tính 0 hay cho làm bù, ngưỡng vinh danh, đổi mật khẩu.
