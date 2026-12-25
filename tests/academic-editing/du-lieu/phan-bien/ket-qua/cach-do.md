# Cách đo ngày 12/11/2026

- Máy chủ và máy trạm chạy trên cùng một máy tính xách tay.
- 40 tài khoản ảo do tập lệnh điều khiển, chạy trong một giờ. Chưa có bạn đọc thật nào dùng phần mềm.
- `tim-sach.csv`: từ lúc tập lệnh bấm nút tìm đến khi danh sách hiện ra, 100 yêu cầu.
- `gia-han.csv`: từ lúc gửi yêu cầu gia hạn đến khi nhận phản hồi, 100 yêu cầu.
- `thong-bao.csv`: từ lúc máy chủ gửi thông báo nhắc trả sách đến khi máy trạm hiển thị, 60 thông báo.
- p95 là giá trị ở vị trí thứ 95 % sau khi xếp tăng dần.
- Bộ nhớ đệm luôn bật trong cả ba phép đo. Chưa đo khi tắt bộ nhớ đệm.

# Lần đo ngày 05/10/2026

Trước khi thêm chỉ mục cho bảng sách. Thời gian tìm sách có trung vị 640 ms, 100 yêu cầu, cùng máy và cùng tập lệnh.
