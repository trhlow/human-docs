# Phần mềm quản lý thư viện trường

# Chương 3. Thiết kế

## 3.1 Tìm sách

Khi không tìm thấy sách trên kệ, 31 trong 52 bạn đọc được khảo sát cho biết họ hỏi thủ thư [1, tr. 12]. Bạn đọc bỏ dở lượt tra cứu khi phải chờ quá ba giây [2, tr. 5].

Bộ nhớ đệm được thiết kế để giảm thời gian tìm sách. Danh sách kết quả được giữ trong bộ nhớ của máy chủ trong năm phút.

# Chương 4. Thử nghiệm

## 4.1 Điều kiện đo

Phép đo chạy ngày 12/11/2026 trên một máy tính xách tay, với 40 tài khoản ảo do tập lệnh điều khiển trong một giờ. p95 là giá trị ở vị trí thứ 95 % sau khi xếp tăng dần.

## 4.2 Thời gian tìm sách

Thời gian tìm sách được tính từ lúc bấm nút tìm đến khi danh sách hiện ra (Bảng 4.1).

Bảng 4.1. Thời gian xử lý, đơn vị ms

| Thao tác | Số lượt | Trung vị | p95 |
|---|---:|---:|---:|
| Tìm sách | 100 | 180 | 412 |
| Gia hạn | 100 | 120 | 230 |

Thời gian tìm sách lớn nhất là 412 ms.

Ở lần đo ngày 05/10/2026, trước khi thêm chỉ mục cho bảng sách, trung vị là 640 ms.

## 4.3 Thời gian gia hạn

95 % yêu cầu gia hạn hoàn thành trong 230 ms hoặc ít hơn. Yêu cầu chậm nhất mất 655 ms.

## 4.4 Thông báo nhắc trả sách

Thời gian gửi thông báo từ máy trạm lên máy chủ có trung vị 85 ms trong 60 thông báo.

# Chương 5. Kết luận

Phần mềm đã phục vụ 40 bạn đọc tại thư viện trong một giờ. Bộ nhớ đệm đã giảm thời gian tìm sách.

Các phép đo chạy trên một máy nên chưa đại diện cho điều kiện mạng của thư viện.

# Tài liệu tham khảo

[1] Mẫu A., “Thói quen tìm sách của bạn đọc thư viện trường”, 2024.

[2] Mẫu B., “Giao diện tra cứu trên máy tính thư viện”, 2023.
