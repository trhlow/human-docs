# Chương 3. Thiết kế

## 3.1 Phạm vi

Hai chỗ tôi muốn làm kỹ là tìm sách và gia hạn. Phần mềm chưa được dùng tại thư viện.

## 3.2 Kiến trúc

Theo tài liệu [1], phần mềm chia làm ba lớp. Hình 3.1 được lấy từ tài liệu [1] và trình bày kiến trúc ba lớp theo tài liệu [1].

Hình 3.1. Kiến trúc ba lớp theo tài liệu [1] (Nguồn: [1])

Bảng 3.1 so quyền của ba vai trò. Thủ thư là vai trò duy nhất được xóa phiếu mượn.

Bảng 3.1. Quyền của từng vai trò (Nguồn: [2])

| Vai trò | Tạo phiếu | Xóa phiếu |
|---|---|---|
| Bạn đọc | Không | Không |
| Cộng tác viên | Có | Không |
| Thủ thư | Có | Có |

## 3.3 Phiếu mượn và thông báo

Phiếu mượn được giữ lại khi mất điện nếu máy chủ đã ghi nhận phiếu, trừ phiếu đang nhập dở. Gửi nhắc trả sách xong thì phần mềm im lặng ba ngày.

Bộ nhớ đệm được thiết kế để giảm thời gian tìm sách. Phần này tôi chưa đo riêng.

# Chương 4. Thử nghiệm

## 4.1 Thời gian tìm sách

Thời gian tìm sách được tính từ lúc bạn đọc bấm nút đến khi danh sách hiện ra (Bảng 4.1).

Bảng 4.1. Thời gian tìm sách, đơn vị ms

| Ngày đo | Trung vị | p95 |
|---|---:|---:|
| 05/10/2026 | 640 | 1150 |

Lần đo ngày 05/10/2026 ra trung vị 640 ms, hơi lâu so với tôi mong. Thời gian chạy của thuật toán xếp hạng tăng tuyến tính theo số đầu sách.

## 4.2 Chức năng gia hạn

Chức năng gia hạn đã chạy được trong 12 ca kiểm thử. Bạn đọc bấm nút *Gia hạn thêm* để gửi yêu cầu.

Thủ thư dùng thử bản mẫu nhận xét: “Tìm kiểu này nhanh, khỏi lật sổ.”

Kết quả có thể khác khi thư viện có nhiều đầu sách hơn, vì dữ liệu thử chỉ có 1.200 đầu sách.

# Tài liệu tham khảo

[1] Mẫu C., “Kiến trúc phần mềm nhiều lớp”, 2022.

[2] Mẫu D., “Quy trình nghiệp vụ thư viện trường”, 2021.
