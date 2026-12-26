# Phần mềm quản lý vườn ươm cây giống

# Cài đặt và vận hành

## Cài đặt phần mềm

Máy chủ của vườn ươm được cài theo thứ tự dưới đây.

1. Cài hệ điều hành.
2. Tạo tài khoản quản trị riêng cho người trực vườn, không dùng chung tài khoản với máy bán hàng đang đặt ở quầy.
3. Cài cơ sở dữ liệu.
4. Tạo bảng lô cây.
5. Nhập danh mục giống.
6. Nhập sơ đồ luống.
7. Đặt lịch sao lưu.
8. Mở cổng mạng.
9. Cài trình duyệt trên máy tính bảng.
10. Đăng nhập bằng tài khoản quản trị trên máy tính bảng, rồi so tên từng luống trên màn hình với bảng tên cắm ở đầu luống.
11. Quét thử mã của một khay cây, kiểm tra tên giống, ngày gieo và số cây hiện ra có đúng với thẻ giấy treo trên khay hay không.
12. Tắt máy chủ rồi bật lại, chờ phần mềm tự khởi động và mở lại trang sơ đồ luống để chắc dữ liệu vừa nhập vẫn còn đủ.

Cài xong thì giữ thẻ giấy thêm hai tuần để đối chiếu.

## Nhập một lô cây

1. Chuẩn bị lô cây.
   - Đếm số hạt đã gieo trên từng khay và ghi vào thẻ, kể cả những khay phải gieo lại vì bị mưa làm trôi mất lớp đất mặt.
   - Dán mã lên khay.
2. Nhập lô vào phần mềm.
   - Quét mã khay.
   - Nhập số hạt.
3. In thẻ mới.

Tệp sao lưu có mã băm SHA256 đi kèm. Trang quản lý chạy qua HTTP2. Tọa độ luống nằm ở cột x1 và y1 của bảng luống.

# Các đại lượng tính trong phần mềm

## Tỉ lệ sống

Tỉ lệ sống của một lô, tính bằng phần trăm, lấy theo sổ tay ươm cây [1]:

S = (N_1 - N_2) / N_0 * 100

Trong đó N_0 là số hạt đã gieo, N_1 là số cây còn trên khay ngày kiểm, N_2 là số cây bị bệnh phải bỏ. Công thức chỉ dùng khi N_0 > 0.

## Nước tưới

Lượng nước trung bình cho một khay trong ngày, tính bằng lít:

W = (W_s + W_c) / K

Trong đó W_s là lượng nước tưới buổi sáng, W_c là lượng nước tưới buổi chiều, K là số khay, K > 0. Mã nguồn cộng riêng từng buổi nhưng cho cùng kết quả khi K > 0:

W = W_s / K + W_c / K

Thời gian tưới một luống, tính bằng phút:

D = D_0 + L / Q

Trong đó D_0 là thời gian mở van, L là lượng nước của luống tính bằng lít, Q là lưu lượng tính bằng lít trên phút, Q > 0.

## Chi phí của một đợt ươm

Chi phí của đợt ươm có ba giống, tính bằng nghìn đồng:

C = n_1 * g_1 * (1 + h_1) + n_2 * g_2 * (1 + h_2) + n_3 * g_3 * (1 + h_3) + (F_1 + F_2) / 12

Trong đó n là số hạt, g là giá một hạt, h là tỉ lệ hạt dự phòng của từng giống, F_1 và F_2 là tiền thuê đất và tiền điện của một năm. Đợt ươm kéo dài một tháng.

## Xếp hạng lô cây

Phần mềm xếp hạng các lô để chọn lô chuyển ra vườn trước. Điểm xếp hạng do tác giả tự đặt, dùng lại tỉ lệ sống S ở công thức đầu tiên của chương này:

R = k2 * S - 5 * T

Trong đó T là số tuần lô cây bị chậm so với lịch.

Hàm tính tỉ lệ sống trong mã nguồn:

```
s = (n1 - n2) / n0 * 100
```

# Tài liệu tham khảo

[1] Trạm Giống cây Ví dụ, Sổ tay ươm cây giống. Nhà xuất bản Ví dụ, 2021.

[2] Trần Văn Mẫu, Tưới tiết kiệm cho vườn ươm. Nhà xuất bản Ví dụ, 2019.

# Phụ lục: Khôi phục dữ liệu

Khi máy chủ hỏng, khôi phục từ tệp sao lưu theo các bước sau.

1. Kiểm tra mã băm của tệp.
2. Dừng phần mềm.
3. Chép tệp sao lưu vào thư mục dữ liệu, giữ lại thư mục cũ dưới tên khác cho tới khi đã đối chiếu xong số lô cây.
4. Bật phần mềm.
