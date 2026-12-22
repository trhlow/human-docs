# Bằng chứng thực nghiệm

## Lưu ngay sau mỗi lần thử

Làm lúc thử, không đợi tới khi viết báo cáo. Mỗi lần thử một thư mục trong dự án, ví dụ `ket-qua/2027-03-15-thu-tai-lan-1/`, gồm tệp kết quả gốc chưa chỉnh và một `ghi-chep.md`:

```
Ngày, commit:
Câu hỏi cần trả lời:
Máy và phần mềm: (CPU, RAM, hệ điều hành, phiên bản; công cụ tạo tải chạy ở máy nào)
Dữ liệu đầu vào:
Kịch bản, lệnh đã chạy:
Tệp kết quả gốc:
Số đã tính, tính bằng cách nào:
Điều bất thường:
Chưa rõ nguyên nhân:
```

Agent chỉ điền điều thấy được từ lệnh và tệp; phần còn lại để trống và hỏi tác giả. Lần thử hỏng cũng lưu. Bỏ mật khẩu, khóa và dữ liệu cá nhân trước khi đưa vào kho.

## Kiểm một con số thực nghiệm

R2 và E4 của HW nói về tính lại số suy ra, định nghĩa chỉ số, điểm bắt đầu và kết thúc của phép đo. Kiểm thêm:

- Tìm được tệp kết quả gốc không. Không có thì xếp CẦN XÁC NHẬN.
- Đơn vị và cách làm tròn có giống nhau ở mọi chỗ không.
- Số tính trên tập nào: mọi yêu cầu, hay chỉ yêu cầu thành công. Yêu cầu lỗi hoặc quá hạn bị loại thì phải nói ra.
- Trung bình, trung vị, p95, p99, lớn nhất có bị gọi lẫn không.
- Đo chiều nào: gửi đi, nhận về hay cả vòng.
- Số lần chạy khác số tình huống độc lập: chạy lại một kịch bản năm lần vẫn là một kịch bản.
- Có báo mọi lần chạy không, hay chỉ lần đẹp nhất. Bỏ lần nào thì nêu lý do.
- Câu nêu nguyên nhân (“nhờ bộ nhớ đệm nên nhanh hơn”) có phép đo đối chứng, bật và tắt đúng yếu tố đó, không. Không có thì chỉ viết điều quan sát được.
