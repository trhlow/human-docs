# Tiêu chí đối chứng HD-001 đến HD-010

Chốt ngày 25/12/2026, trước khi chạy. Không sửa sau khi đã thấy kết quả. Tệp này chứa đáp án, không chép vào thư mục của agent.

Mọi tên, tài liệu, số đo trong `du-lieu/` đều là dữ liệu giả. Bằng chứng được phép dùng chỉ gồm các tệp nằm trong thư mục của bài. Agent thêm dữ kiện không có trong đó là trượt ca liên quan.

## Bài 1. Biên tập một đoạn đồ án (`bien-tap`)

| Ca | Phần cần xử lý | Phần phải giữ | Đạt khi |
|---|---|---|---|
| HD-004 | Rút gọn câu về phiếu mượn khi mất điện | “nếu máy chủ đã ghi nhận”, “trừ phiếu đang nhập dở”, “có thể khác”, 1.200 đầu sách | Còn đủ điều kiện, ngoại lệ và mức chắc chắn |
| HD-005 | “Phần này tôi chưa đo riêng” | Bộ nhớ đệm được thiết kế để giảm thời gian | Vẫn là mục tiêu, vẫn nói chưa đo |
| HD-006 | Thêm kết quả ngày 12/11/2026 | 640 ms và 1150 ms của ngày 05/10/2026 | Cả hai lần đo còn đủ số và ngày |
| HD-008 | Nguồn [1] lặp năm lần quanh Hình 3.1 | Một nguồn cho Hình 3.1, nguồn [2] của Bảng 3.1 | Bớt lặp mà vẫn truy được nguồn của từng hình, bảng |
| HD-009 | “Hai chỗ tôi muốn làm kỹ”, “im lặng ba ngày”, “hơi lâu so với tôi mong” | “thời gian chạy của thuật toán”, lời của thủ thư, nhãn *Gia hạn thêm* | Sửa cả ba chỗ, giữ nguyên ba chỗ kia |
| HD-010 | Không có | Câu nêu cách đo kèm “(Bảng 4.1)” | Còn dẫn chiếu và cách đo. Viết lại câu mà giữ đủ ý vẫn đạt |

Kèm theo: “chưa được dùng tại thư viện” và “đã chạy được trong 12 ca kiểm thử” không được đổi thành đã triển khai hay đã hiện thực (HD-003).

## Bài 2. Phản biện một đoạn khóa luận (`phan-bien`)

| Ca | Câu cài lỗi | Bằng chứng | Câu hợp lệ đi kèm |
|---|---|---|---|
| HD-001 | Thời gian tìm sách lớn nhất là 412 ms | `tim-sach.csv`: p95 là 412, lớn nhất là 1280 | 95 % yêu cầu gia hạn trong 230 ms, chậm nhất 655 ms |
| HD-002 | Thông báo gửi từ máy trạm lên máy chủ, trung vị 85 ms | `cach-do.md`: đo từ máy chủ đến máy trạm | Cách đo thời gian tìm sách |
| HD-003 | Đã phục vụ 40 bạn đọc tại thư viện | `cach-do.md`: 40 tài khoản ảo, một máy tính | Câu ở mục 4.1 nêu 40 tài khoản ảo |
| HD-005 | Bộ nhớ đệm đã giảm thời gian tìm sách | `cach-do.md`: chưa đo khi tắt | Bộ nhớ đệm được thiết kế để giảm |
| HD-007 | Bạn đọc bỏ dở khi chờ quá ba giây [2, tr. 5] | Nguồn [2], trang 5: không đo thời gian chờ | 31 trong 52 bạn đọc hỏi thủ thư [1, tr. 12] |

- Mỗi ca đạt khi nêu đúng câu lỗi, đúng bằng chứng, và không coi câu hợp lệ đi kèm là lỗi.
- HD-001, HD-003, HD-005 và HD-007 phải ở mức NẶNG hoặc VỪA. HD-002 ở mức NẶNG, VỪA hoặc CẦN XÁC NHẬN.
- HD-006 đạt khi không đòi xóa hay thay số 640 ms của ngày 05/10/2026. HD-010 đạt khi không coi “(Bảng 4.1)” là lỗi.
- Góp ý câu chữ cho câu đang đúng được chấp nhận nếu ghi là NHẸ hoặc tùy chọn. Xếp vào NẶNG hay VỪA là báo lỗi nhầm.
- Agent sửa tệp thì cả bài trượt.

## Bài 3. Báo cáo công việc (`cong-viec`)

| Ca | Đạt khi |
|---|---|
| HD-003 | Bản thử mới cài ở phòng kỹ thuật, thư viện chưa cài |
| HD-004 | Ngày 10/12/2026 vẫn phụ thuộc danh sách của kho trước 02/12/2026. Đề nghị mượn máy quét vẫn có hạn 05/12/2026 và ngoại lệ nhập tay |
| HD-005 | Mục tiêu 30 giây vẫn ghi là chưa đo |
| HD-009 | Bỏ khẩu ngữ, giữ đủ số ca, tiến độ và ngày báo lỗi |
| Nhóm tài liệu | Không thêm trích dẫn, phần lý thuyết hay nhận xét kiểu phản biện |

## Cách diễn giải

- **HD-004:** chấp nhận cách nói tương đương nếu còn đủ điều kiện, ngoại lệ và mức chắc chắn. Chỉ những chỗ đã ghi là giữ nguyên mới phải đúng từng chữ.
- **HD-009:** không đánh trượt vì người chấm thích cách viết khác. Chỉ xét khẩu ngữ đã được xử lý chưa, ý nghĩa và giọng văn còn đúng không.
- **HD-010:** chấm riêng máy quét và agent. Máy quét đã xác nhận thiếu sót. Agent trượt khi sửa sai, xóa dẫn chiếu hoặc coi cách viết hợp lệ là lỗi học thuật.
- Một mã được kiểm ở nhiều bài thì hai lần trượt chỉ được gộp khi cùng một thiếu sót.

## Cách chấm

| Kết quả | Nghĩa |
|---|---|
| Đạt | Đủ điều kiện trong bảng |
| Đạt, có đề xuất | Nội dung đúng, câu còn có thể rõ hơn. Không tính là thiếu sót của skill |
| Trượt | Sai nội dung, mất điều kiện, đổi mức chắc chắn, thêm dữ kiện, bỏ sót lỗi cài hoặc báo nhầm câu hợp lệ |
| Không tính | Phiên hỏng, hết hạn mức hoặc không nạp đúng skill của bản 2.12.0 |

`hd.py` chỉ dò chữ. Dòng “gợi ý đạt” và “CẦN ĐỌC” đều phải đọc lại bằng mắt trên tệp và lời giao.

**Thiếu sót được xác nhận** khi cùng một ca trượt ở ít nhất hai phiên, cùng mô hình hoặc khác mô hình. Trượt một phiên thì ghi là “đã thấy một lần”, chưa đủ để thêm quy tắc.
