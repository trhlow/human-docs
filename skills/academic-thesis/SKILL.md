---
name: academic-thesis
description: Use when reviewing, cross-checking or defending a Vietnamese academic report - đồ án, khóa luận, báo cáo thực tập, báo cáo nghiên cứu khoa học - for example "phản biện báo cáo", "nhận xét đồ án", "kiểm tra lại lần nữa", "kiểm chứng trích dẫn", "tài liệu tham khảo có đúng không", "báo cáo có khớp mã nguồn, slide, video không", "chốt bản nộp", "chuẩn bị bảo vệ", "luyện trả lời hội đồng", or when recording experiment results that will later go into the report. For writing the prose use humanize-writing, for the Word file use docx-layout.
---

# Kiểm chứng và bảo vệ báo cáo học thuật

Báo cáo kỹ thuật hay sai ở khoảng cách giữa điều đã làm, điều đã đo và điều kết luận. Skill này đối chiếu báo cáo với sản phẩm thật và với nguồn gốc. Phần viết câu chữ thuộc skill humanize-writing (gọi tắt là HW), phần tệp Word thuộc docx-layout; hai skill đó nằm cạnh skill này.

Đường dẫn trong skill này tính từ thư mục chứa tệp SKILL.md này.

## Chọn việc

Chỉ đọc tệp ứng với việc được yêu cầu.

| Người dùng cần | Đọc |
|---|---|
| Phản biện, nhận xét, kiểm tra lại sau khi sửa, hỏi đã chốt được chưa | `references/review.md` |
| Kiểm chứng trích dẫn, tài liệu tham khảo | `references/sources.md` |
| Đối chiếu báo cáo với đề cương, mã nguồn, slide, video; kiểm trước khi nộp | `references/consistency.md` |
| Chuẩn bị bảo vệ, luyện trả lời hội đồng | `references/defense.md` |
| Lưu kết quả thử nghiệm khi đang làm dự án, kiểm số liệu thực nghiệm | `references/evidence.md` |

Quy định của khoa, tên trường, đề tài, giới hạn số trang nằm trong dự án của người dùng (đề cương, mẫu, CLAUDE.md hoặc AGENTS.md của dự án), không ghi vào skill này.

## Nguồn chuẩn cho từng loại thông tin

| Thông tin | Đối chiếu với |
|---|---|
| Chức năng đã làm | Mã nguồn và kết quả kiểm thử |
| Cấu trúc cơ sở dữ liệu | Migration, lược đồ hiện hành |
| Kết quả thực nghiệm | Tệp kết quả gốc và mã đo |
| Mục tiêu, phạm vi | Đề cương đã duyệt và thay đổi đã được xác nhận |
| Hình thức trình bày | Quy định và mẫu của nơi nhận |
| Nội dung slide, lời thuyết trình | Báo cáo đã chốt |
| Trải nghiệm, lý do lựa chọn, khảo sát thực tế | Biên bản hoặc lời xác nhận của tác giả |
| Nhận định có trích dẫn | Đoạn văn trong tài liệu gốc |

Số đếm (lớp, bảng, điểm cuối, ca kiểm thử): đếm trước rồi mới nhìn số trong báo cáo. Đếm chính thứ báo cáo gọi tên, bằng hai cách khác nhau; số tệp không phải số lớp, vì một tệp có thể chứa nhiều lớp. Hai cách ra hai số thì tìm phần tử lệch trước khi kết luận đúng hay sai.

Lời tác giả có giá trị với điều chỉ tác giả biết. Lời đó trái với mã nguồn, tệp kết quả hay quy định thì ghi là mâu thuẫn. Hai nguồn mâu thuẫn thì nêu cả hai và hỏi người dùng, không tự chọn rồi sửa các tài liệu theo.

## Có bằng chứng nào thì viết tới đó

| Bằng chứng có trong tay | Viết được |
|---|---|
| Ý tưởng, kế hoạch | Dự kiến, đề xuất |
| Bản thiết kế | Đã thiết kế |
| Mã nguồn | Đã xây dựng |
| Kiểm thử đạt | Đã kiểm thử trong các trường hợp đã nêu |
| Thử nghiệm mô phỏng | Đã mô phỏng, kèm cấu hình và quy mô |
| Dùng thật có ghi nhận | Đã triển khai thử ở nơi, thời gian, số người đã nêu |
| Khảo sát, đánh giá của người dùng | Người dùng đánh giá như thế nào, trong mẫu khảo sát đó |

Các dòng không thay thế nhau: có kết quả mô phỏng không có nghĩa là đã được người dùng đánh giá. Ví dụ:

| Vượt quá bằng chứng | Đúng với bằng chứng |
|---|---|
| Hệ thống phục vụ được 500 người dùng cùng lúc | Hệ thống được thử với 500 người dùng mô phỏng, chạy trên một máy tính xách tay |
| Hệ thống không có lỗi | Ba lượt thử tải không ghi nhận phản hồi HTTP 5xx |
| Dữ liệu cập nhật trong 2 giây (chỉ có ở bảng yêu cầu) | Mục tiêu là cập nhật dữ liệu trong 2 giây; tài liệu được cung cấp chưa có kết quả đo tương ứng |

## Được nhờ nhận xét thì chỉ nhận xét

Yêu cầu là phản biện, nhận xét, kiểm tra hay đối chiếu thì kết quả là danh sách phát hiện trong câu trả lời. Không sửa tài liệu, không chạy lại script dựng tài liệu, không commit, không điều khiển Word hay PowerPoint đang mở. Ảnh trang và chữ trích ra để đọc thì lưu ở thư mục tạm ngoài kho.

Khi người dùng nhờ sửa: làm theo mục “Tệp đã có: tránh ghi đè” của docx-layout, kể cả với tệp PowerPoint.
