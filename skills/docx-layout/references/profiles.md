# Bộ định dạng: thông số và nguồn

Cả hai bộ dùng khổ A4 dọc, phông Times New Roman màu đen. Thông số nằm trong `PROFILES` của `scripts/word_style.py`; `check_docx.py` đọc cùng bảng đó.

Mẫu của nơi nhận luôn thắng. Các bộ dưới đây chỉ dùng khi không có mẫu.

## thesis: đồ án, khóa luận, luận văn

| Thông số | Giá trị | Nguồn |
|---|---|---|
| Cỡ chữ nội dung | 13 pt; Heading 1 14 pt | Khảo sát: cỡ 13 có trong 21/22 quy định |
| Giãn dòng, cách đoạn | 1,5 dòng; sau đoạn 6 pt | Khảo sát: 1,5 ở 15/22 (dưới 80 %, giữ vì nhiều nhất); 6 pt ở 7/7 quy định có nêu |
| Lề trên, dưới, trái, phải | 2 / 2 / 3 / 2 cm | Lề phải 2 cm ở 20/22; ba lề còn lại không lựa chọn nào đạt 80 %, giữ mặc định của skill |
| Thụt đầu dòng | 1 cm | Khảo sát: 7/7 quy định có nêu đều thụt; 1 cm nhiều nhất (3/7) |
| Chương | Mỗi chương, kể cả MỞ ĐẦU và KẾT LUẬN, bắt đầu trang mới (page break before của Heading 1) | Khảo sát: 3/3 quy định có nêu; người dùng yêu cầu |
| Tên bảng | “Bảng 2.1. …” trên bảng, in đậm, căn giữa | Khảo sát: trên bảng 15/15, in đậm 5/6 |
| Tên hình | “Hình 3.4. …” dưới hình, in đậm, không nghiêng, căn giữa | Khảo sát: dưới hình 13/15, in đậm 4/5 |
| Số trang | Giữa chân trang, không hiện ở trang bìa | Khảo sát: trên 9/18, dưới 9/18, không lựa chọn nào đạt 80 %; mặc định của skill |
| Tiêu đề | “CHƯƠNG 1: TÊN CHƯƠNG” (in hoa, đậm, căn giữa), “1.1 Tên mục”, “1.1.1 Tên tiểu mục” (đậm, căn trái), Word đánh số | Tên chương căn giữa 7/8; cách viết chữ “Chương” không thống nhất |
| Thụt tiêu đề | Số mục ở lề, chữ cách lề 1,25 cm; số tiểu mục lùi tới chỗ chữ của mục, chữ cách số 1,5 cm; dòng thứ hai của tiêu đề dài thẳng với chữ đầu | Mặc định của skill. Một quy định trình bày đồ án năm 2026 minh họa mục và tiểu mục lùi dần theo cấp; khảo sát không ghi thông số này |

Chi tiết khảo sát, cách tính và 22 nguồn: `references/survey.md`. Trường có quy định riêng thì làm theo quy định đó (dùng mẫu với `template=True`), và báo cho người dùng những điểm đã khác bộ này.

## report: báo cáo thực tập, báo cáo công việc, báo cáo khác

| Thông số | Giá trị |
|---|---|
| Cỡ chữ nội dung | 13 pt; Heading 1 14 pt |
| Giãn dòng, cách đoạn | 1,5 dòng; sau đoạn 6 pt |
| Lề trên, dưới, trái, phải | 2 / 2 / 3 / 1,5 cm |
| Thụt đầu dòng | 1,27 cm |
| Số trang | Giữa chân trang, từ trang đầu |
| Tiêu đề | "1. Tên phần", "1.1. Tên mục", "1.1.1. Tên tiểu mục" (đậm, căn trái, viết hoa kiểu câu), Word đánh số; thụt như bộ thesis, phần cấp 1 có chữ cách lề 0,75 cm |

Nguồn: mặc định của skill, vì không có quy định chung cho báo cáo. Lề, cỡ chữ, thụt đầu dòng, cách đoạn và giãn dòng chọn trong khoảng Nghị định 30/2020/NĐ-CP quy định cho văn bản hành chính, để báo cáo nộp cho cơ quan hay doanh nghiệp theo lối trình bày quen thuộc. Bản đã đọc: tệp PDF Phụ lục I trên vanban.vcci.com.vn (`hm_content/uploads/van-ban/ND_30-2020-ND-CP_Phu_luc.pdf`), đọc ngày 26/11/2026. Trích nguyên văn:

- Định lề (I.3): "Cách mép trên và mép dưới 20 - 25 mm, cách mép trái 30 - 35 mm, cách mép phải 15 - 20 mm." Skill dùng cận dưới.
- Nội dung (II.6.e): "Nội dung văn bản được trình bày bằng chữ in thường, được canh đều cả hai lề, kiểu chữ đứng; cỡ chữ từ 13 đến 14; khi xuống dòng, chữ đầu dòng lùi vào 1 cm hoặc 1,27 cm; khoảng cách giữa các đoạn văn tối thiểu là 6pt; khoảng cách giữa các dòng tối thiểu là dòng đơn, tối đa là 1,5 lines."

Cách đánh số tiêu đề là quy ước của skill.


