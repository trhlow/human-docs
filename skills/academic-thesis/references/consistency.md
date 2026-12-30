# Đối chiếu các sản phẩm của đồ án

Báo cáo đúng lúc viết có thể thành sai sau khi phần mềm đổi. Slide và video hay lỗi thời nhất vì làm một lần rồi để đó.

## Cách làm

1. Liệt kê sản phẩm đang có, mỗi thứ ghi phiên bản hoặc ngày sửa: đề cương, đặc tả, báo cáo Word và PDF, mã nguồn (commit), migration, tệp kết quả kiểm thử, slide, ghi chú người nói, video, README và hướng dẫn cài đặt. Sản phẩm cũ hơn lần đổi mã gần nhất thì kiểm trước.
2. Lập bảng, mỗi hàng một thông tin, mỗi cột một sản phẩm. Cột “Chuẩn” lấy theo bảng “Nguồn chuẩn cho từng loại thông tin” trong SKILL.md.

   | Thông tin | Chuẩn | Báo cáo | Slide | Video | README | Kết luận |
   |---|---|---|---|---|---|---|
   | Số bảng dữ liệu | 14 (migration) | 14 (tr. 32) | 12 (slide 9) | không nhắc | 14 | Slide lệch |

3. Các nhóm cần đưa vào bảng: tên đề tài, tên hệ thống và logo; phạm vi; vai trò và quyền; số chức năng; số bảng dữ liệu; phiên bản công nghệ; công thức, quy tắc nghiệp vụ; kết quả đo; mốc thời gian; hạn chế; kết luận.
   Bảng này bắt số và tên lệch. Mức hoàn thành, đối tượng đo, phạm vi khẳng định, câu hỏi bỏ ngỏ và cơ chế được mô tả khác nhau giữa các chương thì soát theo R3 của HW.
4. Lần ngược từng mục tiêu của đề cương: yêu cầu → chỗ thiết kế → mã → kiểm thử → trang báo cáo. Mắt xích nào trống thì báo. Mục tiêu bỏ hay đổi so với đề cương thì hỏi đã được giảng viên đồng ý chưa.
5. Công thức: đặt công thức trong báo cáo cạnh biểu thức trong mã và một ví dụ tính tay. So thứ tự phép tính, mẫu số, điều kiện áp dụng (mẫu số khác 0, khoảng giá trị), đơn vị, cách làm tròn, rồi so kết quả với số trong bảng. Viết khác dạng mà ra cùng kết quả thì không phải chỗ lệch. Nguồn của công thức kiểm theo `sources.md`; cách trình bày thuộc F14 của docx-layout.
6. Video: xem các khung hình chính, so giao diện và con số với bản hiện tại. Không xem được video thì ghi là chưa kiểm.

Mỗi chỗ lệch ghi theo dạng phát hiện ở `review.md`. Chuẩn chưa rõ thì hỏi, không sửa hàng loạt theo một nguồn chưa xác minh.

## Trước khi nộp

- PDF được xuất từ đúng bản Word cuối; tên tệp, định dạng, số bản theo yêu cầu của nơi nhận.
- Mật khẩu, khóa, tên người, số điện thoại, đường dẫn máy riêng không có trong báo cáo, ảnh, slide, ghi chú người nói, video, thuộc tính tệp và cả lịch sử Git nếu nộp kho mã.
- Chép mã nguồn sang thư mục sạch rồi làm theo README: chạy được không.
- Mã nộp có commit hoặc tag ghi lại, trùng với bản mà báo cáo mô tả.
- Có bản sao lưu ngoài máy đang dùng.

Gắn tag, đẩy kho hay gửi tệp đi thì chờ người dùng đồng ý.
