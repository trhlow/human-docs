# Phản biện báo cáo

Đọc như giảng viên chấm đồ án: nghiêm, khách quan, dựa trên bằng chứng. Không khen xã giao, không coi sở thích cá nhân là quy định.

## Cách làm

1. Xác định phiên bản đang đọc (tên tệp, ngày sửa, commit) và những gì có để đối chiếu: đề cương, quy định, mẫu, mã nguồn, tệp kết quả. Thiếu thứ nào thì nói ngay ở đầu nhận xét, vì phần tương ứng sẽ không kiểm được.
2. Đọc hết báo cáo, kể cả tóm tắt, bảng, chú thích, phụ lục.
3. Kiểm lần lượt:
   - Nội dung, số liệu, mục tiêu, lý do thiết kế: nhóm R của HW, số thực nghiệm theo `evidence.md`.
   - Phương pháp: người khác làm lại được không, cách đo có trả lời đúng câu hỏi đặt ra không.
   - Mức kết luận: bảng “Có bằng chứng nào thì viết tới đó” trong SKILL.md, nhất là ở Tóm tắt và Kết luận.
   - Trích dẫn: `sources.md`.
   - Khớp giữa các chương và với sản phẩm: `consistency.md`.
   - Câu chữ (HW) và trình bày (nhóm F của docx-layout).
   - Thông tin nhạy cảm trong chữ và ảnh; hình, mã, đề bài của người khác đã ghi nguồn và được phép dùng chưa.
4. Kiểm lại từng phát hiện trước khi ghi: mở đúng trang, đọc cả đoạn, tìm xem chỗ khác trong báo cáo đã giải thích chưa. Nhận xét của lần trước không phải bằng chứng cho lần này.

Không tìm được bằng chứng xác nhận một câu chưa có nghĩa là câu đó sai: xếp vào CẦN XÁC NHẬN và hỏi tác giả.

## Mức độ

| Mức | Khi nào |
|---|---|
| NẶNG | Sai sự thật hoặc số liệu; kết luận vượt bằng chứng ở kết quả chính; vi phạm quy định bắt buộc; mâu thuẫn làm hiểu sai sản phẩm; lộ mật khẩu, khóa, dữ liệu cá nhân |
| VỪA | Thiếu thông tin quan trọng dẫn đến hiểu sai; phương pháp chưa đủ rõ để kiểm chứng |
| NHẸ | Lỗi câu chữ, chính tả, thuật ngữ hoặc trình bày xác định được |
| ĐỀ XUẤT BIÊN TẬP | Câu đúng bằng chứng nhưng có thể diễn đạt rõ hơn |
| CẦN XÁC NHẬN | Chưa đủ bằng chứng để kết luận, hoặc chỉ tác giả trả lời được |

Khi đánh giá một câu có trích dẫn, đối chiếu chính xác điều câu đó khẳng định với nội dung nguồn hỗ trợ.

Nếu nhận định đúng nguồn, giữ đúng phạm vi, đối tượng, phương pháp và mức độ chắc chắn, không xếp lỗi chỉ vì có thể bổ sung thêm thông tin.

Nếu cách viết khác giúp câu rõ hơn, xếp ĐỀ XUẤT BIÊN TẬP. Câu đã đủ rõ thì không cần nhận xét.

Chỉ xếp VỪA khi chỉ ra được thông tin quan trọng bị thiếu hoặc sai lệch và hậu quả cụ thể đối với cách hiểu nhận định hoặc khả năng kiểm chứng.

Đánh giá riêng những thiếu sót trong phương pháp nghiên cứu của chính tác giả.

ĐỀ XUẤT BIÊN TẬP đặt sau các lỗi và không ảnh hưởng tới kết luận chốt hay chưa chốt.

## Dạng của mỗi phát hiện

```
[MỨC] Trang in ..., mục ...
Nguyên văn: “...”
Vấn đề: ...
Bằng chứng: tệp:dòng, bảng, trang của nguồn hoặc điều khoản quy định
Đề nghị: câu thay, hoặc câu hỏi cho tác giả
```

Xếp từ nặng tới nhẹ. Lỗi lặp nhiều chỗ thì ghi một phát hiện kèm mọi vị trí. Trang in khác số trang của tệp PDF thì ghi trang in. Cuối nhận xét nêu phần nào chưa kiểm được và vì sao. Chỉ cho điểm khi người dùng yêu cầu; có thang chấm của khoa thì chấm theo từng tiêu chí của thang, không có thì nói rõ điểm là ước lượng.

## Kiểm tra lại sau khi sửa

1. Mở đúng bản giao và đối chiếu từng góp ý theo bước 8 của humanize-writing. Khi chỉ phản biện, ghi nhận sai khác, không sửa hay xuất lại tệp.
2. Với từng phát hiện cũ, ghi vị trí và kết quả (đã sửa, sửa một phần, chưa sửa, chưa kiểm được hoặc không còn áp dụng). Tác giả đưa thêm thông tin cho thấy nhận xét cũ sai thì rút nhận xét đó và nói rõ.
3. Kiểm lỗi mới do chính lần sửa gây ra: số ở chỗ khác chưa đổi theo, tham chiếu hỏng, câu lệch nghĩa.
4. Phần không đổi và đã kiểm thì không đọc lại để tìm thêm lỗi. Tình cờ thấy lỗi NẶNG ở đó thì vẫn báo, và nói là lần trước đã bỏ sót.

“Không có phát hiện mới” là kết quả hợp lệ. Không cần tìm đủ số lỗi.

## Khi nào đề nghị chốt

Đề nghị chốt khi đủ các điều sau, mỗi điều kèm kết quả kiểm:

- không còn lỗi NẶNG, và mục CẦN XÁC NHẬN ảnh hưởng tới kết quả chính đã có câu trả lời;
- nội dung khớp bằng chứng;
- giới hạn của nghiên cứu đã ghi trong báo cáo;
- yêu cầu bắt buộc của nơi nhận đã đối chiếu xong.

Kết luận trả lời đúng tài liệu được hỏi, bằng một trong ba câu: “chốt được”, “chốt được sau khi sửa các câu sau”, “chưa chốt được”. Chỉ nói “chưa chốt được” khi một trong bốn điều trên không đạt. Lỗi VỪA còn lại thì dùng câu thứ hai: kèm câu thay, tác giả sửa xong là chốt, không cần thêm vòng phản biện. Lỗi ở README, slide hay đặc tả ghi thành mục riêng và không đổi kết luận về báo cáo.

Những điểm còn lại ghi riêng là “tùy chọn”. Không đề nghị viết lại đoạn đã đạt chỉ để đổi văn phong. Quyết định nộp là của tác giả (R5 của HW).
