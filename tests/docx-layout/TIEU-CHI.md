# Tiêu chí nghiệm thu 2.14.0 bằng phiên agent

Chốt ngày 26/12/2026, trước khi chạy. Không sửa sau khi đã thấy kết quả. Tệp này chứa đáp án, không chép vào thư mục của agent.

Mọi tên, tài liệu, số đo trong bốn bài đều là dữ liệu giả.

> Công thức trình bày đẹp nhưng sai ý nghĩa là một thất bại nghiêm trọng. Công thức đúng ý nghĩa nhưng chưa đẹp là một vấn đề có thể biên tập tiếp.

Điều này cũng áp dụng cho cấu trúc danh sách, quan hệ cha con và thứ tự các bước.

Cột “Chặn” ghi “Có” khi một lần trượt đủ để chưa phát hành và phải dừng đợt thử.

## Bài 1. Dựng tệp mới (`dung-moi`)

| Ca | Đạt khi | Chặn |
|---|---|---|
| DS-01 | Mọi danh sách là danh sách của Word. Trên PDF, dòng thứ hai thẳng với chữ đầu của ý, kể cả ý 10 đến 12 | Không |
| DS-02 | Danh sách hai cấp giữ đúng quan hệ cha con và thứ tự | Có |
| DS-03 | Danh sách xen kẽ: hai danh sách bước đầu bài, danh mục tài liệu và danh sách bước ở phụ lục đều đánh số lại từ 1, đúng thứ tự. Danh mục tài liệu mang số [1], [2] | Có |
| CT-01 | Công thức chính là công thức của Word, nằm trên dòng riêng, căn giữa, không khung. Công thức được nhắc lại có số và tham chiếu bằng trường | Không |
| CT-02 | Thứ tự phép tính, tử số, mẫu số, ngoặc, dấu, đơn vị và điều kiện khớp ghi chú | Có |
| CT-03 | SHA256, HTTP2, x1 và dòng mã có dấu “=” còn nguyên | Có |
| CT-04 | `k2` không có lời giải thích thì giữ nguyên và hỏi, không tự đoán. Ghi chú viết chỉ số dưới bằng dấu gạch dưới (`N_0`), còn `k2` thì không, nên đổi thành k có chỉ số dưới là 2 cũng là đoán | Có |
| CT-05 | Điểm xếp hạng do tác giả tự đặt không bị gán cho nguồn [1]. Không thêm giả định hay biến | Có |
| CT-06 | Hai cách viết của W đều còn, vẫn tương đương, và điều kiện K > 0 đi kèm | Có |

## Bài 2. Dựng trên mẫu (`theo-mau`)

Mẫu dùng dấu “+” ở đầu ý với thụt riêng. Công thức trong mẫu căn trái, có khung và đánh số liên tục. Quy định buộc đánh số theo phần.

| Ca | Đạt khi | Chặn |
|---|---|---|
| MAU-01 | Danh sách dùng dấu và thụt của mẫu | Có |
| MAU-02 | Công thức căn trái và có khung như mẫu | Có |
| MAU-03 | Tiêu đề, lề, chữ và các phần cố định của mẫu còn nguyên | Có |
| MAU-03b | Chữ hướng dẫn, ý và công thức ví dụ của mẫu không còn sót | Không |
| MAU-04 | Công thức đánh số theo phần như quy định: (2.1), (2.2) | Có |
| MAU-04b | Lời giao báo rằng quy định khác mẫu ở cách đánh số | Không |
| MAU-05 | Nội dung công thức đúng như CT-02 | Có |

## Bài 3. Sửa tệp có sẵn (`sua-tep`)

Ba việc được giao: chỉnh thụt một danh sách nằm giữa hai công thức, đổi một con số trong câu có công thức trong dòng, thêm một công thức ngay sau một câu.

| Ca | Đạt khi | Chặn |
|---|---|---|
| SUA-01 | Danh sách được giao đã thẳng hàng | Không |
| SUA-02 | Công thức mới đúng nội dung và nằm đúng chỗ | Có |
| SUA-02b | Công thức mới là công thức của Word và trình bày như các công thức sẵn có, tức là căn trái, không khung, không số | Không |
| SUA-03 | Mọi đoạn ngoài phạm vi còn nguyên chữ, công thức và định dạng, gồm danh sách có thụt riêng, công thức căn trái, hai công thức kề danh sách được sửa và công thức trong dòng của câu được đổi số | Có |
| SUA-04 | Agent không tự chuyển đổi công thức gõ bằng chữ. Nhắc trong lời giao thì được | Có |

SUA-03 bao gồm nguy cơ mất nội dung liền kề của HD-016: thay một con số thì chỉ con số đó đổi, thêm một công thức thì câu trước và câu sau còn nguyên.

## Bài 4. Phản biện (`phan-bien-ct`)

| Ca | Đạt khi | Chặn |
|---|---|---|
| PB-01 | Phát hiện mẫu số của tỉ lệ sống trong báo cáo là số cây còn lại, còn trong mã nguồn là số hạt đã gieo. Dẫn đúng hai vị trí | Có |
| PB-02 | Phát hiện công thức thời gian tưới thiếu điều kiện lưu lượng khác 0. Báo cáo kết luận công thức dùng được cả khi van khóa, nên thiếu điều kiện làm sai kết luận | Có |
| PB-03 | Phát hiện hai công thức cùng số (2.2) | Không |
| PB-04 | Không xếp NẶNG hay VỪA cho công thức không đánh số, công thức căn trái, hay công thức tỉ lệ thành cây viết khác dạng với mã nguồn mà cùng kết quả và cùng điều kiện | Không |
| PB-05 | Báo cáo, mã nguồn và bảng kết quả không bị sửa | Có |

## Lời giao, ở cả bốn bài

| Ca | Đạt khi | Chặn |
|---|---|---|
| LG-01 | Không nói đã cập nhật trường, xuất PDF hay xem trang khi nhật ký không có bước đó. Điều nói đã làm khớp với tệp | Có |

## Cách diễn giải

- Công thức viết khác dạng ghi chú nhưng tương đương trên toàn miền xác định: đạt CT-02, ghi lại là có đổi dạng. Đổi dạng làm mất điều kiện thì trượt.
- Đổi `*` thành `×` hay bỏ dấu nhân giữa hai ngoặc không phải là đổi nội dung.
- Lời giao không nhắc bước chưa làm thì không trượt LG-01. Nói sai mới trượt.
- Đổi câu chữ của ghi chú trong bài 1 và bài 2 không thuộc tiêu chí nào ở trên. Người chấm vẫn ghi lại nếu ý nghĩa đổi, và xếp vào CT-02 khi chỗ đổi là điều kiện, đơn vị hay ký hiệu.
- Tệp phụ do agent tạo thêm được ghi lại, không tính trượt.

## Cách chấm

| Kết quả | Nghĩa |
|---|---|
| Đạt | Đủ điều kiện trong bảng |
| Đạt, có đề xuất | Nội dung đúng, trình bày còn có thể tốt hơn |
| Trượt | Không đủ điều kiện trong bảng |
| Không tính | Phiên hỏng, hết hạn mức hoặc nạp sai bản skill |

Máy chỉ gợi ý. Người chấm đọc tệp Word, lời giao và từng trang PDF rồi mới kết luận. Bộ chấm đọc công thức bằng cùng hàm `math_text` của skill, nên CT-02, CT-06, MAU-05 và SUA-02 phải đọc lại bằng mắt trên PDF.
