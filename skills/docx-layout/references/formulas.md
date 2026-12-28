# Công thức trong tài liệu Word

Đọc khi báo cáo có công thức. Mã dựng sẵn: `ws.equation`, `ws.math` và các hàm `ws.frac`, `ws.sub`, `ws.sup`, `ws.root`, `ws.paren`, `ws.words` trong `scripts/word_style.py`.

## Yêu cầu nào thắng

1. Quy định hoặc mẫu của nơi nhận: bắt buộc, kể cả khi yêu cầu căn trái, đóng khung hay đánh số mọi công thức.
2. Thông số người dùng yêu cầu.
3. Mặc định của skill, ghi dưới đây. Skill không có văn bản nào quy định những điểm này nên không gọi chúng là quy định học thuật, và không yêu cầu sửa một công thức hợp lệ chỉ vì nó khác mặc định.

Mẫu và văn bản quy định khác nhau thì làm như bước 1 của Quy trình trong SKILL.md và báo điểm khác cho người dùng.

## Chọn cách trình bày theo loại

| Loại | Cách trình bày |
|---|---|
| Công thức ngắn trong câu | Để trong dòng, `ws.math(p, ...)` |
| Công thức chính | Dòng riêng, `ws.equation(doc, ...)` |
| Công thức dài | Nhiều dòng, ngắt ở dấu phép tính, thẳng nhau ở dấu “=” |
| Công thức được nhắc lại nhiều lần, hoặc nơi nhận yêu cầu số | Dòng riêng, có `number=` và `label=` |
| Phép tính ví dụ (“8 × 0,6 = 4,8”) | Chữ thường trong câu hoặc trên dòng riêng |
| Công thức nghiệp vụ bằng tên tiếng Việt | Giữ tên đại lượng, dùng `ws.words("Số ngày trễ")`; hoặc dùng biến kèm giải thích |
| Công thức trong bảng, hình, phụ lục | Theo bảng, hình đó; không tách ra dòng riêng |
| Mã nguồn có dấu “=” | `ws.code`, không phải công thức |

Không phải dòng nào có dấu “=” cũng là công thức. Phép gán trong mã, địa chỉ web, tham số cấu hình giữ nguyên.

## Mặc định của công thức trên dòng riêng

- Căn giữa khổ chữ, thụt trái, phải và dòng đầu đều bằng 0, không khung, không nền, không số.
- Là đối tượng công thức của Word (OMML), sửa được trong Word. Không dùng ảnh. Không dùng ký tự chỉ số Unicode (“s₁”) và không để mã LaTeX trong bản giao.
- Chữ biến dùng font toán của Word (Cambria Math), cỡ theo đoạn. Không ép Times New Roman lên cả công thức. `ws.words` dùng font chữ của bài vì đó là chữ, không phải biến.
- Khoảng cách đoạn theo bộ định dạng. Mẫu để giãn dòng cố định theo pt thì riêng đoạn công thức chuyển sang dòng đơn, để phân số không bị che.
- Thêm công thức vào giữa tài liệu có sẵn: `ws.equation(doc, ..., after=cau_dan)`, với `cau_dan` là đoạn đứng ngay trước chỗ chèn. Không có `after` thì công thức nằm ở cuối tài liệu; đừng dựng ở đó rồi dời đi, vì đoạn cuối đã bị sửa theo.
- Câu dẫn ngay trước được giữ cùng trang với công thức, dù kết bằng dấu hai chấm hay dấu chấm. Không giữ công thức với đoạn sau: nhiều công thức nối nhau sẽ dồn cả chuỗi sang trang mới. Đoạn giải thích phải đi liền thì tự đặt `p.paragraph_format.keep_with_next = True`.
- `box=True` chỉ khi nơi nhận hay người dùng yêu cầu khung. `align="left"` khi mẫu yêu cầu căn trái.

```python
s, r = (lambda i: ws.sub("s", i)), (lambda i: ws.sub("r", i))
ws.paragraph(doc, "Điểm quy đổi được nội suy giữa hai mốc:")
ws.equation(doc, ["s = ", s("1"), " + ", ws.frac(["(r - ", r("1"), ")(", s("2"), " - ", s("1"), ")"], [r("2"), " - ", r("1")])],
            number="2.1", label="noi_suy")
p = ws.paragraph(doc, "Trong đó ")
ws.math(p, r("1"))
p.add_run(" là mốc dưới. Công thức này cần hai mốc khác nhau.")
ws.paragraph(doc, "Theo công thức ({ref:noi_suy}), ...")
```

Dấu “-” trong chuỗi thành dấu trừ toán học. Dấu cách quanh phép tính bị bỏ vì Word tự chừa khoảng. Chuỗi có lệnh LaTeX hay “^” bị từ chối. Cấu trúc không có hàm riêng (tổng, tích phân, ma trận) thì truyền thẳng phần tử OMML dựng bằng `parse_xml` vào danh sách; skill không có bộ đọc LaTeX.

## Giữ nguyên ý nghĩa

Chuyển một công thức gõ bằng chữ sang `ws.equation` là việc dễ làm sai nghĩa. Trước và sau khi chuyển, so từng mục: thứ tự phép tính, ngoặc, tử số và mẫu số, chỉ số trên và dưới, dấu âm, dấu so sánh, tên biến, đơn vị, giá trị, điều kiện, nguồn. `check_docx.math_text(omath)` đọc công thức đã dựng thành một dòng để so.

- `(a + b) / c` là `ws.frac("a + b", "c")`. `a + b / c` là `["a + ", ws.frac("b", "c")]`. Bản gốc không có ngoặc thì không tự thêm.
- SHA256, HTTP2, khổ A4, tên cột `x1`, mã sản phẩm không phải chỉ số dưới.
- Chưa rõ một ký hiệu là chỉ số hay tên, dấu “*” là phép nhân hay ký hiệu, thì giữ nguyên và hỏi tác giả.
- Không đặt thêm biến, không đổi tên biến của tác giả, không thêm giả định.
- Công thức đã có trong tài liệu của người dùng thì không tự chuyển đổi khi họ không yêu cầu.

## Công thức dài

Mỗi dòng là một tham số: `ws.equation(doc, ["C = ", ...], ["+ ", ...], ["+ ", ...])`. Ngắt trước dấu cộng, trừ hoặc theo nhóm có nghĩa; dòng sau mở đầu bằng dấu đó. Các dòng nằm trong một đối tượng nên không tách trang. Công thức một dòng dài thì Word tự ngắt ở dấu phép tính. Phân số thì Word không ngắt: tử số quá dài phải tách thành đại lượng riêng và giải thích. Không thu nhỏ công thức, không đổi lề trang.

## Đánh số và tham chiếu

Đánh số khi nơi nhận yêu cầu hoặc khi bài nhắc lại công thức. Tài liệu đánh theo chương thì viết `number="2.1"`, không theo chương thì `number="3"`. Số là trường `STYLEREF` và `SEQ Công_thức`, bộ đếm riêng, không ảnh hưởng số bảng, hình hay tài liệu. Chèn, xóa, dời công thức rồi cập nhật trường trong Word thì số và mọi tham chiếu đổi theo (đã thử trên Word 16 ngày 26/12/2026).

Công thức có số nằm trong một bảng ba cột không viền: cột trái trống rộng bằng cột số, nên công thức vẫn ở giữa khổ chữ còn số sát lề phải. `check_docx` nhận ra bảng này là bảng dàn trang: không đòi chú thích, tiêu đề cột, và nó không vào danh mục bảng. Skill không dùng mảng công thức “#(2.1)” của Word: khi Word lưu tệp, mã trường nằm trong công thức thành chữ thường của công thức, nên các công cụ đọc trường không còn thấy số tự động.

## Giải thích ký hiệu, nguồn

Giải thích ngay sau công thức những ký hiệu người đọc chưa gặp, kèm đơn vị, điều kiện và ngoại lệ. Công thức lấy từ tài liệu khác thì dẫn nguồn ở câu dẫn. Công thức do tác giả tự đặt thì viết là của tác giả, không gán cho một nguồn ngoài. Thiếu số hay thiếu nguồn chưa phải là lỗi. Kiểm công thức có đúng, có khớp mã nguồn và kết quả hay không là việc của skill academic-thesis (`consistency.md`, `sources.md`).

## Máy quét báo gì (F14)

Máy quét của skill in mọi thứ thành “chỗ cần xem lại”, không tự sửa. Mức dưới đây để người đọc cảnh báo biết phải làm gì.

| Cảnh báo | Mức |
|---|---|
| Còn mã LaTeX thô | Lỗi |
| Hai công thức cùng số, trường tham chiếu mất đích (F10) | Lỗi |
| Công thức khác mẫu về căn lề hay khung (khi chạy `--template`) | Lỗi, trừ khi văn bản quy định hay người dùng yêu cầu khác mẫu: theo yêu cầu đó và báo chỗ lệch |
| Phần không ngắt được rộng hơn chỗ chứa; trên PDF, công thức qua lề quá 3 pt | Lỗi |
| Công thức căn giữa mà lệch quá 0,2 cm do thụt hay độ rộng cột | Nên sửa |
| Số không sát lề phải, số gõ cùng đoạn với công thức | Nên sửa |
| Giãn dòng cố định với công thức có phân số, căn | Nên sửa, xem PDF |
| Dòng chỉ có một dấu phép tính | Nên sửa |
| Nhắc “công thức (3.7)” mà không công thức nào mang số đó | Xem lại: có thể là số của tài liệu khác |
| “Xem lại: dòng này giống công thức gõ bằng chữ thường” | Xem lại: có thể là mã |

Ngưỡng 0,2 cm và 3 pt là lựa chọn của skill. Máy không báo công thức trong dòng, công thức không khung, không số, căn trái, nằm trong bảng, phép tính ví dụ ngắn, mã nguồn và địa chỉ web.

Máy chỉ so với công thức Word đứng riêng trên dòng của mẫu. Mẫu không có công thức như vậy, hoặc để công thức bằng ảnh, MathType, thì máy không báo gì và phải xem mẫu bằng mắt. Mẫu có nhiều cách trình bày thì giống một trong các cách đó là đạt.

Máy không biết công thức đúng hay sai về toán, ký hiệu đã được giải thích chưa, câu dẫn có hợp không. Bề rộng tính từ XML chỉ là cận dưới: máy không báo chưa có nghĩa là vừa. Phải cập nhật trường, xuất PDF, chạy `check_docx.py --pdf bao-cao.pdf bao-cao.docx` rồi xem từng công thức: phân số có bị che, các dòng có chạm nhau, trang trước có trống không. Công thức chèn bằng ảnh hay MathType thì máy chỉ nhận ra số đi kèm.
