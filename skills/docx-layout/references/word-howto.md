# Trình bày Word bằng python-docx: cách làm và các bẫy

Mã dựng sẵn: `scripts/word_style.py` (`setup`, `table`, `picture`, `bullets`, `steps`, `code`, `metadata`, `smart_quotes`). Máy quét: `scripts/check_docx.py`.
Có mẫu của nơi nhận thì dựng trên mẫu đó (`setup(doc, bộ, template=True)`): chỉ dùng và sửa style của mẫu, không thay bằng style mới.

## Style

- Style Heading của Word lấy font và màu từ theme (`asciiTheme`, `themeColor`): phải xóa các thuộc tính theme, chỉ đặt tên font thì chưa đủ. `word_style._black_font` làm việc này.
- Đánh số chương, mục bằng danh sách đa cấp gắn vào Heading 1–3 (`lvlText` ví dụ "CHƯƠNG %1:", "%1.%2", "%1.%2.%3"), không gõ số tay. Tiêu đề không số (MỞ ĐẦU, KẾT LUẬN, TÀI LIỆU THAM KHẢO) dùng style riêng có `outlineLvl` 0 để vẫn vào mục lục; mục con của chúng dùng style riêng có `outlineLvl` 1 và `numId` 0, không dùng Heading 2 có số.
- Chương sang trang mới bằng `page_break_before` của style Heading 1, không chèn ngắt trang tay: ngắt tay đứng ngay trước một đoạn đã có page break before sẽ sinh ra một trang trắng.
- Kiểu Hyperlink mặc định màu xanh: đổi sang đen. Mẫu có sẵn đôi khi còn run màu (đỏ, xanh) không thấy được vì không có chữ: quét toàn bộ `w:color` trong thân bài và chân trang.
- Style dựa trên Normal thừa hưởng thụt đầu dòng của Normal. Khi Normal thụt 1,27 cm (bộ `report`) thì tiêu đề, chú thích, ô bảng phải đặt thụt 0 rõ ràng (`_paragraph_format` làm việc này).
- Phần tử trong `w:pPr` và `w:tblPr` phải đúng thứ tự của đặc tả OOXML, nếu không Word có thể báo tệp hỏng: chèn bằng `word_style._insert`, không `append`.

## Trường: chú thích, trích dẫn, tham chiếu chéo

Đã thử trên Word 16 (Microsoft 365) ngày 22/12/2026: dựng tệp bằng `word_style`, cập nhật trường, chèn và xóa bảng, nguồn, xuất PDF.

- Chú thích: `Bảng { STYLEREF 1 \s }.{ SEQ Bảng \* ARABIC \s 1 }. Tên`. STYLEREF lấy số của Heading 1 gần nhất (với “CHƯƠNG %1:” vẫn ra “1”), SEQ đánh lại từ 1 ở mỗi Heading 1. Chèn một chú thích lên trước rồi cập nhật thì chú thích cũ thành 1.2.
- Danh mục tài liệu là danh sách đánh số “[%1]”. Trích dẫn là `{ REF TLTK_khóa \r \h }`: `\r` lấy số của đoạn chứa dấu trang, kể cả dấu ngoặc (“[2]”), `\h` làm trường bấm được; bản PDF xuất từ Word giữ liên kết nội bộ.
- Dấu trang bắt đầu ở đầu đoạn thì chữ gõ thêm ở đó bị kéo vào dấu trang: gõ một nguồn mới ở đầu mục [1] rồi Enter làm trích dẫn của mục cũ vẫn ra [1]. Vì vậy dấu trang của nguồn là dấu trang rỗng ở cuối mục, còn dấu trang của chú thích chỉ bao phần số “1.1”; người viết gõ chữ “Bảng” trước `{ref:...}`.
- Khóa trích dẫn thành tên dấu trang (`TLTK_khóa`): Word chỉ nhận chữ không dấu, số, `_`, tối đa 40 ký tự, và mỗi tên một chỗ.
- Python-docx không tính trường: `word_style` ghi sẵn chữ hiện (số đúng tại lúc dựng) để tệp đọc được trước lần cập nhật đầu. Máy quét đọc chữ hiện này.

## Dựng trên mẫu của trường

- Mẫu có thể để style Normal với font cũ (.VnTime, 14 pt, căn trái) còn đoạn mẫu thì đặt trực tiếp Times New Roman, căn đều, thụt 1,27 cm. Đoạn mới thêm bằng `add_paragraph` lấy style Normal nên sai font. `setup(template=True)` gọi `template_body`: chép định dạng của kiểu đoạn thân bài gặp nhiều nhất vào Normal. `check_docx --template` chuẩn hóa mẫu theo cùng cách trước khi so, và so style theo những gì nhìn thấy (font, cỡ, căn lề, thụt, khoảng cách), không theo XML.
- Thụt của style thắng thụt của mức đánh số gắn với style đó, và style tiêu đề thừa hưởng từ Normal. Đổi thụt của Normal thì tiêu đề lệch theo: `template_body` ghi thụt của mức số vào style tiêu đề, ghi giá trị cũ vào các style con khác.

## Danh sách

- Ký hiệu: "-" (U+002D) font Times New Roman, hoặc "•". Gạch "–" (U+2013) rộng 0,5 em, gấp rưỡi gạch thường, nhìn như gạch dài.
- Thụt: ký hiệu ở vị trí thụt đầu dòng của đoạn văn (Normal thụt 1,27 cm thì `w:left` 1077, `w:hanging` 357), chữ cách ký hiệu 0,63 cm. Danh sách đánh số từ 10 ý trở lên cộng thêm bề rộng một chữ số (0,23 cm ở cỡ 13) cho mỗi chữ số tăng thêm, để khoảng hở sau số vẫn như cũ. Các số này là mặc định của skill, không phải quy định; mẫu của nơi nhận ghi khác thì theo mẫu. Thụt đặt cả trên từng đoạn để không phụ thuộc thứ tự ưu tiên giữa style và numbering.
- Danh sách nhiều cấp: ký hiệu của cấp dưới đứng ở chỗ chữ của cấp trên. `steps` dùng 1. rồi a) rồi "-"; `bullets` luân phiên "-" và "•".
- Danh sách đánh số (`steps`) tạo một `w:num` mới có `startOverride` mỗi lần gọi, để mỗi danh sách bắt đầu lại từ 1. Đến bản 2.13.0, gọi `steps` trước `references` làm danh mục tài liệu đánh số tiếp “3.” thay cho “[1]”: hai hàm dùng chung một `numId`. Tệp dựng bằng bản cũ mà có cả hai thì xem lại số của danh mục.
- Thứ tự Word lấy thụt, đo trên Word 16 ngày 26/12/2026. Thụt trái và thụt dòng đầu xét riêng từng số: thụt trên đoạn đứng đầu; đoạn tự mang `numPr` thì kế đó là mức đánh số rồi mới tới style; `numPr` nằm ở style thì thụt của chính style đó và style con thắng mức đánh số, còn mức đánh số thắng các style cha. Một `w:ind` có cả `firstLine` và `hanging` thì Word dùng `hanging`. Vì vậy đoạn không có `w:hanging` trực tiếp vẫn có thể đúng.
- `check_docx.py` tính vị trí chữ dòng đầu và dòng sau theo thứ tự trên, báo khi lệch quá 0,2 cm (ngưỡng của skill), kể cả với ý hiện chỉ có một dòng. Đây là vị trí tính từ XML. Vị trí thật nằm trong PDF: `check_docx.py --pdf bao-cao.pdf bao-cao.docx` so hoành độ chữ đầu các dòng của từng ý, và ghi số ý đã đối chiếu được. Ý có công thức hay chỉ số trên thì máy có thể không ghép được, phải xem bằng mắt.
- Danh sách theo mẫu: chạy với `--template`, danh sách có cùng ký hiệu và cùng thụt với danh sách trong mẫu thì không bị báo, kể cả khi mẫu để dòng sau về sát lề.
- Mẫu có sẵn có thể đã có style danh sách gắn với numbering của mẫu. Thêm một style cùng `styleId` thì Word vẫn dùng style của mẫu: sửa `lvlText` của numbering mà style của mẫu trỏ tới, hoặc đặt `styleId` mới.
- Dò trong PDF: `page.get_text("rawdict")` của PyMuPDF cho mã ký tự của ký hiệu đầu dòng; 0x2013 là gạch dài.

## Bảng

- Layout phải là fixed (`table.autofit = False`), và phải đặt cả `tblGrid` (`table.columns[j].width`), không chỉ `cell.width`. Nếu không, Word tự co giãn cột theo chữ và mọi bề rộng đã tính đều mất.
- Lề trong của ô là 0,19 cm mỗi bên. Bề rộng chữ thật trong ô bằng bề rộng ô trừ 0,38 cm.
- Muốn biết Word ngắt dòng ở đâu thì đo chữ bằng font thật: `pymupdf.Font(fontfile=...).text_length(chữ, fontsize=13)`. `check_docx.width_pt` tìm tệp font Times New Roman ở chỗ cài mặc định trên Windows, macOS và Linux (gói ttf-mscorefonts-installer, hoặc Liberation Serif có cùng bề rộng chữ); không thấy thì ước lượng 0,41 em mỗi ký tự, sai nhiều hơn.
- Word ngắt được sau dấu gạch nối trong một từ ("đầu-cuối"), không ngắt ở dấu cách không ngắt (U+00A0). Sau "/" thì Word chỉ đôi khi ngắt, không trông cậy được.
- Chọn độ rộng cột: `table()` tự làm khi không truyền `widths_cm`. `column_widths` cho điểm xuất phát (cột không hẹp hơn chữ dài nhất của nó), rồi `fit_widths` chuyển bề rộng giữa từng cặp cột (bước 1 mm, tối đa 3 cm, giữ tổng) và giữ cách chia có ít ô lẻ một chữ nhất, rồi đến bảng thấp nhất. Phải thử cả bước xa: một ô chỉ hết lẻ khi bề rộng vượt qua một ngưỡng, các bước 1 mm ở giữa không đổi gì. Kết quả vẫn phải xem trên PDF: dòng nằm sát mép trong vài điểm có thể ngắt khác.
- Ô vẫn lẻ một chữ ở mọi cách chia thì để vậy và báo. Câu chữ của ô chỉ sửa khi được giao sửa nội dung, và giữ đủ ý.
- Đường dẫn dài (URL, API) trong ô: mô phỏng việc xuống dòng bằng font thật và chèn ngắt dòng thật (`\n` trong `run.text` thành `w:br`) ở dấu "/" cuối cùng còn vừa dòng. Không chèn U+200B.
- Trích dẫn "[12, tr. 13]" không được tách dòng: thay các dấu cách bên trong bằng U+00A0.
- Căn giữa cả cột chỉ khi mọi ô trong cột đều ngắn (số, mã).
- Bảng cao tới một phần ba khổ chữ không bị tách trang: `table()` đặt "keep with next" cho đoạn trong mọi hàng trừ hàng cuối. Bảng cao hơn được tách (giữ trọn thì trang trước trống lớn), hàng đầu vẫn đi cùng tiêu đề cột và hàng cuối không đứng một mình. Mọi hàng có `cantSplit` để một hàng không vắt sang hai trang. Bảng dài hơn thì được tách, hàng tiêu đề lặp lại ở trang sau.
- Word không có khoảng cách sau bảng: đoạn kế tiếp dính sát đường viền dưới. `table()` thêm một đoạn đệm rỗng cao đúng 6 pt (bằng khoảng cách giữa các đoạn văn). Đây là ngoại lệ duy nhất của quy tắc không dùng dòng trống để giãn cách.
- Bảng dùng để dàn trang (ví dụ khối chữ ký trong mẫu của trường): đặt mọi viền `nil`; `check_docx` nhận ra và bỏ qua các quy tắc của bảng dữ liệu.

## Ảnh

- Khổ chữ A4 với lề 2 / 2 / 3 / 1,5 cm là 16,5 × 25,7 cm. Chừa khoảng 2,5 cm cho chú thích dưới hình. Bề rộng hình = min(16,5, (25,7 − 2,5) × tỉ lệ rộng/cao), không quá cỡ gốc ở 96 dpi (`picture` làm việc này).
- Cỡ chữ in ra của sơ đồ (chữ `fontSize` px trong công cụ vẽ, xuất ảnh với hệ số phóng `s`): `pt = fontSize × 0,75 × bề_rộng_in_inch × 96 / (bề_rộng_ảnh_px / s)`. Dưới 8 pt là khó đọc. Ví dụ: ERD rộng 3600 px (xuất với s = 2) đặt rộng 16,5 cm thì chữ 12 px chỉ còn khoảng 3 pt; vẽ lại thành 2 cột bảng, chỉ ghi tên cột, tách thành hai hình thì chữ lên khoảng 8 pt.
- Bề rộng sơ đồ (đơn vị draw.io) nên không quá khoảng 900 để chữ 12 px còn từ 8 pt khi đặt rộng 16,5 cm.
- Cách vẽ lại cho khổ dọc: bố cục từ trên xuống, ít cột; sơ đồ tuần tự dài thì tách theo pha; sơ đồ kiến trúc nằm ngang thì xếp các tầng chồng lên nhau.
- Tách hình thì số hình phía sau đổi: sửa mọi chỗ trong bài gọi "Hình 3.x" bằng số cứng.
- Khi phải có trang ngang (mẫu của trường bắt buộc): section ngang (đổi `w`/`h`, `orient="landscape"`), bỏ `pgNumType w:start` ở các section sau để số trang không về 1, và đầu trang, chân trang riêng cho trang ngang.

## Ký tự, ngoặc và thuộc tính tệp

- Không ký tự ẩn (U+200B/C/D, U+00AD, U+FEFF, U+2060) trong chữ của tài liệu. Khi viết mã Python có các ký tự này, viết dạng thoát `"\u200b"` để còn thấy được trong mã nguồn.
- Ngoặc kép, nháy đơn trong .docx là ngoặc cong (`smart_quotes`), trừ khối mã. Tài liệu tham khảo kiểu IEEE giữ nguyên tên bài như nguồn.
- `metadata(doc, author, title)`: tác giả, người sửa cuối, tiêu đề, xóa chú thích "generated by python-docx".

## Xuất PDF và kiểm tra

- Windows có Microsoft Word: cập nhật trường và xuất PDF qua COM (`Documents.Open`, `Fields.Update`, `TablesOfContents.Update`, `ExportAsFixedFormat(path, 17)`). Không điều khiển Word khi người dùng đang mở Word: giao tệp .docx và nói người dùng tự cập nhật trường, xuất PDF, không dừng lại chờ. Sau khi xuất, xem thời gian sửa của tệp PDF để chắc là đang xem bản mới.
- Đã gặp khi điều khiển Word qua COM (22/12/2026): tiến trình Word bị dừng cưỡng bức để lại tệp khóa `~$…docx` và lần sau Word mở tệp đó bằng một hộp thoại ẩn (“lần trước mở tệp này gặp lỗi nghiêm trọng”), lệnh treo; `ExportAsFixedFormat` có lần báo xong mà không ghi tệp. Cách làm đã chạy được: cập nhật trường trên một bản sao mang tên khác, xuất PDF ra thư mục tạm, kiểm thời gian sửa và nội dung của cả hai tệp rồi mới chép đè; không bao giờ dừng tiến trình Word có cửa sổ của người dùng.
- Không có Word: `soffice --headless --convert-to pdf file.docx` của LibreOffice. LibreOffice có thể ngắt dòng, ngắt trang khác Word một chút, nên chỗ nào sát giới hạn (ô bảng lẻ một chữ, ảnh cuối trang) vẫn phải xem lại trong Word nếu người nhận dùng Word.
- Dò ô lẻ một chữ trên bản PDF: `page.find_tables()` của PyMuPDF, tách chữ của ô theo dòng, báo ô có dòng cuối một chữ. Chữ có gạch dưới có thể bị tách thành dòng riêng khi trích, đó là báo nhầm.
- Xem tận mắt ít nhất một trang có danh sách, một trang bảng dài, một trang có hình lớn; trang bìa và trang có chữ ký nếu mẫu có.
