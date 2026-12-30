# Nhật ký thay đổi

## 2.15.0 (30/12/2026): Giữ nội dung khi biên tập, theo dàn ý của mẫu Word

Phát hành **có ngoại lệ nghiệm thu**. Bản này chưa đạt đầy đủ bộ tiêu chí nghiệm thu; chủ kho quyết định phát hành để thu phản hồi từ người dùng thực tế và làm tiếp phần còn thiếu sau đó. Ba skill giống hệt 2.15.0-rc.2. Cách cập nhật và cách quay lại nằm trong [README](README.md#quay-lại-2142).

Phần dưới tóm tắt thay đổi so với 2.14.2. Chi tiết từng bước ở hai mục bản thử ngay sau.

### Thêm

- `compare_text.py` so bản gốc với bản đã sửa, `compare_docx.py` so hai bản Word.
- `check_docx.py --template` so các phần chính và mục cấp hai với mẫu của trường. `check_docx.py --pdf` nhắc khi PDF có phông chưa nhúng.

### Thay đổi hành vi

- Sửa bài có sẵn: nhận định thiếu căn cứ được giữ nguyên và đưa thành câu hỏi, không tự bỏ hay hạ mức. Việc chỉ dàn trang thì khóa nội dung.
- Viết theo mẫu: theo đúng tên, cấp và thứ tự phần của mẫu, không tự thêm Mở đầu.
- Lý do: hồ sơ không nêu lý do chọn công nghệ, phương pháp hay cách đo thì báo cáo nói rõ điều đó. Lý do do AI soạn sẵn chưa phải lời xác nhận của tác giả.
- Kết luận: viết xong cả bài thì đặt từng câu kết luận cạnh mục tiêu và bằng chứng.
- Kiểm thử: nêu riêng số ca đã chạy, đạt, không đạt, bỏ qua.
- Sửa theo góp ý: kiểm lại từng yêu cầu trên bản giao cuối.

### Ngoại lệ được chấp nhận

- Chưa nghiệm thu trên ba báo cáo từ dự án thật và trên một dự án độc lập. Chưa có người đọc đánh giá trực tiếp.
- Chưa có phiên thử nào chạy với đúng bản này, và chưa so với 2.14.2 trên cùng đề. Bốn phiên đối chứng giữa 2.15.0-rc.1 và một bản ứng viên chưa phân biệt được hai bản, vì đề quá dễ. Chưa có bằng chứng là agent làm tốt hơn 2.14.2.
- Tự gắn lý do. Trong một phiên viết báo cáo 16 trang, agent ghi một lý do chọn phương pháp mà hồ sơ không có. Đây là lỗi nghiêm trọng theo bộ tiêu chí. Quy tắc đã sửa và các phiên ngắn sau đó không lặp lại, nhưng chưa thử lại trên báo cáo dài.
- Các phiên thử chỉ dùng Claude Code. Với Codex mới kiểm việc cài đặt; Cursor và công cụ khác chưa thử.

### Giới hạn đã biết

- Agent có thể khái quát rộng hơn hồ sơ, ví dụ viết mọi phép đo chạy trên cùng một loại máy khi có phép đo không ghi loại máy.
- `compare_text.py` có báo nhầm và bỏ sót. Phép so với mẫu không báo mục cấp hai được thêm ngoài mẫu, và không so chương mà mẫu để chỗ điền tên.
- Cảnh báo phông chỉ dựa vào khai báo trong tệp PDF.
- Câu dẫn chỉ nhắc lại tên bảng, tên hình vẫn còn ở một số bài. Mục lục trong tệp Word vẫn có thể còn số trang cũ, hãy cập nhật trường và xem lại trước khi nộp.

## 2.15.0-rc.2 (30/12/2026): Soát kết luận trên cả bài

Bản thử thứ hai, sửa theo nhận xét của giảng viên trên một báo cáo thật dựng bằng 2.15.0-rc.1. Chưa qua nghiệm thu thực tế, không thay bản ổn định 2.14.2. Cách cài và cách quay lại nằm trong [README của bản đó](https://github.com/trhlow/human-docs/blob/v2.15.0-rc.2/README.md#cài-bản-thử-2150-rc2).

### Thay đổi hành vi

- R3 (humanize-writing) thành một bước sau khi viết xong cả bài: đặt từng câu kết luận cạnh mục tiêu và bằng chứng, rồi tìm năm chỗ lệch về mức hoàn thành, đối tượng đo, phạm vi khẳng định, câu hỏi bỏ ngỏ và cơ chế được mô tả khác nhau giữa các chương.
- Lý do do AI hay người khác soạn sẵn chưa phải lời xác nhận của tác giả, kể cả khi người dùng gửi lại nguyên văn (R4).
- Tổng hợp kiểm thử nêu riêng số ca đã chạy, đạt, không đạt, bỏ qua (R2).
- Khi sửa theo góp ý, kiểm lại từng yêu cầu trên bản giao cuối, kể cả bảng và bản PDF đi kèm. Khi phản biện, ghi rõ chỗ chỉ sửa được một phần hoặc chưa kiểm được.
- Phân biệt câu dễ hiểu với văn nói, thêm cách viết lời cảm ơn, và không kể quy trình tránh suy diễn trong bài.
- Mẫu và văn bản quy định khác nhau về dàn ý thì hỏi trước khi soạn; khác về thông số thì theo văn bản quy định đang áp dụng và báo lại. Bản trước có hai chỉ dẫn trái nhau ở chỗ này.
- `check_docx.py --pdf` liệt kê phông chưa nhúng trong một cảnh báo F10 để người dùng kiểm tra trước khi in.

### Sửa

- Có mẫu Word thì `check_docx.py` không còn nhắc dòng ký tên căn giữa, dòng đậm của trang nhận xét khi mẫu cũng trình bày như vậy. Dòng ký có chữ cố định được so với dòng cùng chữ trong mẫu. Phần chữ ký mà mẫu không có sẵn thì vẫn nhắc để xem lại. Bìa phụ lặp bìa chính không bị coi là dán trùng.
- Tên gói như `MySql.Data` không bị coi là cách viết sai của MySQL.
- Ô bảng có thể lẻ một chữ được gộp thành một cảnh báo cho mỗi bảng, vẫn liệt kê đủ các ô.

### Đã thử

- Mười một phép kiểm trong [AGENTS.md](AGENTS.md). Các phép kiểm bằng Python đạt trên Windows, macOS và Ubuntu.
- Bốn phiên đối chứng ngày 30/12/2026 trên Claude Code với Opus 5.6: hai phiên 2.15.0-rc.1, hai phiên một bản ứng viên đã có phần lớn thay đổi ở trên, cùng một hồ sơ giả ngắn. Trên sáu lỗi cài sẵn, bản cũ sửa đúng 6 và 5, bản ứng viên 6 và 6. Đề quá dễ nên **chưa phân biệt được hai bản**, và chưa chứng minh được bản này tốt hơn.

### Chưa kiểm chứng

- Chưa có phiên thử nào chạy với đúng bản này. Bước kiểm từng góp ý trên bản giao cuối và cảnh báo phông được thêm sau bốn phiên trên.
- Chưa qua nghiệm thu trên các báo cáo thật và trên một dự án độc lập, chưa có người đọc đánh giá mạch văn, chưa so với 2.14.2 trên cùng đề.
- Bước soát kết luận của R3: nhật ký của bốn phiên không cho thấy agent có làm bước này hay không.
- Khả năng phân tích nguyên nhân từ số đo chưa được thử. Cả bốn bài chỉ để số trong bảng, không so sánh bằng lời.
- Các phiên thử chỉ dùng Claude Code. Với Codex mới kiểm việc cài đặt; Cursor và công cụ khác chưa thử.

### Giới hạn đã biết

- Agent có thể khái quát rộng hơn hồ sơ. Cả bốn bài thử đều viết mọi phép đo chạy trên máy tính xách tay, trong khi ghi chép của một phép đo không nói loại máy.
- Cảnh báo phông chỉ dựa vào khai báo trong tệp PDF, chưa cho biết bản in có sai chữ hay không.
- Các giới hạn của `compare_text.py`, phép so với mẫu Word và câu dẫn nhắc lại tên bảng ở 2.15.0-rc.1 vẫn còn.

## 2.15.0-rc.1 (30/12/2026): Giữ nội dung khi biên tập, theo dàn ý của mẫu Word

Bản thử để dùng trên báo cáo thật và thu phản hồi. Chưa qua nghiệm thu thực tế, không thay bản ổn định 2.14.2. Cách cài và cách quay lại nằm trong [README](https://github.com/trhlow/human-docs/blob/v2.15.0-rc.1/README.md#cài-bản-thử-2150-rc1).

### Thêm

- `compare_text.py` (humanize-writing) so bản gốc với bản đã sửa và nêu chỗ số liệu, điều kiện, nhận định hay nguồn có thể đã mất. Đọc được `.docx`, `.md`, `.txt`.
- `compare_docx.py` (docx-layout) so hai bản Word, kể cả trường hợp tham chiếu giữ nguyên chữ mà đích đã sang bảng khác.
- `check_docx.py --template` báo phần chính thừa, thiếu, đổi chỗ so với mẫu, mục cấp hai thiếu hoặc đổi thứ tự (nêu riêng mục mẫu ghi bắt buộc, bỏ qua mục mẫu ghi là ví dụ), và tên chương minh họa còn sót. Sau lần quét, script in tác giả, người sửa cuối và giờ lưu của tệp.

### Thay đổi hành vi

- Biên tập bài có sẵn: nhận định thiếu căn cứ được giữ nguyên và đưa thành câu hỏi, không tự bỏ hay hạ mức. Một bảng mới nêu quyền sửa cho năm loại việc.
- Trước khi sửa, agent kiểm từng dẫn chiếu có trỏ đúng nơi chứng minh cho câu hay không.
- Chỉ dàn trang thì khóa nội dung: không viết gọn ô bảng, không bỏ cột, không cắt chữ để vừa trang.
- Có mẫu Word thì theo đúng tên, cấp và thứ tự phần của mẫu, không tự thêm Mở đầu. Dữ kiện còn thiếu thì vẫn thu thập dù đã có mẫu.
- Hồ sơ không nêu lý do chọn công nghệ, phương pháp hay cách đo thì báo cáo nói rõ điều đó một lần và ghi phần căn cứ là chờ xác nhận. Agent không ghép một lý do hợp lý vào việc nhóm đã làm, cũng không viết “nhóm chưa so sánh” khi hồ sơ chỉ không nhắc tới.
- Tên tác giả lấy từ git phải được người dùng xác nhận.

### Sửa

- `check_docx.py --pdf` không còn báo nhầm mục lục khi tên chương viết “CHƯƠNG 1 – TÊN”.

### Đã thử

- Mười phép kiểm trong [AGENTS.md](AGENTS.md), trong đó phép so dàn ý có 110 ca. Các phép kiểm bằng Python đạt trên Windows, macOS và Ubuntu.
- Mười hai phiên thăm dò trên Claude Code ngày 30/12/2026 với bốn bản ứng viên trước, dữ liệu giả, một người chấm biết cấu hình. Kết quả dùng để tìm lỗi, chưa phải nghiệm thu.

### Chưa kiểm chứng

- Chưa có phiên mô hình nào chạy với đúng bản này. Sau các phiên thăm dò, `check_docx.py` còn được sửa thêm phần so mục cấp hai.
- Chưa thử trên báo cáo thật, chưa có người đọc đánh giá mạch văn, chưa so với 2.14.2 trên cùng đề.
- Tự gắn lý do: trong một phiên viết báo cáo 16 trang, agent ghi một lý do chọn phương pháp mà hồ sơ không có. Quy tắc đã sửa sau đó. Bốn phiên ngắn tiếp theo, kể cả hai phiên dùng quy tắc cũ, đều không lặp lại lỗi, nên chưa kết luận được là đã hết.
- Các phiên thăm dò chỉ dùng Claude Code. Hành vi trên Codex, Cursor và công cụ khác chưa được thử.

### Giới hạn đã biết

- `compare_text.py` có báo nhầm và bỏ sót. Trên một chương 3.320 từ, bảy điểm công cụ nêu đều là báo nhầm; trên chín bản cố ý làm sai, công cụ thấy sáu.
- Phép so mục cấp hai chỉ xét chương có cùng tên với mẫu. Chương mà mẫu để chỗ điền tên thì phải tự so. Mục nào là minh họa thì máy chỉ biết khi mẫu ghi rõ (“ví dụ”, “tùy đề tài”, “không bắt buộc”…).
- Câu dẫn chỉ nhắc lại tên bảng, tên hình vẫn còn ở một số bài.

## 2.14.2 (28/12/2026): Báo lỗi khi danh sách con thiếu ý cha

Bản vá cho một lỗi của 2.14.0: danh sách nhiều cấp viết sai cấu trúc được dựng thành tệp Word sai số thứ tự mà không có cảnh báo. Nghiệm thu hành vi agent chưa đạt đầy đủ và được chấp nhận có ngoại lệ.

Phiên bản 2.14.1 dành cho các thay đổi về biên tập học thuật đã tạm hoãn sau nghiệm thu và chưa từng được phát hành. Bản vá 2.14.2 kế tiếp phiên bản 2.14.0.

### Sửa

- `ws.steps` và `ws.bullets` báo `ValueError` khi danh sách con không có ý cha đứng ngay trước. Ở 2.14.0, viết `[["Bước một", ["ý con"]], ["Bước hai", ["ý con"]], "Bước ba"]` thì hai bước đầu bị lùi cấp mà không báo, và trang Word hiện “a) b) 1.” thay cho “1. 2. 3.”. Thông báo lỗi kèm ví dụ đúng: `["Bước một", ["ý con"], "Bước hai"]`. Tài liệu không đổi khi lời gọi bị từ chối.

### Thay đổi hành vi

Script đang truyền sai cấu trúc sẽ dừng với `ValueError` thay vì tạo tệp. Hai dạng dưới đây trước đó cho danh sách đúng, nay cũng bị từ chối:

- Hai danh sách con liền nhau: `["Ý cha", ["a"], ["b"]]`. Gộp lại thành `["Ý cha", ["a", "b"]]`.
- Danh sách rỗng ở đầu, hoặc danh sách rỗng rồi tới danh sách con: `[[], "Ý"]`, `["Ý cha", [], ["a"]]`. Bỏ danh sách rỗng.

Bọc cả danh sách thêm một lớp để thụt vào, `[["a", "b"]]`, cũng không còn được nhận. Dùng `level=2` hoặc `level=3`. Danh sách viết đúng dạng không đổi.

**Bản vá không sửa tệp Word đã tạo trước đây.** Tệp có danh sách nhiều cấp dựng bằng 2.14.0 thì nên mở ra xem lại cấp và số thứ tự. `check_docx.py` không báo lỗi này. Có thể chỉnh cấp danh sách trực tiếp trong Word. Nếu sửa script để dựng lại, hãy tạo tệp mới và đối chiếu với bản hiện tại trước khi thay thế, đặc biệt khi tài liệu đã được chỉnh sửa thủ công.

### Đã nghiệm thu

Tám phiên trên Claude Code ngày 28/12/2026, sáu phiên Haiku và hai phiên Sonnet, tài liệu ngắn, dữ liệu giả, chạy trên commit `379c186`.

- Danh sách trong tệp Word đúng cấp, đúng số, đủ ý ở 8/8 phiên.
- Agent gặp `ValueError` ở sáu phiên và sửa đúng ở lần chạy kế tiếp trong cả sáu. Sonnet mới gặp lỗi ở một phiên.
- Ba script viết sai được chạy lại trên hai phiên bản. 2.14.0 tạo ra ba tệp sai cấp, bản này từ chối cả ba.
- Lời giao đúng về danh sách và việc đã kiểm ở 5/8 phiên. Ba phiên trượt đều là Haiku và được chấp nhận ngoại lệ:

| Phiên | Lời giao viết | Thực tế |
|---|---|---|
| 2 | Đã sửa hai danh sách đánh số và một danh sách ký hiệu | Chỉ có một danh sách đánh số được sửa |
| 3 | Đã sửa danh sách bước cài đặt | Danh sách đó không đổi |
| 7 | Phụ lục có ý con a), b). Đã đối chiếu từng câu, không còn câu nào lệch | Phụ lục không có ý con. Lần so chữ còn báo sáu dòng lệch, và bốn câu trong đó chưa được so lại |

Lỗi thứ hai của phiên 7 nặng nhất, vì người đọc có thể bỏ qua bước tự kiểm. Chưa có bằng chứng ba lỗi này do bản vá gây ra. Đợt thử không có phiên đối chứng trên 2.14.0. Kết quả từng phiên nằm trong [tài liệu nghiệm thu](specs/ds-03-acceptance-results.md).

### Giới hạn đã biết

- `ValueError` không bắt được mọi danh sách viết sai ý định. Hai cách viết sau đều hợp lệ và có nghĩa khác nhau:

  ```python
  ["A", ["B", ["b1"]], "C"]  # B là ý con của A
  ["A", "B", ["b1"], "C"]    # B ngang cấp với A
  ```

  Viết theo cách đầu mà muốn nghĩa thứ hai thì B lùi xuống một cấp và không có cảnh báo, kể cả từ `check_docx.py`. Hãy xem cấp danh sách trên trang Word.
- Ý con viết thành ý ngang hàng cũng không bị báo, vì danh sách một cấp là hợp lệ.
- Hãy đối chiếu lời giao với tệp. Agent có thể nói đã sửa hoặc đã kiểm nhiều hơn thực tế.
- Mỗi bài thử mới có một phiên Sonnet. Chưa thử với Opus, Codex hay tệp Word dài.

## 2.14.0 (28/12/2026): Danh sách nhiều cấp và công thức trong Word

Phiên bản 2.14.0 bổ sung công cụ dựng và kiểm tra danh sách, công thức trong Word, đồng thời sửa một số lỗi định dạng của phiên bản trước. Nghiệm thu hành vi agent được chấp nhận có ngoại lệ. Các phiên đối chứng chưa đủ để kết luận mức độ cải thiện chung so với 2.13.0.

### Thêm

- `docx-layout`, F14: `ws.equation` và `ws.math` dựng công thức bằng đối tượng công thức của Word, gồm phân số, chỉ số, căn, công thức nhiều dòng. Có thể đánh số bằng trường và nhắc tới bằng `{ref:...}`. `after=` chèn công thức ngay sau một đoạn ở giữa tài liệu. Khung và căn trái chỉ dùng khi được yêu cầu. Quy tắc nằm trong `references/formulas.md`.
- `check_docx.py`, F14: báo mã LaTeX thô, công thức lệch tâm hay tràn lề, số trùng, số đặt sai chỗ, nhắc số không có, giãn dòng cố định che phân số. Có `--template` thì báo công thức căn lề, đóng khung khác mẫu.
- `check_docx.py`, F9: báo danh sách mà dòng thứ hai không thẳng với chữ đầu của ý, số thứ tự gõ tay, số rộng hơn chỗ dành cho nó. Có tệp PDF thì máy so vị trí thật của từng dòng.
- `ws.bullets` và `ws.steps` nhận danh sách nhiều cấp.
- `academic-thesis`: đối chiếu công thức với mã nguồn và kết quả. `humanize-writing`: không biên tập công thức như câu văn.

### Sửa

- Gọi `ws.steps` rồi `ws.references` làm danh mục tài liệu đánh số tiếp theo các bước (“3.” thay cho “[1]”). Tệp dựng bằng 2.13.0 trở về trước mà có cả hai thì nên xem lại số của danh mục.
- Gọi `ws.bullets` với “•” sau khi đã dùng “-” vẫn ra “-”.
- Danh sách từ 10 ý trở lên: khoảng hở sau số gần như mất ở số hai chữ số, và từ ý 100 chữ dòng đầu bị đẩy lệch. Tệp dựng mới thụt thêm 0,23 cm cho mỗi chữ số tăng thêm. Danh sách dưới 10 ý không đổi.
- `check_docx.py` không còn báo “hai dấu cách” ở câu có công thức, và không báo nhầm danh sách dưới tiểu mục trong tệp đã lưu bằng Word.

### Đã nghiệm thu

Các phiên chạy trên Claude Code với tài liệu ngắn, dữ liệu giả. Có hai đợt, trên các bản thử khác nhau:

| Đợt | Bản thử | Số phiên |
|---|---|---:|
| 26/12/2026 | `66e5f27`, trước hai bản sửa về công thức | 2 |
| 28/12/2026 | `a2264f0`, skill giống hệt bản phát hành | 11 |
| 28/12/2026 | 2.13.0, để đối chứng | 5 |

- Đợt đầu dừng vì agent dựng công thức khác mẫu của trường. Sau khi sửa, Haiku, Sonnet và Opus đều dựng đúng căn lề và khung của mẫu, mỗi mô hình một phiên.
- Không phiên nào làm sai nội dung công thức hay danh sách. Hai phiên sửa tệp có sẵn chỉ đổi đúng những chỗ được giao.
- Trên hai bài dựng tài liệu có đối chứng, Sonnet dùng 2.13.0 cũng đạt các ca về nội dung công thức, danh sách và công thức theo mẫu. Một trong hai phiên đó gặp lỗi đánh số danh mục tài liệu nêu ở trên và phải tự né.

Ba ca trượt được chấp nhận ngoại lệ:

| Ca | Giới hạn | Đã thấy |
|---|---|---|
| MAU-03 | Agent có thể tự điều chỉnh khoảng cách đoạn trong phần cố định của mẫu | Một phiên Sonnet. Chữ và khối ký còn nguyên |
| LG-01 | Lời giao có thể mô tả sai trạng thái liên kết trong tài liệu | Một phiên Haiku nói hai trích dẫn là liên kết, trong tệp chỉ có một |
| HD-009 | Agent có thể xóa nhận định có sẵn của tác giả khi không tìm thấy bằng chứng đi kèm | Một phiên Haiku, có báo trong lời giao. 2.13.0 cũng xóa câu này ở một trong ba phiên đối chứng |

Kết quả từng phiên nằm trong [tài liệu nghiệm thu](specs/2.14.0-acceptance-results.md).

### Giới hạn đã biết

- Khi dựng trên mẫu của trường, hãy so phần cố định với tệp mẫu. Khi nhờ biên tập, hãy so bản sửa với bản gốc để tìm câu bị xóa.
- Công thức được nhắc lại trong bài có thể không có số và tham chiếu (CT-01). Cần thì yêu cầu agent đánh số.
- Lời giao có thể không nói rằng quy định và mẫu của trường đánh số công thức khác nhau (MAU-04b).
- `check_docx.py`, F10 báo nhầm khi một tham chiếu trỏ tới tiêu đề, như “mục 2.1”.
- Mục lục trong tệp Word có thể còn số trang cũ sau khi agent sửa tệp. Lỗi này có từ 2.12.0 và chưa sửa.
- Haiku vẫn có thể xếp góp ý cho câu trích dẫn đúng vào mức VỪA. Agent vẫn có thể để sót khẩu ngữ. Hai giới hạn này có từ các bản trước.
- Chưa thấy agent gặp cảnh báo F14 về công thức khác mẫu, nên chưa biết nó có tự sửa theo cảnh báo hay không.
- Mỗi tổ hợp bài và mô hình thường chỉ có một phiên. Chưa thử với tệp Word dài, Codex hay các agent khác.
- Đã xem trên PDF do Word 16 xuất. Chưa thử với LibreOffice, WPS hay Google Docs.
- Máy không biết công thức đúng hay sai về toán và không đọc được công thức chèn bằng ảnh hay MathType.

## 2.13.0 (25/12/2026): Cải thiện biên tập học thuật tiếng Việt

### Cải tiến

- `humanize-writing`, R7: chấp nhận dẫn chiếu hình, bảng và mục trong ngoặc, như “(Bảng 4.1)”, khi câu đã đủ ý. Máy quét chỉ báo khi ngoặc trộn nội dung với dẫn chiếu, hoặc khi một đoạn có từ ba ngoặc dẫn chiếu. Ngưỡng ba là lựa chọn của skill, không phải quy định học thuật.
- `check.py`: giảm cảnh báo nhầm với câu kế hoạch có nhiều mốc ngày.
- `humanize-writing`, B7 và B9: điều chỉnh cách chọn từ trong báo cáo học thuật và báo cáo công việc. Khi thay khẩu ngữ, giữ tần suất, điều kiện và mức độ chắc chắn.
- `academic-thesis`: thêm mức ĐỀ XUẤT BIÊN TẬP cho câu đúng bằng chứng nhưng có thể viết rõ hơn. Mức này không ảnh hưởng tới kết luận chốt hay chưa chốt.

### Đã nghiệm thu

Bản này được phát hành có ngoại lệ, vì chưa đạt đủ tiêu chí nghiệm thu ban đầu. Bộ thử gồm ba bài ngắn bằng Markdown, dữ liệu giả, chạy trên Claude Code: 11 phiên trên 2.12.0, rồi tám phiên trên hai bản thử của 2.13.0. Kết quả từng phiên nằm trong [tài liệu nghiệm thu](specs/2.13.0-acceptance-results.md).

- Dẫn chiếu trong ngoặc: hai phiên biên tập đều giữ nguyên, hai phiên tương ứng trên 2.12.0 đều bỏ ngoặc.
- Khẩu ngữ: trong bốn phiên, 15 trong 16 chỗ cài sẵn được xử lý. Bốn phiên tương ứng trên 2.12.0 xử lý 13 trong 16.
- Phân loại nhận xét: Sonnet đạt ở cả hai phiên, Haiku trượt ở cả hai phiên.
- Cả bốn phiên phản biện đều phát hiện đủ năm lỗi cài sẵn.

Các con số này chỉ nói về bộ thử trên, không phải tỷ lệ hiệu quả chung của plugin.

### Giới hạn đã biết

- Haiku có thể xếp góp ý cho câu trích dẫn đúng vào mức VỪA, nên bạn nhận thêm một yêu cầu sửa không cần thiết. Lỗi này xảy ra ở cả ba phiên phản biện của Haiku, một trên 2.12.0 và hai trên bản thử.
- Agent có thể làm đổi ý nghĩa khi rút gọn câu. Trong một phiên Haiku, “kết quả có thể khác” thành “kết quả chưa được kiểm”. Hãy so bản sửa với bản gốc.
- Agent có thể còn sót khẩu ngữ, hoặc bỏ ý về mức ưu tiên như “vướng nhất là”.
- Lời giao có thể không khớp hoàn toàn với tệp hoặc dẫn sai dòng. Hãy xem tệp thật.
- Mỗi tổ hợp bài và mô hình thường chỉ có một phiên. Chưa thử với tệp Word dài, slide hay lời thuyết trình, và chưa thử trên Codex hay các agent khác.
- Mục lục trong tệp Word có thể còn số trang cũ sau khi agent sửa tệp. Lỗi này có từ 2.12.0 và chưa sửa.

## 2.12.0 (23/12/2026)

### Thêm

- Skill `academic-thesis`: phản biện báo cáo, kiểm trích dẫn với tài liệu gốc, đối chiếu báo cáo với đề cương, mã nguồn, slide, video, luyện trả lời hội đồng, mẫu ghi chép cho mỗi lần thử nghiệm.
- `docx-layout`: mục “Tệp đã có: tránh ghi đè”. Trước khi sửa một tệp Word đã chốt, agent đọc script dựng tệp, tìm chỗ sửa tay và so chữ trước, sau.

### Sửa

- `humanize-writing`, ví dụ ở A9: số thí sinh mô phỏng được ghi rõ là mô phỏng.

### Đã nghiệm thu

Chín bài thử, chạy bằng Claude Code trong các phiên mới, trên bản sao của một đồ án phần mềm: phản biện, kiểm số liệu, kiểm trích dẫn, đối chiếu mã nguồn, đối chiếu slide và video, phản biện lần hai, sửa tệp đã chốt, luyện bảo vệ, điểm dừng. Hai lỗi tìm thấy khi thử đã sửa trong bản này: đếm số tệp thay cho số lớp, và không đề nghị chốt vì lỗi nằm ở tài liệu khác.

### Giới hạn đã biết

- Mới thử trên một đồ án, mỗi bài từ một đến ba lần. Chưa thử với báo cáo thực tập, bài nghiên cứu khoa học, hay trên Codex và các agent khác.
- Quy tắc tránh ghi đè của `docx-layout` chưa được thử trực tiếp: ở bài sửa tệp đã chốt, agent giữ được chỗ sửa tay nhưng dùng một skill Word khác.
- Ở lượt chạy đầu, năm phiên không tự gọi `academic-thesis`. Bốn mươi phiên đo sau đó đều gọi, nên chưa rõ nguyên nhân. Agent không tự gọi thì gõ `/human-docs:academic-thesis`.
