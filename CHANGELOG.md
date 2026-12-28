# Nhật ký thay đổi

## Chưa phát hành: danh sách và công thức trong tài liệu Word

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

### Giới hạn đã biết

- Đã xem trên PDF do Word 16 xuất. Chưa thử với LibreOffice, WPS hay Google Docs.
- Máy không biết công thức đúng hay sai về toán và không đọc được công thức chèn bằng ảnh hay MathType.
- Chưa chạy phiên agent nào để xem agent có tự dùng đúng các quy tắc mới hay không.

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
