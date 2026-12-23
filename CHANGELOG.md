# Nhật ký thay đổi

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
