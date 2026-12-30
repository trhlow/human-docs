# human-docs: hướng dẫn cho người và agent sửa repo này

## Nếu bạn là AI agent

Đọc hết phần này trước khi sửa gì.

Skill trong repo này được người khác cài và dùng để soạn đồ án, báo cáo thật. Một thông số sai (lề, cỡ chữ, cách đánh số) hay một nguồn bịa sẽ đi vào tài liệu của họ. Vì vậy:

1. Không thêm thông số trình bày nào không có nguồn. Thông số lấy từ quy định thì ghi tên văn bản, số mục và trích nguyên văn trong `skills/docx-layout/references/profiles.md`. Thông số skill tự chọn thì ghi rõ là mặc định của skill và nằm trong khoảng nào.
2. Không viết lại quy định theo trí nhớ. Đọc văn bản gốc (bản PDF, cổng văn bản của cơ quan ban hành), không dựa vào bài tóm tắt.
3. Không đưa dữ liệu cá nhân vào repo: tên người, đường dẫn máy riêng, tên dự án của người dùng.
4. Chữ tiếng Việt trong skill, README, ghi chú phát hành viết theo skill `humanize-writing` và chạy `check.py` trước khi commit.
5. Cho người dùng xem toàn bộ thay đổi và được họ đồng ý trước khi mở pull request.

## Cấu trúc

```
skills/humanize-writing/   SKILL.md, scripts/check.py, scripts/compare_text.py
skills/docx-layout/        SKILL.md, references/, scripts/word_style.py, scripts/check_docx.py, scripts/compare_docx.py
skills/academic-thesis/    SKILL.md, references/ (không có script)
.claude-plugin/            marketplace.json, plugin.json (Claude Code; các agent khác cài qua npx skills)
```

Ba skill phải nằm cạnh nhau: `check_docx.py` tìm `check.py` ở `../../humanize-writing/scripts`, còn academic-thesis dẫn tới quy tắc của hai skill kia chứ không chép lại. Đường dẫn trong SKILL.md tính từ thư mục chứa SKILL.md, không ghi `~/.claude/...`. Frontmatter của SKILL.md phải là YAML hợp lệ (không để `: ` trong `description` không có ngoặc), vì nhiều agent đọc YAML chặt hơn Claude Code.

## Kiểm tra trước khi commit

```bash
python skills/humanize-writing/scripts/check.py --selftest
python skills/humanize-writing/scripts/compare_text.py --selftest
python skills/docx-layout/scripts/check_docx.py --selftest
python skills/docx-layout/scripts/compare_docx.py --selftest
python tests/docx-layout/lists.py
python tests/docx-layout/formulas.py
python tests/docx-layout/outline.py
python tests/docx-layout/false_alarms.py
python tests/docx-layout/nghiem_thu.py --selftest
python tests/release/zip.py --selftest
claude plugin validate --strict .
```

GitHub Actions chạy các lệnh Python ở trên trên Windows, macOS và Linux sau mỗi lần push.

Thay đổi về trình bày (`word_style.py`, bộ định dạng) còn phải dựng một tệp mẫu (`python tests/docx-layout/sample.py mau.docx` cho danh sách và công thức), xuất PDF bằng Word hoặc LibreOffice và xem trang. Máy quét không thấy được ảnh mờ, khoảng trắng lạ hay dòng lệch tâm.

## Phát hành

1. Sửa nội dung trong `skills/` thì tăng `version` trong `.claude-plugin/plugin.json`. Claude Code lưu plugin theo số phiên bản, giữ số cũ thì người đã cài không nhận được bản mới. Chỉ sửa README hay tệp ngoài `skills/` thì không cần.
2. Commit, push, chờ CI trên `main` đạt rồi tạo tag `vX.Y.Z` và đóng gói từ tag đó:

   ```bash
   python tests/release/zip.py build vX.Y.Z THU_MUC
   ```

   Lệnh này giữ nguyên ký tự xuống dòng LF và đối chiếu từng byte với tag. Đừng tự chạy `git archive` trên Windows: với `core.autocrlf=true`, tệp trong gói bị đổi sang CRLF.
3. Tạo release từ tag. Ghi chú phát hành nói sửa gì, vì sao, đã kiểm thế nào; đính kèm `humanize-writing.zip`, `docx-layout.zip` và `academic-thesis.zip` (mỗi tệp chứa một thư mục skill, chỉ gồm tệp đã commit).
   Bản thử (`vX.Y.Z-rc.N`): không gộp vào `main`, vì lệnh cài thông thường lấy từ nhánh đó. Tạo tag từ nhánh riêng sau khi CI của nhánh đạt, và đánh dấu release là pre-release để trang "latest" vẫn trỏ tới bản ổn định.
4. Workflow `release` tự tải ba gói về và đối chiếu lại với tag. Nếu thay gói sau khi đã phát hành, chạy lại workflow bằng tay với tên tag.
