"""Cảnh báo sai chỗ: bìa, dòng ký tên, trang nhận xét, tên gói phần mềm, ô bảng lẻ chữ. Dùng: python false_alarms.py

Mỗi ca hợp lệ đi kèm một ca lỗi thật cùng loại, để bớt báo nhầm mà không bỏ sót."""
import sys
import tempfile
from pathlib import Path
import docx

ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(ROOT / "skills/docx-layout/scripts"))
sys.path.insert(0, str(ROOT / "skills/humanize-writing/scripts"))
import check
import check_docx
import word_style as ws

TITLE = "XÂY DỰNG ỨNG DỤNG QUẢN LÝ MƯỢN TRẢ SÁCH CHO THƯ VIỆN PHƯỜNG"
LONG = "Ứng dụng ghi nhận từng lượt mượn và trả sách tại quầy, sau đó tính ngày đến hạn theo loại sách mà bạn đọc đã chọn."


def report(sign="Người cam đoan", sign_align=1, bold="Ý kiến nhận xét:", extra=None, repeat_body=False):
    d = docx.Document()
    ws.setup(d, "thesis")
    for _ in range(2):  # bìa chính và bìa phụ
        d.add_paragraph(TITLE).alignment = 1
    d.add_paragraph("LỜI CAM ĐOAN", style="Heading 1")
    d.add_paragraph(LONG)
    d.add_paragraph(sign).alignment = sign_align
    d.add_paragraph("NHẬN XÉT", style="Heading 1")
    d.add_paragraph().add_run(bold).bold = True
    d.add_paragraph("Tổng quan", style="Heading 1")
    d.add_paragraph("Thư viện hiện ghi sổ tay từng lượt mượn, cuối tháng thủ thư cộng lại để lập báo cáo cho phường.")
    if repeat_body:
        d.add_paragraph("Thư viện hiện ghi sổ tay từng lượt mượn, cuối tháng thủ thư cộng lại để lập báo cáo cho phường.")
    if extra:
        extra(d)
    return d


def typed_template():
    """Mẫu gõ tay mọi tiêu đề, không dùng Heading; hai phần sau không trùng tên phần nào của bài."""
    d = docx.Document()
    for t, align, bold in (("LỜI CAM ĐOAN", 1, True), ("<Họ và tên sinh viên>", 1, False),
                           ("NHẬN XÉT CỦA GIẢNG VIÊN HƯỚNG DẪN", 1, True), ("Giảng viên ký tên", 2, True),
                           ("Chương 1: Tổng quan", 1, True), ("Đoạn ví dụ căn trái", 0, False)):
        p = d.add_paragraph()
        p.add_run(t).bold = bold
        p.alignment = align
    return d


def wrong_lines(d):
    """Ba dòng ngắn sai định dạng, chèn vào Lời cam đoan."""
    after = next(p for p in d.paragraphs if p.text == "NHẬN XÉT")
    after.insert_paragraph_before().add_run("Dòng đậm sai chỗ").bold = True
    after.insert_paragraph_before("Dòng lệch trái sai chỗ").alignment = 0
    after.insert_paragraph_before("Em cam đoan số liệu là thật.").alignment = 1


def run(d, template=None):
    with tempfile.TemporaryDirectory() as tmp:
        path = str(Path(tmp) / "bai.docx")
        d.save(path)
        mau = None
        if template is not None:
            mau = str(Path(tmp) / "mau.docx")
            template.save(mau)
        return check_docx.check(path, "thesis", mau)


def has(issues, code, part=""):
    return [m for c, m in issues if c == code and part in m]


def table(d):
    # Ba ô có dòng cuối chỉ còn một chữ, đo bằng chính hàm lines của máy quét.
    rows = [["Chức năng", "Mô tả"]]
    for seed in ("Ghi lượt mượn", "Tính ngày hạn", "Lập báo cáo"):
        words = seed.split()
        while True:
            words.append("sách")
            n, last = check_docx.lines(" ".join(words), 100 - 10.8, 13)
            if n >= 2 and last == 1:
                break
        rows.append([seed, " ".join(words)])
    t = d.add_table(rows=0, cols=2)
    t.style = "Table Grid"
    for r in rows:
        for cell, value in zip(t.add_row().cells, r):
            cell.text = value
            cell.width = docx.shared.Pt(100)


def main():
    mau = report(sign="<Họ và tên sinh viên>")
    good = run(report(sign="Nguyễn Văn Mẫu"), mau)
    cases = [
        ("bìa phụ lặp tên đề tài", not has(good, "A7")),
        ("đoạn thân bài dán trùng vẫn báo", bool(has(run(report(repeat_body=True), mau), "A7"))),
        ("tên người ký căn giữa như mẫu", not has(good, "F2", "Nguyễn Văn Mẫu")),
        ("tên người ký lệch kiểu của mẫu vẫn báo", bool(has(run(report(sign="Nguyễn Văn Mẫu", sign_align=2), mau), "F2", "Nguyễn Văn Mẫu"))),
        ("không có mẫu thì vẫn nhắc", bool(has(run(report(sign="Nguyễn Văn Mẫu")), "F2", "Nguyễn Văn Mẫu"))),
        ("dòng đậm của trang nhận xét như mẫu", not has(good, "F8")),
        ("in đậm trong chương vẫn báo", bool(has(run(report(extra=lambda d: setattr(d.add_paragraph().add_run("Lưu ý chung"), "bold", True)), mau), "F8", "Lưu ý chung"))),
        ("đoạn dài căn giữa trong phần đầu vẫn báo", bool(has(run(report(sign=LONG + " " + LONG), mau), "F2"))),
        ("tên sản phẩm và tên gói", not check.variants(["Dữ liệu lưu trong MySQL.", "Dự án dùng gói MySql.EntityFrameworkCore."])),
        ("một tên viết hai kiểu vẫn báo", bool(check.variants(["Dữ liệu lưu trong MySQL.", "Máy chủ MySql chạy cùng máy."]))),
    ]
    typed = run(report(sign="Nguyễn Văn Mẫu", extra=wrong_lines), typed_template())
    styled = run(report(sign="Nguyễn Văn Mẫu", extra=wrong_lines), mau)
    for name, got in (("mẫu gõ tay", typed), ("mẫu có Heading", styled)):
        cases += [(f"{name}: tên người ký căn giữa", not has(got, "F2", "Nguyễn Văn Mẫu")),
                  (f"{name}: dòng đậm sai chỗ vẫn báo", bool(has(got, "F8", "Dòng đậm sai chỗ"))),
                  (f"{name}: dòng lệch trái vẫn báo", bool(has(got, "F2", "Dòng lệch trái"))),
                  (f"{name}: câu văn căn giữa vẫn báo", bool(has(got, "F2", "Em cam đoan số liệu")))]
    f7 = has(run(report(extra=table), mau), "F7", "còn một chữ")
    cases += [("mỗi bảng một cảnh báo lẻ chữ", len(f7) == 1),
              ("cảnh báo đủ cả ba ô", len(f7) >= 1 and all(s in " ".join(f7) for s in ("3 ô", "Ghi lượt mượn", "Tính ngày hạn", "Lập báo cáo")))]
    bad = [name for name, ok in cases if not ok]
    print(f"{len(cases) - len(bad)}/{len(cases)} ca đạt", *bad, sep="\n  trượt: " if bad else "")
    return bool(bad)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
