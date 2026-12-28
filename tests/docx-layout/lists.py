"""Kiểm thử hồi quy cho danh sách (F9) của docx-layout, ca L01–L13. Dữ liệu giả.

    python tests/docx-layout/lists.py
"""
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "docx-layout", "scripts"))
import check_docx as cd  # noqa: E402
import docx  # noqa: E402
import word_style as ws  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm  # noqa: E402
from lxml import etree  # noqa: E402

LONG = ("Kho lưu phiếu mượn theo từng ngày, thủ thư lọc được theo tên sách, tên bạn đọc và hạn trả ngay trên cùng một "
        "màn hình mà không phải mở thêm trang nào khác.")
TMP = tempfile.mkdtemp()


def new(profile="thesis"):
    d = docx.Document()
    ws.setup(d, profile)
    d.add_paragraph("Tổng quan", style="Heading 1")
    return d


def f9(d, template=None):
    ws.metadata(d, author="Người viết", title="Mẫu")
    path = os.path.join(TMP, "ca.docx")
    d.save(path)
    return [m for c, m in cd.check(path, template=template) if c == "F9"]


def ind(p):
    """(vị trí chữ, vị trí ký hiệu) tính bằng twip."""
    f = p.paragraph_format
    return round(f.left_indent / 635), round((f.left_indent + f.first_line_indent) / 635)


def raw(d, content, left, first, num="1", fmt="decimal", marker="%1.", lvl_ind='w:left="924" w:hanging="357"', extra=""):
    """Các đoạn danh sách viết thẳng XML, để dựng cả những cách thụt sai mà ws không tạo ra."""
    numbering = d.part.numbering_part.element
    aid = 7000 + len(numbering)
    numbering.insert(0, parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{aid}"><w:multiLevelType w:val="singleLevel"/><w:lvl w:ilvl="0">'
        f'<w:start w:val="{num}"/><w:numFmt w:val="{fmt}"/>{extra}<w:lvlText w:val="{marker}"/><w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind {lvl_ind}/></w:pPr></w:lvl></w:abstractNum>'))
    numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{aid}"><w:abstractNumId w:val="{aid}"/></w:num>'))
    out = []
    for t in content:
        p = d.add_paragraph(t)
        n = p._p.get_or_add_pPr().get_or_add_numPr()
        n.get_or_add_ilvl().val, n.get_or_add_numId().val = 0, aid
        if left is not None:
            p.paragraph_format.left_indent = left * 635
        if first is not None:
            p.paragraph_format.first_line_indent = first * 635
        out.append(p)
    return out


def marker(d, p):
    """Mẫu ký hiệu (lvlText) mà đoạn thật sự dùng."""
    n = p._p.pPr.numPr
    root = d.part.numbering_part.element
    a = root.find(f'{qn("w:num")}[@{qn("w:numId")}="{n.numId.val}"]/{qn("w:abstractNumId")}').get(qn("w:val"))
    return root.find(f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{a}"]/{qn("w:lvl")}[@{qn("w:ilvl")}="{n.ilvl.val}"]'
                     f'/{qn("w:lvlText")}').get(qn("w:val"))


def l01_mot_dong():
    d = new()
    p = ws.bullets(d, ["Ý ngắn"])[0]
    assert ind(p) == (567 + 357, 567)  # ký hiệu ở chỗ thụt đầu dòng 1 cm, chữ cách 0,63 cm
    assert not f9(d), f9(d)


def l02_l03_nhieu_dong():
    for profile, dash in (("thesis", 567), ("report", 720)):
        d = new(profile)
        for p in ws.bullets(d, [LONG, LONG[:-1] + " " + LONG]) + ws.steps(d, [LONG]):
            assert ind(p) == (dash + 357, dash), (profile, ind(p))
        assert not f9(d), f9(d)


def l04_ve_le_trai():
    d = new()
    raw(d, [LONG, LONG[5:]], 0, 567)
    got = f9(d)
    assert len(got) == 1 and "lề trái" in got[0] and "2 ý" in got[0], got


def l05_duoi_ky_hieu():
    d = new()
    raw(d, [LONG], 567, 0, fmt="bullet", marker="-")
    got = f9(d)
    assert len(got) == 1 and "dưới ký hiệu" in got[0], got


def l06_duoi_tieu_de():
    d = new()
    for level, at in ((2, 709), (3, 1560)):
        d.add_paragraph("Mục", style=f"Heading {level}")
        for p in ws.bullets(d, [LONG], level=level) + ws.steps(d, [LONG], level=level):
            assert ind(p) == (at + 357, at), (level, ind(p))
    assert not f9(d), f9(d)
    d = new()  # cùng chỗ thụt đó nhưng không nằm dưới tiểu mục
    raw(d, [LONG], 1917, -357, fmt="bullet", marker="-")
    assert len(f9(d)) == 1 and "2,5 cm" in f9(d)[0], f9(d)


def l07_so_hai_chu_so():
    d = new()
    ps = ws.steps(d, [f"Bước {i} {LONG}" for i in range(1, 13)])
    assert len({ind(p) for p in ps}) == 1  # số một và hai chữ số: chữ thẳng một cột
    text_at, mark_at = ind(ps[0])
    assert (text_at - mark_at) / 20 - cd.width_pt("12.", 13, False) > 7, "chữ dính sát số 12."
    ps = ws.steps(d, ["x"] * 120)
    assert (ind(ps[0])[0] - ind(ps[0])[1]) / 20 > cd.width_pt("120.", 13, False) + 7
    assert ind(ws.steps(d, ["x"] * 9)[0]) == (567 + 357, 567)  # dưới 10 ý: như cũ
    assert not f9(d), f9(d)
    bad = new()
    raw(bad, ["x"] * 3, 567 + 357, -357, num="99")
    got = f9(bad)
    assert len(got) == 1 and "100." in got[0], got  # 99. còn vừa, 100. thì chữ bị đẩy sang nấc tab sau


def l08_nhieu_cap():
    d = new()
    ps = ws.steps(d, ["Một", ["Một a", LONG, ["Sâu " + LONG]], "Hai", ["Hai a"]])
    assert [p._p.pPr.numPr.ilvl.val for p in ps] == [0, 1, 1, 2, 0, 1]
    assert [marker(d, p) for p in ps] == ["%1.", "%2)", "%2)", "-", "%1.", "%2)"]
    (t0, _), (t1, m1), (t2, m2) = ind(ps[0]), ind(ps[1]), ind(ps[3])
    assert m1 == t0 and m2 == t1 and t2 > m2  # ký hiệu cấp dưới ở chỗ chữ của cấp trên
    ps = ws.bullets(d, ["Cha", ["Con " + LONG]])
    assert [marker(d, p) for p in ps] == ["-", "•"]
    assert not f9(d), f9(d)
    lech = new()
    a = raw(lech, ["Ý một", "Ý hai", "Ý ba"], 924, -357)
    a[1].paragraph_format.left_indent = Cm(2.5)
    got = f9(lech)
    assert len(got) == 1 and "cùng cấp" in got[0], got


def l09_ke_thua():
    d = new()
    raw(d, [LONG], None, None)  # thụt treo chỉ có ở mức đánh số, Normal có firstLine 1 cm
    assert not f9(d), f9(d)
    d = new()  # style mang cả numPr lẫn firstLine: style thắng mức đánh số (đo trên Word 16), dòng sau lệch chữ đầu
    p = raw(d, [LONG], None, None)[0]
    s = d.styles.add_style("Liet ke", 1)
    s.base_style = d.styles["Normal"]
    n = s.element.get_or_add_pPr().get_or_add_numPr()
    n.get_or_add_numId().val = p._p.pPr.numPr.numId.val
    s.paragraph_format.first_line_indent, s.paragraph_format.left_indent = Cm(1), 0
    p._p.pPr.remove(p._p.pPr.numPr)
    p.style = s
    got = f9(d)
    assert len(got) == 1 and "lề trái" in got[0] and "style" in got[0], got


def l10_dinh_dang_trong_y():
    d = new()
    ps = ws.bullets(d, ["Theo *Library Guide* {cite:A}, xem Bảng {ref:kq}, " + LONG, "Ý **đậm** " + LONG])
    assert {ind(p) for p in ps} == {(924, 567)}
    ws.table(d, [["Cột", "Giá trị"], ["Phiếu", "12"]], caption="Bảng 1.1. Kết quả", label="kq")
    d.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(d, [("A", "A. Alpha, *Library Guide*, 2020.")])
    assert not f9(d), f9(d)


def pdf_of(rows, path):
    """PDF giả: rows = [[(x, chữ), ...] mỗi dòng]; None là sang trang. Trả về False khi máy không có font cần thiết."""
    try:
        import pymupdf
    except ImportError:
        return False
    font = next((f for f in cd._font_files(False) if os.path.exists(f)), None)
    if font is None:
        return False
    pdf = pymupdf.open()
    page, y = pdf.new_page(width=595.3, height=841.9), 100
    for row in rows:
        if row is None:
            page.insert_text((300, 810), str(len(pdf)), fontfile=font, fontname="tnr", fontsize=13)
            page, y = pdf.new_page(width=595.3, height=841.9), 100
            continue
        for x, s in row:
            page.insert_text((x, y), s, fontfile=font, fontname="tnr", fontsize=13)
        y += 22
    pdf.save(path)
    return True


def l11_vi_tri_tren_pdf():
    d = new()
    ws.bullets(d, ["Ý đầu viết đủ dài để xuống dòng hai và sang trang mới", "Ý ngắn"])
    path, pdf = os.path.join(TMP, "l11.docx"), os.path.join(TMP, "l11.pdf")
    d.save(path)
    ok = [[(113, "-"), (131, "Ý đầu viết đủ dài")], [(131, "để xuống dòng hai")], None, [(131, "và sang trang mới")],
          [(113, "-"), (131, "Ý ngắn")]]
    if not pdf_of(ok, pdf):
        print("L11: bỏ qua phần PDF, máy thiếu PyMuPDF hoặc font")
        return
    assert cd.list_positions(pdf, path) == ([], 2, 2), cd.list_positions(pdf, path)
    for x, word in ((85, "lề trái"), (113, "dưới ký hiệu")):
        pdf_of([r if r != [(131, "để xuống dòng hai")] else [(x, "để xuống dòng hai")] for r in ok], pdf)
        got, seen, total = cd.list_positions(pdf, path)
        assert len(got) == 1 and word in got[0][1] and (seen, total) == (2, 2), got
    pdf_of([r if r is None else [(x, s.replace("đủ dài", "khác hẳn")) for x, s in r] for r in ok], pdf)
    assert cd.list_positions(pdf, path) == ([], 1, 2)  # không nhận ra ý thì không kết luận, chỉ đếm là chưa đối chiếu


def l12_mau_cua_truong():
    tpl = new()
    raw(tpl, ["Ý mẫu"], 0, 567, fmt="bullet", marker="+")
    tpl_path = os.path.join(TMP, "mau.docx")
    tpl.save(tpl_path)
    d = docx.Document(tpl_path)
    first = d.paragraphs[-1]
    d.add_paragraph(LONG)._p.insert(0, parse_xml(first._p.pPr.xml))
    assert not f9(d, template=tpl_path), f9(d, template=tpl_path)  # theo đúng mẫu: không báo
    assert len(f9(d)) == 1  # không đưa mẫu thì nhắc xem lại


def l13_y_con_thieu_y_cha():
    """DS-03: agent bọc mỗi bước cùng ý con vào một list. Trước đây hai bước đầu lùi xuống “a) b)”, bước cuối thành “1.”."""
    wrapped = [["Chuẩn bị lô cây.", ["Đếm số hạt.", "Dán mã lên khay."]], ["Nhập lô vào phần mềm.", ["Quét mã khay.", "Nhập số hạt."]],
               "In thẻ mới."]
    state = lambda d: (etree.tostring(d.element), etree.tostring(d.part.numbering_part.element))
    for make in (ws.steps, ws.bullets):
        for bad in (wrapped, tuple(map(tuple, wrapped[:2])), [["Ý con"]], ["Một", [["Hai", ["Ba"]]]],
                    ["In thẻ mới.", *wrapped[:2]]):  # hai list liền nhau: bước sau bị nhét vào làm ý con của “In thẻ mới.”
            d = new()
            make(d, ["Danh sách có trước"])
            before = state(d)
            try:
                make(d, bad)
            except ValueError as e:
                assert '["Bước một", ["ý con"], "Bước hai"]' in str(e), e
            else:
                raise AssertionError(f"{make.__name__} nhận danh sách lồng sai: {bad}")
            assert state(d) == before, "bị từ chối mà tài liệu vẫn đổi"
    d = new()
    ps = ws.steps(d, ["Chuẩn bị lô cây.", ["Đếm số hạt.", "Dán mã lên khay."], "Nhập lô vào phần mềm.", ("Quét mã khay.", "Nhập số hạt."),
                      "In thẻ mới."])
    assert [p._p.pPr.numPr.ilvl.val for p in ps] == [0, 1, 1, 0, 1, 1, 0]
    assert [marker(d, p) for p in ps] == ["%1.", "%2)", "%2)", "%1.", "%2)", "%2)", "%1."]
    assert len(ws.bullets(d, ["Một", [], "Hai"])) == 2 and not f9(d), f9(d)


def go_tay():
    d = new()
    for t in ("1. Mở phiếu mượn", "2. Chọn sách", "3. Lưu phiếu"):
        ws.paragraph(d, t)
    got = f9(d)
    assert len(got) == 1 and "số thứ tự" in got[0], got
    d = new()  # một câu mở đầu bằng số, mục con gõ số của MỞ ĐẦU: không phải danh sách gõ tay
    ws.paragraph(d, "2026. Đây là năm thử nghiệm.")
    for t in ("1. Lý do chọn đề tài", "2. Mục tiêu"):
        d.add_paragraph(t, style=ws.UNNUMBERED_2)
    assert not f9(d), f9(d)
    d = new()  # xuống dòng tay rồi chèn dấu cách, tab để giả thụt treo
    p = ws.bullets(d, ["Ý một"])[0]
    p.add_run().add_break()
    p.add_run("\tdòng hai")
    got = f9(d)
    assert len(got) == 1 and "ngắt dòng tay" in got[0], got


def nhieu_loai_trong_mot_tep():
    d = new()
    a, b = ws.bullets(d, ["Ý"])[0], ws.bullets(d, ["Ý"], char="•")[0]
    assert (marker(d, a), marker(d, b)) == ("-", "•")  # 2.13.0: "•" gọi sau "-" vẫn ra "-"
    assert marker(d, ws.steps(d, ["Bước"])[0]) == "%1."
    d.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    refs = ws.references(d, [("A", "A. Alpha, 2020.")])
    assert marker(d, refs[0]) == "[%1]"  # 2.13.0: gọi sau ws.steps thì danh mục đánh số tiếp "2."
    s1, s2 = ws.steps(d, ["x"]), ws.steps(d, ["y"])
    assert s1[0]._p.pPr.numPr.numId.val != s2[0]._p.pPr.numPr.numId.val  # mỗi danh sách đánh lại từ 1


def main():
    cases = [v for k, v in globals().items() if callable(v) and re.match(r"l\d\d_|go_tay|nhieu_loai", k)]
    failed = 0
    for case in cases:
        try:
            case()
            print("đạt  ", case.__name__)
        except Exception as e:
            failed += 1
            print("TRƯỢT", case.__name__, type(e).__name__, str(e)[:300])
    print(f"{len(cases) - failed}/{len(cases)} ca đạt")
    return 1 if failed else 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.exit(main())
