"""Kiểm thử hồi quy cho công thức (F14) của docx-layout, ca M01–M25. Dữ liệu giả.

    python tests/docx-layout/formulas.py
"""
import os
import re
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "docx-layout", "scripts"))
sys.path.insert(0, HERE)
import check_docx as cd  # noqa: E402
import docx  # noqa: E402
import word_style as ws  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm, Pt  # noqa: E402
from lxml import etree  # noqa: E402
from lists import new, pdf_of  # noqa: E402

TMP = tempfile.mkdtemp()
M = cd.M
s, r = (lambda i: ws.sub("s", str(i))), (lambda i: ws.sub("r", str(i)))
SCORE = ["s = ", s(1), " + ", ws.frac(["(r - ", r(1), ")(", s(2), " - ", s(1), ")"], [r(2), " - ", r(1)])]


def found(d, *codes, template=None):
    """Mọi cảnh báo của tệp, bỏ mã không hỏi tới khi có codes."""
    ws.metadata(d, author="Người viết", title="Mẫu")
    path = os.path.join(TMP, "ca.docx")
    d.save(path)
    return [f"{c}: {m}" for c, m in cd.check(path, template=template) if not codes or c in codes]


def one(d, *words):
    got = found(d, "F14")
    assert len(got) == 1 and all(w in got[0] for w in words), got


def math_of(d, k=-1):
    return cd.math_text(list(d.element.body.iter(f"{M}oMath"))[k])


def m01_rieng_dong():
    for profile in ("thesis", "report"):
        d = new(profile)
        ws.paragraph(d, "Điểm quy đổi được nội suy giữa hai mốc:")
        p = ws.equation(d, SCORE)
        f = p.paragraph_format
        assert (f.first_line_indent, f.left_indent, f.right_indent) == (0, 0, 0)
        assert p._p.find(f".//{M}oMathPara/{M}oMathParaPr/{M}jc").get(f"{M}val") == "center"
        assert d.paragraphs[-2].paragraph_format.keep_with_next  # đi cùng câu dẫn
        assert not f.keep_with_next  # nối tiếp nhau thì cả chuỗi bị dồn sang trang mới, trang trước trống
        ws.paragraph(d, "Trong đó r là điểm gốc.")
        assert not found(d, "F14", "F2"), found(d)


def m02_trong_dong():
    d = new()
    p = ws.paragraph(d, "Với ")
    ws.math(p, r(1), " < ", r(2))
    p.add_run(" thì mẫu số luôn dương, nên phép chia có nghĩa trong mọi trường hợp được xét ở bảng quy đổi.")
    assert not found(d), found(d)  # kể cả máy quét văn phong: chỗ công thức không thành hai dấu cách


def m03_m04_phan_so_can():
    d = new()
    ws.equation(d, SCORE)
    assert math_of(d) == "s=s_1+((r−r_1)(s_2−s_1))/(r_2−r_1)", math_of(d)
    body = d.element.body
    assert len(list(body.iter(f"{M}f"))) == 1 and len(list(body.iter(f"{M}sSub"))) == 6
    ws.equation(d, ["d = ", ws.root([ws.sup("x", "2"), " + ", ws.sup("y", "2")])])
    assert math_of(d) == "d=√(x^2+y^2)", math_of(d)
    ws.equation(d, ["v = ", ws.root("x", "3")])
    assert math_of(d) == "v=√[3](x)"
    assert not found(d, "F14", "F2"), found(d)


def m05_dai():
    d = new()
    p = ws.equation(d, ["T = (a + b) × (c - d)"], ["+ (e + f) × (g - h)"], ["= k"])
    assert [cd.math_text(e) for e in p._p.iterfind(f".//{M}eqArr/{M}e")] == ["T&=(a+b)×(c−d)", "&+ (e+f)×(g−h)", "&=k"]
    assert not found(d, "F14"), found(d)
    long = " + ".join(f"diem{i} × heso{i}" for i in range(1, 12))
    d = new()  # một dòng thì Word tự ngắt ở dấu phép tính; tử số quá dài thì không ngắt được
    ws.equation(d, ["T = " + long])
    assert not found(d, "F14"), found(d)
    ws.equation(d, ["T = ", ws.frac(long, "n")])
    one(d, "rộng hơn")
    d = new()
    ws.equation(d, ["T = a"], ["+"], ["b"])
    one(d, "chỉ có dấu")


def m06_danh_so():
    d = new()
    ws.paragraph(d, "Công thức nội suy:")
    ws.equation(d, SCORE, number="1.1", label="noi_suy")
    t = d.tables[-1]
    assert cd.layout_table(t._tbl) and len(t.columns) == 3
    w = [int(c.width) for c in t.columns]
    assert abs(w[0] - w[2]) < 700 and abs(sum(w) - Cm(ws.text_width_cm(d.sections[0]))) < 2000  # công thức giữa khổ chữ
    num = t.rows[0].cells[2].paragraphs[0]
    assert num.text == "(1.1)" and num.alignment == 2
    ws.paragraph(d, "Hệ số trong công thức ({ref:noi_suy}) lấy từ bảng quy đổi.")
    assert not found(d, "F2", "F4", "F7", "F10", "F13", "F14"), found(d)  # bảng dàn trang không bị đòi chú thích, tiêu đề
    lech = new()
    ws.equation(lech, SCORE, number="1.1")
    lech.tables[-1].rows[0].cells[2].paragraphs[0].alignment = 0
    one(lech, "lề phải")
    lech = new()  # số gõ thẳng sau công thức: Word coi là công thức trong dòng, hết căn giữa
    p = lech.add_paragraph()
    ws.math(p, *SCORE)
    p.add_run(" (1.1)")
    one(lech, "cùng đoạn")
    tab = new()  # hai nấc tab giữa và phải: cách dàn hợp lệ của người dùng
    p = tab.add_paragraph("\t")
    p.paragraph_format.first_line_indent = 0
    p.paragraph_format.tab_stops.add_tab_stop(Cm(8), 1)
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16), 2)
    ws.math(p, *SCORE)
    p.add_run("\t(1.1)")
    assert not found(tab, "F2", "F14"), found(tab)


def m07_tham_chieu():
    d = new()
    ws.paragraph(d, "Theo công thức ({ref:tb}), điểm được làm tròn.")  # nhắc trước, công thức đứng sau
    ws.equation(d, ["m = ", ws.frac("a + b", "2")], number="1.1", label="tb")
    codes = [c.strip() for c, _ in cd.field_results(d.element.body)]
    assert codes == [r"REF HB_tb \h", r"STYLEREF 1 \s", r"SEQ Công_thức \* ARABIC \s 1"], codes
    assert "công thức (1.1)" in d.paragraphs[1].text, d.paragraphs[1].text
    assert not found(d, "F10", "F14"), found(d)
    ws.paragraph(d, "So với công thức (3.7) thì cách này gọn hơn.")
    one(d, "3.7")
    d = new()  # số công thức của tài liệu khác, có dẫn nguồn
    ws.paragraph(d, "Cách tính lấy theo công thức (3.7) của tài liệu [2].")
    assert not found(d, "F14"), found(d)


def m08_lech_do_thut():
    d = new()  # đứng một mình thì Word không tính thụt đầu dòng của Normal (đo trên Word 16)
    p = d.add_paragraph()
    ws.math(p, *SCORE)
    assert not found(d, "F14"), found(d)
    p.paragraph_format.left_indent = Cm(2)
    one(d, "lệch", "1,0 cm")
    d = new()
    d.add_paragraph("s = a + b").alignment = 1  # công thức gõ bằng chữ thì có tính
    one(d, "lệch", "0,5 cm")


def m09_m10_khung():
    d = new()
    ws.equation(d, ["a = b + c"], box=True)
    assert d.element.body.find(f".//{M}borderBox") is not None and math_of(d) == "a=b+c"
    ws.equation(d, ["a = b - c"])
    assert len(list(d.element.body.iter(f"{M}borderBox"))) == 1  # không yêu cầu thì không đóng khung
    assert not found(d, "F14"), found(d)


def m11_trong_bang():
    d = new()
    ws.table(d, [["Đại lượng", "Cách tính"], ["Trung bình", ""]], caption="Bảng 1.1. Cách tính")
    p = d.tables[-1].rows[1].cells[1].paragraphs[0]
    p.paragraph_format.left_indent = Cm(1)
    ws.math(p, "m = ", ws.frac("a + b", "2"))
    assert not found(d, "F14"), found(d)


def m12_khong_phai_toan():
    d = new()
    ws.code(d, ["s = s1 + (r - r1) * (s2 - s1) / (r2 - r1)", r"\frac{a}{b}"])
    for t in ("Địa chỉ có dạng https://vi.example/tim?ten=a*b&trang=2 khi lọc theo tên.", "x = y + 1", "8 × 0,6 = 4,8",
              "MAX_SIZE = 20", "Phí là $5 cho gói a_1 và $7 cho gói b_2.", "Giá trị p < 0,05 / 2 được coi là có ý nghĩa.",
              "Tốc độ = 20 trang/phút", "Phương trình bậc 2 có hai nghiệm.", "Xem công thức (2) trong tài liệu [4].",
              "Tệp cấu hình đặt timeout = 30 * 1000 rồi khởi động lại.", r"Tệp nằm ở C:\text\times\alpha trên máy chủ.", "7 / 10 = 0,7"):
        d.add_paragraph(t)
    assert not found(d, "F14"), found(d)
    d = new()
    ws.paragraph(d, "s = s1 + (r - r1) * (s2 - s1) / (r2 - r1)")
    one(d, "Xem lại")
    for tex in (r"Điểm tính theo \frac{a}{b} rồi làm tròn.", r"Giá trị $x_{1}^2$ được ghi lại."):
        d = new()
        ws.paragraph(d, tex)
        one(d, "LaTeX")


def m13_giu_phep_tinh():
    d = new()
    ws.equation(d, ["x = ", ws.frac("a + b", "c")])
    ws.equation(d, ["x = a + ", ws.frac("b", "c")])
    ws.equation(d, ["y ≤ ", ws.paren([ws.frac("a - b", "c")]), " × ", ws.words("Số ngày-công"), " - k"])
    assert [math_of(d, k) for k in (0, 1, 2)] == ["x=(a+b)/(c)", "x=a+(b)/(c)", "y≤((a−b)/(c))×Số ngày-công−k"]
    shared = ws.sub("x", "1")  # một phần dùng hai lần không bị dời khỏi chỗ đầu
    ws.equation(d, [shared, " + ", shared])
    assert math_of(d) == "x_1+x_1"
    for bad in (r"\frac{a}{b}", "x^2"):
        try:
            ws.equation(d, [bad])
        except ValueError:
            continue
        raise AssertionError(f"phải từ chối {bad}")
    assert math_of(d) == "x_1+x_1"  # bị từ chối thì tài liệu không đổi


def m14_ky_hieu_giu_nguyen():
    d = new()
    ws.paragraph(d, "Mật khẩu băm bằng SHA256, truyền qua HTTP2, khổ A4, cột x1 và mã SP2 giữ nguyên trong bảng dữ liệu.")
    ws.equation(d, ["A2 + B1"])
    assert not list(d.element.body.iter(f"{M}sSub")) and math_of(d) == "A2+B1"
    assert "SHA256" in d.paragraphs[1].text and not found(d, "F14"), found(d)


def m15_danh_so_lai():
    d = new()
    ws.equation(d, ["a = b"], number="1.1", label="mot")
    ws.equation(d, ["a = c"], number="1.1")  # chèn mà chưa cập nhật trường
    one(d, "1.1", "hai")
    fields = [c for c, _ in cd.field_results(d.element.body)]
    assert sum("SEQ Công_thức" in c for c in fields) == 2 and not any("SEQ Bảng" in c or "SEQ Hình" in c for c in fields)
    d = new("report")  # tài liệu không đánh theo chương
    ws.equation(d, ["a = b"], number="1")
    assert [c.strip() for c, _ in cd.field_results(d.element.body)] == [r"SEQ Công_thức \* ARABIC"]
    d.add_paragraph("Phần sau", style="Heading 1")
    ws.equation(d, ["a = c"], number="2")
    assert not found(d, "F14"), found(d)


def m16_mau_can_trai():
    d = new()
    ws.equation(d, SCORE, align="left")
    ws.equation(d, SCORE, align="left", number="1.1")
    assert len(d.tables[-1].columns) == 2 and not found(d, "F14"), found(d)
    d.add_paragraph()
    d.paragraphs[-1].paragraph_format.left_indent = Cm(2)
    d.paragraphs[-1]._p.append(parse_xml(f'<m:oMathPara {nsdecls("m")}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr>'
                                         f'<m:oMath><m:r><m:t>a=b</m:t></m:r></m:oMath></m:oMathPara>'))
    assert not found(d, "F14"), found(d)  # căn trái có chủ ý, thụt bao nhiêu là việc của mẫu


def school(*looks, prepare=None):
    """Tệp mẫu của một trường giả: mỗi phần tử của looks là một công thức mẫu, ghi bằng tham số của ws.equation."""
    d = new()
    for k in looks:
        d.add_paragraph("Công thức trình bày như sau:")
        ws.equation(d, ["y = a + b"], **k)
    if prepare:
        prepare(d)
    path = os.path.join(tempfile.mkdtemp(dir=TMP), "mau.docx")
    d.save(path)
    return path


def against(mau, **k):
    """Cảnh báo F14 của một tài liệu có hai công thức cùng cách trình bày k, đối chiếu với mẫu."""
    d = new()
    for parts in (["S = ", ws.frac("a - b", "c")], ["D = m + n"]):
        d.add_paragraph("Giá trị được tính như sau:")
        ws.equation(d, parts, **k)
    return found(d, "F14", template=mau)


LEFT_BOX, PLAIN = dict(align="left", box=True), {}


def m17_khac_mau():
    boxed = school(dict(LEFT_BOX, number="1"))
    assert not against(boxed, **LEFT_BOX), against(boxed, **LEFT_BOX)
    for k, says in ((dict(box=True), "căn giữa (mẫu căn trái)"), (dict(align="left"), "không khung (mẫu có khung)"),
                    (PLAIN, "căn giữa (mẫu căn trái), không khung (mẫu có khung)")):
        got = against(boxed, **k)
        assert len(got) == 1 and got[0].startswith(f"F14: 2 công thức khác mẫu: {says}. "), (k, got)
    got = against(school(PLAIN), **LEFT_BOX)  # mẫu để mặc định, tài liệu tự đóng khung
    assert len(got) == 1 and "căn trái (mẫu căn giữa), có khung (mẫu không khung)" in got[0], got


def m18_mau_khong_co_cong_thuc():
    def khac(d):  # công thức trong câu và trong bảng dữ liệu không cho biết cách đặt công thức trên dòng riêng
        ws.math(d.add_paragraph("Với "), "Q > 0")
        ws.table(d, [["Đại lượng", "Cách tính"], ["Trung bình", ""]], caption="Bảng 1.1. Cách tính")
        ws.math(d.tables[-1].rows[1].cells[1].paragraphs[0], "m = a + b")
        d.add_paragraph("y = a + b")
    for mau in (school(), school(prepare=khac)):
        for k in (PLAIN, LEFT_BOX):
            assert not against(mau, **k), against(mau, **k)


def m19_mau_co_nhieu_cach():
    mau = school(LEFT_BOX, PLAIN)
    for k in (LEFT_BOX, PLAIN):
        assert not against(mau, **k), against(mau, **k)
    got = against(mau, align="left")  # không giống cách nào: nêu đủ các cách của mẫu, không chọn hộ
    assert len(got) == 1 and "căn trái, có khung" in got[0] and "căn giữa, không khung" in got[0], got


def m20_quy_dinh_khac_mau():
    got = against(school(LEFT_BOX), **PLAIN)  # máy không đọc được quy định: nêu chỗ lệch, để người biên tập đối chiếu
    assert len(got) == 1 and "quy định" in got[0] and "báo" in got[0], got


def m21_cach_dung_khac_cua_mau():
    def border(tag):
        return parse_xml(f'<w:{tag} {nsdecls("w")}>' + "".join(f'<w:{b} w:val="single" w:sz="4" w:space="1" w:color="auto"/>'
                                                              for b in ("top", "left", "bottom", "right")) + f"</w:{tag}>")

    def vien_doan(d):
        d.paragraphs[-1]._p.get_or_add_pPr().insert_element_before(border("pBdr"), "w:shd", "w:spacing", "w:ind", "w:jc")

    def o_bang(style):
        def make(d):
            t = d.add_table(rows=1, cols=2, style=style)
            ws.math(t.rows[0].cells[0].paragraphs[0], "y = a + b")
            t.rows[0].cells[1].text = "(1)"
        return make

    def can_trai_ca_tep(d):  # công thức không ghi kiểu căn thì Word theo defJc của tệp, bỏ qua căn lề của đoạn (đo trên Word 16)
        s = d.settings.element
        for e in s.findall(qn("m:mathPr")):
            s.remove(e)
        s.append(parse_xml(f'<m:mathPr {nsdecls("m")}><m:defJc m:val="left"/></m:mathPr>'))
        ws.math(d.add_paragraph(), "y = a + b")
        d.paragraphs[-1].alignment = 1
    for name, mau, k in (("viền đoạn", school(dict(align="left"), prepare=vien_doan), LEFT_BOX),
                         ("viền từ style của bảng", school(prepare=o_bang("Table Grid")), dict(box=True)),
                         ("bảng không viền", school(prepare=o_bang("Normal Table")), PLAIN),
                         ("căn trái theo tệp", school(prepare=can_trai_ca_tep), dict(align="left"))):
        assert not against(mau, **k), (name, against(mau, **k))
        other = dict(k, align="center" if k.get("align") else "left")
        assert len(against(mau, **other)) == 1, (name, "phải báo khi khác", against(mau, **other))


def body_xml(d):
    """XML của từng phần tử trong thân bài, để so trước và sau khi chèn."""
    return [etree.tostring(e) for e in d.element.body]


LEADS = ("Độ chính xác được tính theo công thức sau:", "Độ chính xác được xác định theo biểu thức dưới đây.")


def m22_chen_cuoi_tep():
    for lead in LEADS:  # câu dẫn kết bằng dấu gì cũng được giữ cùng trang với công thức
        for k in ({}, dict(number="1.1", label="a")):
            d = new()
            ws.paragraph(d, "Đoạn đứng trước câu dẫn, không liên quan tới công thức.")
            ws.paragraph(d, lead)
            before = body_xml(d)
            ws.equation(d, SCORE, **k)
            after = body_xml(d)
            assert d.paragraphs[2].text == lead and d.paragraphs[2].paragraph_format.keep_with_next, (lead, k)
            assert [i for i, x in enumerate(before[:-1]) if after[i] != x] == [2], (lead, k)  # chỉ câu dẫn đổi


def m23_chen_giua_tep():
    for lead in LEADS:
        for k in ({}, dict(number="1.1", label="a"), dict(align="left", box=True)):
            d = new()
            ws.paragraph(d, "Đoạn đứng trước câu dẫn.")
            p = ws.paragraph(d, lead)
            ws.paragraph(d, "Trong đó r là điểm gốc.")
            ws.table(d, [["Mốc", "Điểm"], ["A", "1"]], caption="Bảng 1.1. Các mốc")
            ws.paragraph(d, "Đoạn cuối cùng của tài liệu.")
            before = body_xml(d)
            got = ws.equation(d, SCORE, after=p, **k)
            after = body_xml(d)
            assert p.paragraph_format.keep_with_next, (lead, k)
            assert after[:2] == before[:2] and after[4:] == before[3:], (lead, k)  # chỉ câu dẫn đổi, thêm đúng một phần tử
            made = d.element.body[3]
            assert got._p is made or got._p in list(made.iter(qn("w:p"))), (lead, k)
            assert cd.math_text(made.find(f".//{M}oMath")).startswith("s=s_1"), (lead, k)
            assert not found(d, "F14", "F10"), found(d)


def m24_chen_giua_phan_khac_kho():
    d = new()  # phần đầu trang dọc, phần sau trang ngang: công thức có số rộng theo phần chứa nó
    ws.paragraph(d, LEADS[0])
    p = d.paragraphs[-1]
    first = ws.text_width_cm(d.sections[0])
    s = d.add_section()
    s.page_width, s.page_height = s.page_height, s.page_width
    ws.paragraph(d, LEADS[1])
    q = d.paragraphs[-1]
    ws.paragraph(d, "Đoạn cuối của phần ngang.")
    last = ws.text_width_cm(d.sections[1])
    assert last - first > 5
    for lead, want in ((p, first), (q, last)):
        ws.equation(d, SCORE, number="1.1", after=lead)
        t = docx.table.Table(lead._p.getnext(), d)
        assert abs(sum(c.width.cm for c in t.columns) - want) < 0.1, ([c.width.cm for c in t.columns], want)


def m25_cong_thuc_lien_nhau():
    d = new()
    lead = ws.paragraph(d, "Với ")
    ws.math(lead, "Q > 0")
    lead.add_run(", hai đại lượng được tính như sau:")
    a = ws.equation(d, ["a = b"])
    ws.equation(d, ["c = d"])
    ws.equation(d, ["e = f"], after=a)
    # công thức đứng trước không phải câu dẫn: giữ cả chuỗi với nhau thì trang trước để trống
    assert [p.paragraph_format.keep_with_next for p in d.paragraphs[1:]] == [True, None, None, None]
    assert [cd.math_text(m) for m in d.element.body.iter(f"{M}oMath")] == ["Q>0", "a=b", "e=f", "c=d"]
    d = new()  # công thức có số nằm trong bảng: chèn sau nó là sau cả bảng, không phải vào trong ô
    a = ws.equation(d, ["a = b"], number="1.1")
    ws.paragraph(d, "Đoạn cuối.")
    ws.equation(d, ["c = d"], number="1.2", after=a)
    assert [e.tag for e in d.element.body][1:5] == [qn("w:tbl"), qn("w:tbl"), qn("w:p"), qn("w:sectPr")]
    assert not found(d, "F14"), found(d)


def dong_cung_dong():
    d = new()  # mẫu đặt giãn dòng cố định: equation() trả về dòng đơn, đoạn tự đặt thì nhắc
    d.styles["Normal"].paragraph_format.line_spacing = Pt(15)
    p = ws.equation(d, SCORE)
    assert p.paragraph_format.line_spacing == 1.0 and not found(d, "F14"), found(d)
    ws.math(d.add_paragraph(), *SCORE)
    one(d, "giãn dòng cố định")


def tren_pdf():
    d, pdf = new(), os.path.join(TMP, "ct.pdf")
    path = os.path.join(TMP, "ct.docx")
    d.save(path)
    if not pdf_of([[(200, "a = b")]], pdf):
        print("bỏ qua phần PDF của công thức: máy thiếu PyMuPDF hoặc font")
        return
    assert cd.formula_positions(pdf, path, math_font="") == []
    pdf_of([[(514, "a = b   ")]], pdf)
    assert cd.formula_positions(pdf, path, math_font="") == []  # chỉ dấu cách cuối dòng qua lề
    pdf_of([[(500, "a = b + c + d")]], pdf)
    got = cd.formula_positions(pdf, path, math_font="")
    assert len(got) == 1 and got[0][0] == "F14" and "lề phải" in got[0][1], got


def main():
    cases = [v for k, v in globals().items() if callable(v) and re.match(r"m\d\d_|dong_|tren_pdf", k)]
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
