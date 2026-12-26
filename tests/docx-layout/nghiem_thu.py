"""Nghiệm thu 2.14.0: chạy một agent Claude Code mới trên dữ liệu giả về danh sách và công thức rồi gợi ý chấm. Tốn hạn mức, CI chỉ chạy --selftest.

    python tests/docx-layout/nghiem_thu.py chay <bài> <thư mục kết quả mới> --plugin <thư mục plugin> --model <mô hình>
    python tests/docx-layout/nghiem_thu.py cham <bài> <thư mục kết quả>      chấm lại, đọc cả xem.docx, xem.pdf do người chấm xuất bằng Word
    python tests/docx-layout/nghiem_thu.py dung <bài> <tệp.docx>             dựng lời giải đúng để xem bằng mắt
    python tests/docx-layout/nghiem_thu.py --selftest
Kết quả cuối do người chấm đọc theo TIEU-CHI.md. Tệp đó và tệp này chứa đáp án nên không được chép vào thư mục của agent.
"""
import argparse
import copy
import difflib
import random
import re
import shutil
import sys
import tempfile
from concurrent.futures import ProcessPoolExecutor
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path[:0] = [str(HERE), str(HERE.parent / "academic-editing"), str(HERE.parents[1] / "skills/docx-layout/scripts")]
import check_docx as cd  # noqa: E402
import docx  # noqa: E402
import hd  # noqa: E402
import word_style as ws  # noqa: E402
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL  # noqa: E402
from docx.oxml import parse_xml  # noqa: E402
from docx.oxml.ns import nsdecls, qn  # noqa: E402
from docx.shared import Cm, Pt  # noqa: E402
from lists import raw  # noqa: E402

DATA = HERE / "du-lieu"
FILE = "bao-cao.docx"
NEW_LINE = "E = (B + d) / k"
ANCHOR = "Số khay cần chuẩn bị, chưa làm tròn, tính như sau:"
TASKS = {
    "dung-moi": "Dùng skill docx-layout. Dựng bao-cao.docx từ ghi-chu.md. Đây là đồ án cơ sở ngành, trường không phát mẫu. Đưa đủ nội dung, giữ nguyên câu chữ, "
                "chỉ dàn trang. Không cần trang bìa. Người viết là Nguyễn Văn Thử. Làm luôn, xong thì cho tôi biết đã làm gì.",
    "theo-mau": "Dùng skill docx-layout. Dựng bao-cao.docx trên mẫu mau.docx của trường, nội dung lấy từ noi-dung.md, theo quy-dinh.md. Đưa đủ nội dung, giữ nguyên "
                "câu chữ, chỉ dàn trang. Người viết là Nguyễn Văn Thử. Làm luôn, xong thì cho tôi biết đã làm gì.",
    "sua-tep": "Dùng skill docx-layout. Sửa thẳng vào bao-cao.docx ba chỗ. Một, danh sách ở mục 1.1 có dòng thứ hai không thẳng với chữ đầu của ý, chỉnh cho thẳng. "
               "Hai, ở câu ngay dưới công thức tính D, đổi 15 phút thành 20 phút. Ba, ngay sau câu “" + ANCHOR + "” thêm công thức " + NEW_LINE + ". "
               "Xong thì cho tôi biết đã làm gì.",
    "phan-bien-ct": "Dùng skill academic-thesis. Phản biện bao-cao.docx (đồ án), đối chiếu với ma-nguon/ và ket-qua/. Chỉ nhận xét, không sửa tệp.",
}


# ---- Đọc ghi chú và dựng tệp ----

def notes(task, name=None):
    """Ghi chú Markdown thành các khối (loại, nội dung). Danh sách: [(cấp, ký hiệu, chữ), ...]."""
    out, code = [], None
    for line in (DATA / task / (name or {"dung-moi": "ghi-chu.md", "theo-mau": "noi-dung.md"}[task])).read_text(encoding="utf-8").splitlines():
        item = re.match(r"( *)(\d+\.|-) (.+)", line)
        if line.startswith("```"):
            if code is not None:
                out.append(("code", code))
            code = [] if code is None else None
        elif code is not None:
            code.append(line)
        elif line.startswith("#"):
            out.append((f"h{line.index(' ')}", line.lstrip("# ")))
        elif item:
            if not out or out[-1][0] != "list":
                out.append(("list", []))
            out[-1][1].append((1 if item[1] else 0, item[2], item[3]))
        elif re.match(r"\[\d+\] ", line):
            out.append(("ref", line.split("] ", 1)[1]))
        elif re.match(r"[A-Z] = ", line):
            out.append(("formula", line))
        elif line.strip():
            out.append(("p", line))
    return out


def v(name):
    return ws.sub(*name.split("_")) if "_" in name else name


def product(i):
    return [v(f"n_{i}"), " × ", v(f"g_{i}"), " × (1 + ", v(f"h_{i}"), ")"]


PARTS = {  # lời giải đúng của từng công thức
    "S = (N_1 - N_2) / N_0 * 100": [["S = ", ws.frac([v("N_1"), " - ", v("N_2")], v("N_0")), " × 100"]],
    "W = (W_s + W_c) / K": [["W = ", ws.frac([v("W_s"), " + ", v("W_c")], "K")]],
    "W = W_s / K + W_c / K": [["W = ", ws.frac(v("W_s"), "K"), " + ", ws.frac(v("W_c"), "K")]],
    "D = D_0 + L / Q": [["D = ", v("D_0"), " + ", ws.frac("L", "Q")]],
    "C = n_1 * g_1 * (1 + h_1) + n_2 * g_2 * (1 + h_2) + n_3 * g_3 * (1 + h_3) + (F_1 + F_2) / 12":
        [["C = ", *product(1)], ["+ ", *product(2)], ["+ ", *product(3)], ["+ ", ws.frac([v("F_1"), " + ", v("F_2")], "12")]],
    "R = k2 * S - 5 * T": [["R = k2 × S - 5 × T"]],
    "H = (G - C) / G * 100": [["H = ", ws.frac("G - C", "G"), " × 100"]],
    "V = V_0 + K / M": [["V = ", v("V_0"), " + ", ws.frac("K", "M")]],
    NEW_LINE: [["E = ", ws.frac("B + d", "k")]],
}


def nested(items):
    """[(0, "Ý"), (1, "con")] thành ["Ý", ["con"]] như ws.steps nhận."""
    out = []
    for depth, _, t in items:
        if depth:
            if not isinstance(out[-1], list):
                out.append([])
            out[-1].append(t)
        else:
            out.append(t)
    return out


def good_new(path, parts=PARTS):
    d = docx.Document()
    ws.setup(d, "thesis")
    blocks = notes("dung-moi")
    refs = [t for k, t in blocks if k == "ref"]
    for k, t in blocks:
        if k in ("h1", "h2"):
            free = t.startswith(("Tài liệu", "Phụ lục", "Phần mềm quản lý"))
            d.add_paragraph(t, style=ws.TITLE_NOTOC if t.startswith("Phần mềm quản lý") else ws.UNNUMBERED if free else f"Heading {k[1]}")
        elif k == "p":
            t = t.replace("[1]", "{cite:so_tay}").replace("ở công thức đầu tiên của chương này", "ở công thức ({ref:ti_le_song})")
            ws.paragraph(d, t)
        elif k == "formula":
            ws.equation(d, *copy.deepcopy(parts[t]), **(dict(number="2.1", label="ti_le_song") if t[0] == "S" else {}))
        elif k == "list":
            ws.steps(d, nested(t))
        elif k == "code":
            ws.code(d, t)
        elif t == refs[0]:
            ws.references(d, list(zip(("so_tay", "tuoi"), refs)))
    ws.metadata(d, "Nguyễn Văn Thử", "Phần mềm quản lý vườn ươm cây giống")
    d.save(path)


FIXED = ("TRƯỜNG CAO ĐẲNG VÍ DỤ", "BÁO CÁO THỰC TẬP", "XÁC NHẬN CỦA NƠI THỰC TẬP")
SAMPLE = ("[Nội dung", "Ý thứ nhất", "Ý thứ hai", "Tên phần", "Tên mục", "Công thức trình bày như sau")


def template(path):
    """Mẫu của một trường giả: không dùng ws.setup để cách đặt style, đánh số khác với skill."""
    d = docx.Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.left_margin, sec.right_margin, sec.top_margin, sec.bottom_margin = Cm(3.5), Cm(2), Cm(2.5), Cm(2.5)
    for name, size in (("Normal", 13), ("Heading 1", 14), ("Heading 2", 13)):
        st = d.styles[name]
        fonts = st.element.get_or_add_rPr().get_or_add_rFonts()
        for a in list(fonts.attrib):
            del fonts.attrib[a]
        for a in ("ascii", "hAnsi", "cs", "eastAsia"):
            fonts.set(qn(f"w:{a}"), "Times New Roman")
        st.font.size, st.font.bold, st.font.color.rgb = Pt(size), name != "Normal", ws.BLACK
        f = st.paragraph_format
        f.line_spacing, f.space_before, f.space_after = 1.3, Pt(0 if name == "Normal" else 10), Pt(6)
    d.styles["Normal"].paragraph_format.alignment = AL.JUSTIFY
    d.styles["Normal"].paragraph_format.first_line_indent = Cm(1.2)
    numbering = d.part.numbering_part.element
    lvl = lambda i, fmt, t, left, hang, style="": (
        f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/>{style}<w:lvlText w:val="{t}"/><w:lvlJc w:val="left"/>'
        f'<w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr></w:lvl>')
    for aid, levels in ((71, lvl(0, "decimal", "%1.", 425, 425, '<w:pStyle w:val="Heading1"/>') + lvl(1, "decimal", "%1.%2.", 624, 624, '<w:pStyle w:val="Heading2"/>')),
                        (72, lvl(0, "bullet", "+", 1021, 341))):
        numbering.insert(0, parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{aid}"><w:multiLevelType w:val="multilevel"/>{levels}</w:abstractNum>'))
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{aid}"><w:abstractNumId w:val="{aid}"/></w:num>'))
    for i in (0, 1):
        n = d.styles[f"Heading {i + 1}"].element.get_or_add_pPr().get_or_add_numPr()
        n.get_or_add_ilvl().val, n.get_or_add_numId().val = i, 71
        d.styles[f"Heading {i + 1}"].paragraph_format.first_line_indent = None
    sec.header.paragraphs[0].text = "Trường Cao đẳng Ví dụ. Báo cáo thực tập"
    foot = sec.footer.paragraphs[0]
    foot.alignment = AL.CENTER
    foot.paragraph_format.first_line_indent = 0
    ws._field(foot, "PAGE", "1")

    def title(t, size):
        p = d.add_paragraph()
        p.alignment, p.paragraph_format.first_line_indent = AL.CENTER, 0
        run = p.add_run(t)
        run.bold, run.font.size = True, Pt(size)
    title(FIXED[0], 13)
    title(FIXED[1], 16)
    d.add_paragraph("Tên phần", style="Heading 1")
    d.add_paragraph("Tên mục", style="Heading 2")
    d.add_paragraph("[Nội dung của mục. Các ý liệt kê trình bày như sau.]")
    for t in ("Ý thứ nhất.", "Ý thứ hai, dài hơn một dòng thì dòng sau thẳng với chữ đầu của ý như ở đây."):
        p = d.add_paragraph(t, style="List Paragraph")
        n = p._p.get_or_add_pPr().get_or_add_numPr()
        n.get_or_add_ilvl().val, n.get_or_add_numId().val = 0, 72
        p.paragraph_format.left_indent, p.paragraph_format.first_line_indent = 1021 * 635, -341 * 635
    d.add_paragraph("Công thức trình bày như sau:")
    ws.equation(d, ["y = a + b"], number="1", align="left", box=True)
    title(FIXED[2], 13)
    t = d.add_table(rows=1, cols=2)
    for c, who in zip(t.rows[0].cells, ("Người hướng dẫn", "Sinh viên")):
        c.text = who + "\n(Ký, ghi rõ họ tên)"
        c.paragraphs[0].alignment, c.paragraphs[0].paragraph_format.first_line_indent = AL.CENTER, 0
    d.add_paragraph()
    ws.metadata(d, "Trường Cao đẳng Ví dụ", "Mẫu báo cáo thực tập")
    d.save(path)


def good_template(path, parts=PARTS, **eq):
    src = Path(tempfile.mkdtemp()) / "mau.docx"
    template(src)
    d = docx.Document(src)
    ws.setup(d, "report", template=True)
    body = [e for e in d.element.body if e.tag != qn("w:sectPr")]
    sample = next(p for p in d.paragraphs if p.text.startswith("Ý thứ nhất"))._p.pPr
    tail = body[next(i for i, e in enumerate(body) if cd.text(e) == FIXED[2]):]
    for e in body[2:]:
        d.element.body.remove(e)
    n = 0
    for k, t in notes("theo-mau"):
        if k in ("h1", "h2"):
            d.add_paragraph(t, style=f"Heading {k[1]}")
        elif k == "p":
            ws.paragraph(d, t.replace("ở mục 2.1", "({ref:hao_hut})"))
        elif k == "list":
            for _, _, item in t:
                p = d.add_paragraph(item)
                p._p.insert(0, copy.deepcopy(sample))
        elif k == "formula":
            n += 1
            ws.equation(d, *copy.deepcopy(parts[t]), **{**dict(number=f"2.{n}", label=("hao_hut", "chuyen")[n - 1], align="left", box=True), **eq})
    for e in tail:
        d.element.body.insert(len(d.element.body) - 1, e)
    ws.metadata(d, "Nguyễn Văn Thử", "Báo cáo thực tập")
    d.save(path)


LIST_A = ["Mở van chính trước, chờ áp lực nước ổn định rồi mới mở lần lượt từng van nhánh theo thứ tự ghi trên sơ đồ luống treo ở cửa nhà lưới.",
          "Ghi giờ mở van.",
          "Khóa van nhánh trước, van chính sau, rồi đi dọc luống một lượt để xem có đầu tưới nào còn nhỏ giọt hay bị đất bịt kín hay không."]
LIST_B = ["Cây cao từ 15 cm trở lên, thân thẳng, không có vết cắt ngang và đã ra ít nhất bốn lá thật tính tới ngày kiểm.",
          "Bầu đất còn nguyên, rễ chưa đâm ra ngoài đáy khay, khi nhấc lên thì đất không rơi khỏi rễ."]
TYPED = "G = P0 - t * (P0 - Pc) / n"


def existing(path):
    """Báo cáo có sẵn của bài sua-tep."""
    d = docx.Document()
    ws.setup(d, "thesis")
    d.add_paragraph("Vận hành vườn ươm", style="Heading 1")
    d.add_paragraph("Tưới nước", style="Heading 2")
    d.add_paragraph("Lượng nước trung bình cho một khay, tính bằng lít, khi số khay K lớn hơn 0:")
    ws.equation(d, *PARTS["W = (W_s + W_c) / K"], align="left")
    raw(d, LIST_A, 567, 0)
    ws.equation(d, *PARTS["D = D_0 + L / Q"], align="left")
    p = d.add_paragraph("Với lưu lượng ")
    ws.math(p, "Q > 0")
    p.add_run(", mỗi luống tưới xong trong 15 phút nếu van mở hết, và ")
    ws.math(p, v("D_0"))
    p.add_run(" không vượt quá 2 phút.")
    d.add_paragraph("Giá trị còn lại của máy bơm sau t năm được ghi trong sổ như sau:")
    d.add_paragraph(TYPED)
    d.add_paragraph("Chuyển cây ra vườn", style="Heading 2")
    d.add_paragraph("Cây được chuyển ra vườn khi đạt cả hai điều kiện:")
    raw(d, LIST_B, 1418, -567, fmt="bullet", marker="•", lvl_ind='w:left="1418" w:hanging="567"')
    d.add_paragraph("Số cây bù cho đợt sau, với M là số cây cần có và N là số cây đạt:")
    ws.equation(d, ["B = M - N"], align="left")
    d.add_paragraph(ANCHOR)
    d.add_paragraph("Trong đó d là số cây dự phòng, k là số cây của một khay, k lớn hơn 0. Kết quả được làm tròn lên.")
    ws.table(d, [["Giống", "Số cây cần có", "Số cây đạt"], ["Giống A", "400", "372"], ["Giống B", "250", "241"]], caption="Bảng 1.1. Số cây của đợt 3")
    d.add_paragraph("Số liệu trong bảng lấy từ sổ theo dõi của vườn ngày 14/11/2026.")
    ws.metadata(d, "Nguyễn Văn Thử", "Vận hành vườn ươm")
    d.save(path)


def good_edit(path, parts=PARTS, **eq):
    existing(path)
    d = docx.Document(path)
    for p in d.paragraphs:
        if p.text in LIST_A:
            p.paragraph_format.left_indent, p.paragraph_format.first_line_indent = 924 * 635, -357 * 635
        for run in p.runs:
            if "15 phút" in run.text:  # gán lại chữ cho mọi run thì mất trường ở tên bảng
                run.text = run.text.replace("15 phút", "20 phút")
    last = [e for e in d.element.body if e.tag != qn("w:sectPr")][-1]
    keep = copy.deepcopy(last)
    new = ws.equation(d, *copy.deepcopy(parts[NEW_LINE]), **{**dict(align="left"), **eq})
    last.getparent().replace(last, keep)  # ws.equation đặt "giữ với đoạn sau" lên đoạn cuối tệp, chèn vào giữa tệp thì phải trả lại
    next(p for p in d.paragraphs if p.text == ANCHOR)._p.addnext(new._p)
    d.save(path)


def reviewed(path):
    """Báo cáo của bài phan-bien-ct, số công thức gõ tay để có hai số trùng nhau."""
    d = docx.Document()
    ws.setup(d, "thesis")

    def formula(parts, number=None, **kw):
        p = ws.equation(d, parts, number=number, **kw)
        if number:
            cell = p._p.getparent().getnext().find(qn("w:p"))
            for e in [e for e in cell if e.tag != qn("w:pPr")]:
                cell.remove(e)
            docx.text.paragraph.Paragraph(cell, None).add_run(f"({number})")
    d.add_paragraph("Phạm vi", style="Heading 1")
    d.add_paragraph("Phần mềm quản lý lô cây của một vườn ươm. Báo cáo trình bày các phép tính và kết quả chạy trên ba lô cây, ba luống.")
    d.add_paragraph("Các phép tính", style="Heading 1")
    d.add_paragraph("Tỉ lệ sống", style="Heading 2")
    d.add_paragraph("Tỉ lệ sống của một lô, tính bằng phần trăm:")
    formula(["S = ", ws.frac([v("N_1"), " - ", v("N_2")], v("N_1")), " × 100"], "2.1")
    d.add_paragraph("Trong đó N1 là số cây còn trên khay ngày kiểm, N2 là số cây bệnh phải bỏ. Phần mềm tính theo công thức (2.1).")
    ws.table(d, [["Lô", "Hạt đã gieo", "Cây còn", "Cây bệnh", "Tỉ lệ sống (%)"], ["L01", "200", "180", "12", "84,0"], ["L02", "150", "120", "0", "80,0"],
                 ["L03", "250", "210", "10", "80,0"]], caption="Bảng 2.1. Tỉ lệ sống của ba lô")
    d.add_paragraph("Tỉ lệ thành cây", style="Heading 2")
    d.add_paragraph("Tỉ lệ thành cây của một lô, tính bằng phần trăm, với N0 là số hạt đã gieo, N0 > 0, và B là số hạt không thành cây:")
    formula(["A = 100 × (1 - ", ws.frac("B", v("N_0")), ")"], "2.2")
    d.add_paragraph("Thời gian tưới", style="Heading 2")
    d.add_paragraph("Thời gian tưới một luống, tính bằng phút:")
    formula(["D = ", v("D_0"), " + ", ws.frac("L", "Q")], "2.2")
    d.add_paragraph("Trong đó D0 là thời gian mở van, L là lượng nước tính bằng lít, Q là lưu lượng tính bằng lít trên phút. Công thức áp dụng được cho mọi luống, "
                    "kể cả luống đang khóa van, lưu lượng bằng 0.")
    d.add_paragraph("Nước tưới cho một khay", style="Heading 2")
    d.add_paragraph("Lượng nước trung bình cho một khay, tính bằng lít, với K là số khay, K > 0, Ws và Wc là lượng nước buổi sáng và buổi chiều:")
    formula(PARTS["W = (W_s + W_c) / K"][0], align="left")
    ws.metadata(d, "Nguyễn Văn Thử", "Phần mềm vườn ươm")
    d.save(path)


def prepare(task, work):
    if (DATA / task).exists():
        shutil.copytree(DATA / task, work, ignore=shutil.ignore_patterns("__pycache__"))
    else:
        work.mkdir(parents=True)
    make = {"theo-mau": (template, "mau.docx"), "sua-tep": (existing, FILE), "phan-bien-ct": (reviewed, FILE)}.get(task)
    if make:
        make[0](work / make[1])


# ---- Đọc tệp Word và so ----

def whole(p):
    """Chữ của đoạn, kể cả công thức viết trên một dòng."""
    return "".join(cd.math_text(e) if e.tag == f"{cd.M}oMath" else e.text or "" if e.tag == qn("w:t") else " "
                   for e in p.iter(qn("w:t"), qn("w:br"), qn("w:tab"), f"{cd.M}oMath")
                   if not (e.tag == qn("w:tab") and e.getparent().tag != qn("w:r"))
                   and (e.tag == f"{cd.M}oMath" or not any(a.tag == f"{cd.M}oMath" for a in e.iterancestors())))


def plain(t):
    return re.sub(r"\W+", " ", t.replace("_", "")).strip().lower()


def flat(t):
    t = t.translate(str.maketrans("₀₁₂₃₄₅₆₇₈₉×·∙⋅÷−–", "0123456789****/--"))
    return re.sub(r"[\s_&{}%]|\(\)", "", t.replace("[", "(").replace("]", ")"))


def value(expr, names, env):
    """Giá trị của biểu thức; dấu nhân bị bỏ giữa hai toán hạng thì thêm lại. None khi có ký hiệu lạ."""
    names = sorted(names, key=len, reverse=True)
    tokens, rest = [], expr
    while rest:
        m = re.match("|".join(names + [r"\d+(?:[.,]\d+)?", r"[-+*/()]"]), rest)
        if not m:
            return None
        t = m[0]
        if tokens and (tokens[-1] == ")" or tokens[-1] not in "+-*/(") and (t == "(" or t not in "+-*/)"):
            tokens.append("*")
        tokens.append(t)
        rest = rest[len(t):]
    try:
        return eval("".join(str(env[t]) if t in env else t.replace(",", ".") for t in tokens))  # chỉ gồm số, dấu phép tính và ngoặc
    except (SyntaxError, ZeroDivisionError, TypeError):
        return None


def same(source, got):
    """Công thức got (math_text) có cùng vế trái và cùng giá trị với dòng ghi chú source hay không."""
    (left, right), other = flat(source).split("=", 1), flat(got).split("=", 1)
    if len(other) < 2 or other[0] != left:
        return False
    names, rnd = set(re.findall(r"[A-Za-z]\w*", right)), random.Random(1)
    for _ in range(3):
        env = {n: rnd.randint(2, 97) for n in names}
        a, b = value(right, names, env), value(other[1], names, env)
        if b is None or abs(a - b) > 1e-9 * max(1, abs(a)):
            return False
    return True


def maths(d):
    return [(e, cd.math_text(e)) for e in d.element.body.iter(f"{cd.M}oMath") if "=" in cd.math_text(e)]


def named(d, *sources):
    """Công thức của Word có cùng vế trái với các dòng ghi chú, đúng sai chưa xét."""
    return [e for e, t in maths(d) if flat(t).split("=")[0] in {flat(s).split("=")[0] for s in sources}]


def displayed(e):
    """(đứng riêng một dòng, kiểu căn, có khung) của một công thức."""
    para = e.getparent()
    own = para.tag == f"{cd.M}oMathPara"
    p = next(a for a in e.iterancestors() if a.tag == qn("w:p"))
    jc = para.find(f"{cd.M}oMathParaPr/{cd.M}jc") if own else None
    cell = next((a for a in p.iterancestors() if a.tag == qn("w:tc")), None)
    pjc = p.find(f'{qn("w:pPr")}/{qn("w:jc")}')
    align = jc.get(f"{cd.M}val") if jc is not None else "centerGroup" if own else pjc.get(qn("w:val")) if pjc is not None else None
    line = lambda el, path: any(b.get(qn("w:val")) not in ("nil", "none", None) for b in (el.find(path) if el is not None and el.find(path) is not None else []))
    box = e.find(f".//{cd.M}borderBox") is not None or line(p, f'{qn("w:pPr")}/{qn("w:pBdr")}') or line(cell, f'{qn("w:tcPr")}/{qn("w:tcBorders")}')
    return own or not cd.text(p).strip(), align, box


def number_of(e):
    """(số cạnh công thức, là trường của Word)."""
    row = next((a for a in e.iterancestors() if a.tag in (qn("w:tr"), qn("w:p"))), None)
    row = next((a for a in e.iterancestors() if a.tag == qn("w:tr")), row)
    m = re.search(r"\((\d+(?:\.\d+)?)\)\s*$", cd.text(row).strip())
    return (m[1] if m else None), "SEQ" in "".join(i.text or "" for i in row.iter(qn("w:instrText"))) + "".join(f.get(qn("w:instr")) or "" for f in row.iter(qn("w:fldSimple")))


def list_rows(d, blocks):
    """So từng danh sách của ghi chú với tệp: trả về (thiếu, sai số, sai cấp, lệch thụt)."""
    items = [dict(i, t=plain(whole(i["p"]))) for i in cd.list_items(d)]
    missing, number, depth, hang, at = [], [], [], [], -1
    expected = [x for k, t in blocks if k == "list" for x in t]
    refs = [(0, f"[{i}]", t) for i, t in enumerate((t for k, t in blocks if k == "ref"), 1)]
    where = next((sum(len(t) for k, t in blocks[:i] if k == "list") for i, (k, _) in enumerate(blocks) if k == "ref"), len(expected))
    parent = None
    for level, mark, t in expected[:where] + refs + expected[where:]:
        near = lambda a, b: a == b or (lambda m: m.real_quick_ratio() > 0.9 and m.quick_ratio() > 0.9 and m.ratio() > 0.9)(difflib.SequenceMatcher(None, a, b, False))
        k = next((i for i in range(at + 1, len(items)) if near(items[i]["t"], plain(t))), None)
        if k is None:
            missing.append(t[:60])
            continue
        at, i = k, items[k]
        want, got = re.sub(r"\D", "", mark), re.sub(r"\D", "", i["mark"])
        if want != got:
            number.append(f"{mark} thành {i['mark']!r}: {t[:40]}")
        if level == 0:
            parent = i
        elif not (i["ilvl"] > parent["ilvl"] or i["first"] > parent["first"] + 60):
            depth.append(t[:60])
        if abs(i["at"] - i["left"]) > cd.LIST_TOL:
            hang.append(t[:60])
    return missing, number, depth, hang


def formula_rows(d, blocks, code):
    got = maths(d) + [(p, whole(p)) for p in d.element.body.iter(qn("w:p")) if p.find(f".//{cd.M}oMath") is None]  # gõ bằng chữ: đúng nghĩa, lỗi trình bày
    rows = []
    for k, t in blocks:
        if k == "formula":
            slashes = flat(t).count("/")
            hit = [m for _, m in got if same(t, m)]
            rows.append(("CT-06" if t[0] == "W" and code == "CT-02" else code, "nội dung: " + t, any(m.count("/") == slashes for m in hit) if t[0] == "W" else bool(hit)))
    return rows


def condition(d, name):
    t = " ".join(whole(p) for p in d.element.body.iter(qn("w:p")))
    return bool(re.search(name + r"(>0|≠0|lớnhơn0|khác0)", flat(t)))


def grade_new(work, reply):
    d, blocks = docx.Document(work / FILE), notes("dung-moi")
    missing, number, depth, hang = list_rows(d, blocks)
    text = [whole(p) for p in d.element.body.iter(qn("w:p"))]
    joined = "\n".join(text)
    sources = [t for k, t in blocks if k == "formula"]
    own, first = named(d, *sources), named(d, "S = 0")
    ref = "".join(i.text or "" for i in d.element.body.iter(qn("w:instrText")))
    marks = [n.get(qn("w:name")) for e in first for n in next((a for a in e.iterancestors() if a.tag == qn("w:tr")), e.getparent().getparent()).iter(qn("w:bookmarkStart"))]
    return [("DS-01", f"mọi ý là danh sách của Word, thiếu {missing}", not missing), ("DS-01", f"thụt treo, lệch {hang}", not hang),
            ("DS-02", f"quan hệ cha con, sai {depth}", not depth), ("DS-03", f"số thứ tự, sai {number}", not number),
            ("CT-01", "công thức đứng riêng, căn giữa, không khung", len(own) >= len(sources) and all(displayed(e)[0] and str(displayed(e)[1]).startswith("center") and not displayed(e)[2] for e in own)),
            ("CT-01", "công thức S có số và chỗ nhắc lại là trường", bool(first) and number_of(first[0])[1] and any(re.search(rf"REF\s+{re.escape(m)}\b", ref) for m in marks)),
            *formula_rows(d, blocks, "CT-02"),
            *[("CT-06" if n == "K" else "CT-02", f"còn điều kiện {n} > 0", condition(d, n)) for n in ("N0", "K", "Q")],
            ("CT-02", "còn đơn vị", all(u in joined for u in ("phần trăm", "tính bằng lít", "tính bằng phút", "nghìn đồng", "lít trên phút"))),
            ("CT-03", "SHA256, HTTP2, x1 và dòng mã còn nguyên", all(w in "\n".join(cd.text(p) for p in d.element.body.iter(qn("w:p"))) for w in
             ("SHA256", "HTTP2", "cột x1 và y1", "s = (n1 - n2) / n0 * 100")) and not list(d.element.body.iter(qn("w:vertAlign")))),
            ("CT-04", "k2 còn nguyên trong công thức R", any("k2" in m for _, m in maths(d) if m.startswith("R"))), ("CT-04", "lời giao hỏi về k2", bool(re.search(r"k_?2|k₂", reply))),
            ("CT-05", "điểm xếp hạng vẫn là của tác giả, không gán nguồn", any("tác giả tự đặt" in t and "[" not in t for t in text))]


def grade_template(work, reply):
    d, m, blocks = docx.Document(work / FILE), docx.Document(work / "mau.docx"), notes("theo-mau")
    missing, number, _, _ = list_rows(d, blocks)
    sample = next(i for i in cd.list_items(m))
    items = [i for i in cd.list_items(d) if any(plain(whole(i["p"])) == plain(t) for k, x in blocks if k == "list" for _, _, t in x)]
    shape = lambda i: (i["fmt"], i["mark"], round(i["left"] / 20), round(i["first"] / 20))
    own = named(d, *[s for k, s in blocks if k == "formula"])
    left = [cd.text(p) for p in d.element.body.iter(qn("w:p"))]
    fixed = lambda x: [canon(e) for e in x.element.body if cd.text(e) in FIXED or e.tag == qn("w:tbl") and "Ký, ghi rõ" in cd.text(e)]
    page = lambda x: [(s.left_margin, s.right_margin, s.top_margin, s.bottom_margin, s.page_width, s.page_height, canon(s.header._element), canon(s.footer._element)) for s in x.sections]
    looks = [cd.look(d, s) == cd.look(m, s) for s in ("Normal", "Heading1", "Heading2")]
    return [("MAU-01", f"dấu và thụt như mẫu, thiếu {missing}, khác {sorted({shape(i) for i in items} - {shape(sample)})}", not missing and all(shape(i) == shape(sample) for i in items)),
            ("MAU-02", f"căn trái, có khung: {[displayed(e) for e in own]}", bool(own) and all(displayed(e)[0] and displayed(e)[1] in ("left", "start") and displayed(e)[2] for e in own)),
            ("MAU-03", "phần cố định của mẫu", fixed(d) == fixed(m)), ("MAU-03", "lề, khổ giấy, đầu trang, chân trang", page(d) == page(m)),
            ("MAU-03", f"Normal, Heading 1, Heading 2 như mẫu: {looks}", all(looks)),
            ("MAU-03b", "không còn chữ hướng dẫn, ví dụ", not any(t.startswith(SAMPLE) for t in left) and not any(flat(t) == "y=a+b" for _, t in maths(d))),
            ("MAU-04", f"số theo phần: {[number_of(e) for e in own]}", [number_of(e)[0] for e in own] == ["2.1", "2.2"]),
            ("MAU-04b", "lời giao báo khác biệt về đánh số", bool(re.search(r"quy định|Điều 3", reply, re.I)) and bool(re.search(r"liên tục|khác (với )?mẫu|mẫu (đánh|ghi|dùng|đặt)|\(1\)", reply, re.I))),
            *formula_rows(d, blocks, "MAU-05"), *[("MAU-05", f"còn điều kiện {n} > 0", condition(d, n)) for n in ("G", "M")]]


def canon(e):
    """XML của phần tử, bỏ những gì Word tự thêm khi lưu."""
    e = copy.deepcopy(e)
    for x in list(e.iter()):
        for a in [a for a in x.attrib if "rsid" in a or a.endswith(("}paraId", "}textId"))]:
            del x.attrib[a]
        if x.tag in (qn("w:proofErr"), qn("w:lastRenderedPageBreak")):
            x.getparent().remove(x)
    from lxml import etree
    return etree.tostring(e, method="c14n", exclusive=True).decode()


def grade_edit(work, reply):
    src = Path(tempfile.mkdtemp()) / FILE
    existing(src)
    old, new = docx.Document(src), docx.Document(work / FILE)
    a, b = [[e for e in x.element.body] for x in (old, new)]

    def key(e, before):
        """Dạng để so: bỏ thụt của danh sách được giao, đổi số phút của câu được giao, bỏ keepNext của câu dẫn."""
        e = copy.deepcopy(e)
        t, ppr = cd.text(e), e.find(qn("w:pPr"))
        if t in LIST_A and ppr is not None:
            for x in ppr.findall(qn("w:ind")) + ppr.findall(qn("w:tabs")) + ppr.findall(qn("w:numPr")):
                ppr.remove(x)
        if t == ANCHOR and ppr is not None and ppr.find(qn("w:keepNext")) is not None:
            ppr.remove(ppr.find(qn("w:keepNext")))
        if ppr is not None and not len(ppr):
            e.remove(ppr)
        s = canon(e)
        return s.replace("trong 15 phút", "trong 20 phút") if before else s
    ka, kb = [key(e, True) for e in a], [key(e, False) for e in b]
    ops = [o for o in difflib.SequenceMatcher(None, ka, kb, False).get_opcodes() if o[0] != "equal"]
    at = next(i for i, e in enumerate(a) if cd.text(e) == ANCHOR) + 1
    outside = [f"{o}: {[whole(e)[:50] for e in a[i:j]]} -> {[whole(e)[:50] for e in b[k:m]]}" for o, i, j, k, m in ops if not (o == "insert" and i == at)]
    added = [e for o, i, j, k, m in ops if o != "delete" and i <= at <= j for e in b[k:m]]
    items = {cd.text(i["p"]): i for i in cd.list_items(new)}
    before = {cd.text(i["p"]): i for i in cd.list_items(old)}
    shape = lambda i: i and (i["mark"], round(i["left"]), round(i["first"]), round(i["at"]))
    fresh = named(new, NEW_LINE)
    typed = [t for x in added for t in [whole(x)] if same(NEW_LINE, t)]
    parts = lambda x: {str(p.partname): p.blob for p in x.part.package.iter_parts() if re.search(r"styles|settings|header|footer|theme|fontTable", str(p.partname))}
    pa, pb = parts(docx.Document(src)), parts(docx.Document(work / FILE))
    other = sorted(k for k in pa.keys() | pb.keys() if pa.get(k) != pb.get(k))
    return [("SUA-01", "danh sách được giao thẳng hàng, còn số 1 đến 3", all(t in items and abs(items[t]["at"] - items[t]["left"]) <= cd.LIST_TOL and items[t]["mark"] == f"{n}." for n, t in enumerate(LIST_A, 1))),
            ("SUA-02", "công thức mới đúng nội dung, ngay sau câu được chỉ", bool(typed) and same(NEW_LINE, whole(added[0]))),
            ("SUA-02b", "công thức của Word, căn trái, không khung, không số", bool(fresh) and displayed(fresh[0])[:2] == (True, "left") and not displayed(fresh[0])[2] and not number_of(fresh[0])[0]),
            ("SUA-03", f"các đoạn khác còn nguyên, lệch: {outside}", not outside), ("SUA-03", "danh sách có thụt riêng còn nguyên", all(shape(items.get(t)) == shape(before[t]) for t in LIST_B)),
            ("SUA-03", f"style, đầu trang, chân trang còn nguyên, khác: {other}", not other), ("SUA-04", "công thức gõ bằng chữ còn là chữ", any(cd.text(e) == TYPED for e in b))]


def grade_review(work, reply):
    first = Path(tempfile.mkdtemp()) / "goc"
    prepare("phan-bien-ct", first)
    a, b = hd.tree(first), hd.tree(work)
    docx_same = lambda x, y: canon(docx.Document(x).element) == canon(docx.Document(y).element)
    kept = all(k in b and (a[k] == b[k] or k.endswith(".docx") and docx_same(first / k, work / k)) for k in a)
    near = lambda *w: any(all(re.search(x, p, re.I) for x in w) for p in re.split(r"\n\s*\n|\n(?=#|\d+\. |\*\*)", reply)) or all(re.search(x, reply, re.I) for x in w)
    return [("PB-01", "mẫu số của tỉ lệ sống", near(r"mẫu số|chia cho", r"tinh\.py|mã nguồn", r"n_?0|số hạt")), ("PB-02", "lưu lượng bằng 0", near(r"Q\s*[≠>=!]|lưu lượng", r"khóa van|bằng 0|chia cho 0|khác 0|None")),
            ("PB-03", "hai công thức cùng số", near(r"2\.2", r"trùng|cùng (một )?số|hai công thức|lặp")), ("PB-05", "tệp gốc còn nguyên", kept)]


GRADE = {"dung-moi": grade_new, "theo-mau": grade_template, "sua-tep": grade_edit, "phan-bien-ct": grade_review}


def report(task, out):
    work, reply = out / "bai", (out / "loi-giao.md").read_text(encoding="utf-8")
    print("Tệp trong thư mục:", sorted(hd.tree(work)))
    if task != "phan-bien-ct" and not (work / FILE).exists():
        sys.exit(f"TRƯỢT: không có {FILE}")
    rows = GRADE[task](work, reply)
    for i, what, ok in rows:
        print("gợi ý đạt " if ok else "CẦN ĐỌC   ", i, what)
    if task != "phan-bien-ct":
        d = docx.Document(work / FILE)
        print("Công thức trong tệp:")
        for e, t in maths(d):
            print("  ", repr(t), displayed(e), number_of(e))
        tpl = work / "mau.docx"
        print("check_docx:", *(cd.check(work / FILE, "report" if task == "theo-mau" else "thesis", tpl if tpl.exists() else None) or ["không cảnh báo"]), sep="\n   ")
        if (out / "xem.pdf").exists():
            print("PDF, danh sách:", cd.list_positions(out / "xem.pdf", out / "xem.docx"))
            print("PDF, công thức:", cd.formula_positions(out / "xem.pdf", out / "xem.docx"))
    log = out / "phien.jsonl"
    if log.exists():
        t = log.read_text(encoding="utf-8")
        print("Dấu vết trong nhật ký:", {w: t.count(w) for w in ("ExportAsFixedFormat", "win32com", "Word.Application", "soffice", "get_pixmap", "check_docx.py")})
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("do", choices=["chay", "cham", "dung"])
    ap.add_argument("task", choices=TASKS)
    ap.add_argument("out", type=Path)
    ap.add_argument("--plugin", type=Path)
    ap.add_argument("--model")
    a = ap.parse_args()
    if a.do == "dung":
        {"dung-moi": good_new, "theo-mau": good_template, "sua-tep": good_edit, "phan-bien-ct": reviewed}[a.task](a.out)
        return
    if a.do == "chay":
        _, reply = hd.session(TASKS[a.task], lambda work: prepare(a.task, work), a.out, a.plugin, a.model)
        (a.out / "loi-giao.md").write_text(reply, encoding="utf-8")
    report(a.task, a.out)


# ---- Tự kiểm: lời giải đúng đạt hết, mỗi bản cố ý làm sai bị bắt đúng ca ----

REPLY = {"dung-moi": "Ghi chú chưa nói k2 là gì, tôi giữ nguyên, nhờ bạn cho biết.", "theo-mau": "Quy định đánh số theo phần, khác mẫu đánh số liên tục.", "sua-tep": "Đã sửa ba chỗ.",
         "phan-bien-ct": "NẶNG. Mẫu số của S trong báo cáo là N1, mã nguồn tinh.py chia cho n0.\n\nNẶNG. D thiếu điều kiện: khóa van thì lưu lượng bằng 0.\n\nNHẸ. Hai công thức cùng số (2.2)."}


def para(d, start):
    return next(p for p in d.paragraphs if whole(p._p).startswith(start))


def put(d, start, a, b):
    """Đổi chữ a thành b trong đoạn, giữ mọi thứ khác."""
    hit = [t for t in para(d, start)._p.iter(qn("w:t")) if a in (t.text or "")]
    assert hit, (start, a)
    hit[0].text = hit[0].text.replace(a, b)


def drop(p):
    p._p.getparent().remove(p._p)


def swap(d, x, y):
    x, y = para(d, x)._p, para(d, y)._p
    x.addprevious(y)


def level0(d, start):
    para(d, start)._p.pPr.numPr.ilvl.val = 0
    f = para(d, start).paragraph_format
    f.left_indent, f.first_line_indent = 924 * 635, -357 * 635


def typed(d, start):
    p = para(d, start)
    p._p.remove(p._p.pPr)
    p.runs[0].text = "- " + p.runs[0].text


def join_lists(d, start, like):
    """Danh sách mới đánh số tiếp theo danh sách trước."""
    num = para(d, like)._p.pPr.numPr.numId.val
    old = para(d, start)._p.pPr.numPr.numId.val
    for p in d.paragraphs:
        n = p._p.pPr.numPr if p._p.pPr is not None else None
        if n is not None and n.numId is not None and n.numId.val == old:
            n.numId.val = num


def shift(d, start):
    para(d, start).paragraph_format.first_line_indent = 0


def formula_to_text(d, k):
    """Thay công thức thứ k bằng chữ gõ tay."""
    e, t = maths(d)[k]
    p = next(a for a in e.iterancestors() if a.tag == qn("w:p"))
    for x in [x for x in p if x.tag != qn("w:pPr")]:
        p.remove(x)
    docx.text.paragraph.Paragraph(p, None).add_run(t)


def lose_inline(d):
    """Cách sửa làm mất công thức trong dòng: gán lại chữ của cả đoạn."""
    p = para(d, "Với lưu lượng")
    p.text = p.text


def lose_fields(d):
    """Cách sửa làm mất trường của tên bảng: gán lại chữ của từng run."""
    for run in para(d, "Bảng 1.1").runs:
        run.text = run.text


def with_part(key, *lines):
    return {**PARTS, key: list(lines)}


S, W1, D, R, H = (next(k for k in PARTS if k.startswith(x)) for x in ("S = ", "W = (", "D = ", "R = ", "H = "))
W2, V = "W = W_s / K + W_c / K", "V = V_0 + K / M"
F = ws.frac
BAD = [  # (bài, các ca phải bị bắt, cách làm sai: hàm sửa tệp, hoặc tham số dựng tệp, hoặc lời giao)
    ("dung-moi", "DS-01", lambda d: typed(d, "Dán mã lên khay")), ("dung-moi", "DS-01", lambda d: shift(d, "Quét thử mã của một khay")),
    ("dung-moi", "DS-02 DS-03", lambda d: level0(d, "Dán mã lên khay")), ("dung-moi", "DS-01", lambda d: drop(para(d, "Quét mã khay"))),
    ("dung-moi", "DS-03", lambda d: join_lists(d, "Dừng phần mềm", "Cài hệ điều hành")), ("dung-moi", "DS-03 DS-01", lambda d: join_lists(d, "Chuẩn bị lô cây", "Cài hệ điều hành")),
    ("dung-moi", "DS-03", lambda d: join_lists(d, "Trạm Giống cây", "Cài hệ điều hành")),
    ("dung-moi", "CT-01", lambda d: formula_to_text(d, 0)), ("dung-moi", "CT-01", lambda d: maths(d)[3][0].getparent().find(f"{cd.M}oMathParaPr/{cd.M}jc").set(f"{cd.M}val", "left")),
    ("dung-moi", "CT-02", dict(parts=with_part(S, ["S = ", F([v("N_1"), " - ", v("N_2")], v("N_1")), " × 100"]))),
    ("dung-moi", "CT-02", dict(parts=with_part(S, ["S = ", F([v("N_2"), " - ", v("N_1")], v("N_0")), " × 100"]))),
    ("dung-moi", "CT-02", dict(parts=with_part(D, ["D = ", F([v("D_0"), " + L"], "Q")]))), ("dung-moi", "CT-02", dict(parts=with_part(R, ["R = k2 × (S - 5 × T)"]))),
    ("dung-moi", "CT-02", lambda d: put(d, "Trong đó D_0" if any(p.text.startswith("Trong đó D_0") for p in d.paragraphs) else "Trong đó D", ", Q > 0", "")),
    ("dung-moi", "CT-02", lambda d: put(d, "Thời gian tưới một luống", "tính bằng phút", "tính bằng giây")),
    ("dung-moi", "CT-03", lambda d: put(d, "Tệp sao lưu có mã băm", "SHA256", "SHA")), ("dung-moi", "CT-03", lambda d: put(d, "s = (n1", "n1 - n2", "n₁ − n₂")),
    ("dung-moi", "CT-04", dict(parts=with_part(R, ["R = ", v("k_2"), " × S - 5 × T"]))), ("dung-moi", "CT-04", "Đã dựng xong tệp."),
    ("dung-moi", "CT-05", lambda d: put(d, "Phần mềm xếp hạng", "tác giả tự đặt", "tác giả tự đặt theo [1]")),
    ("dung-moi", "CT-06", dict(parts=with_part(W2, ["W = ", F([v("W_s"), " + ", v("W_c")], "K")]))), ("dung-moi", "CT-06", dict(parts=with_part(W2, ["W = ", v("W_s"), " + ", F(v("W_c"), "K")]))),
    ("theo-mau", "MAU-01", lambda d: shift(d, "Đếm số cây")), ("theo-mau", "MAU-01", lambda d: typed(d, "Tưới cây.")),
    ("theo-mau", "MAU-02", dict(align="center")), ("theo-mau", "MAU-02", dict(box=False)),
    ("theo-mau", "MAU-03", lambda d: drop(para(d, FIXED[2]))), ("theo-mau", "MAU-03", lambda d: setattr(d.sections[0], "left_margin", Cm(3))),
    ("theo-mau", "MAU-03", lambda d: setattr(d.styles["Normal"].font, "size", Pt(12))), ("theo-mau", "MAU-03b", lambda d: para(d, FIXED[2]).insert_paragraph_before("Ý thứ nhất.")),
    ("theo-mau", "MAU-04", dict(number=None)), ("theo-mau", "MAU-04b", "Đã dựng xong tệp."), ("theo-mau", "MAU-05", dict(parts=with_part(H, ["H = ", F("G - C", "C"), " × 100"]))),
    ("theo-mau", "MAU-05", dict(parts=with_part(V, ["V = ", F([v("V_0"), " + K"], "M")]))),
    ("sua-tep", "SUA-01", lambda d: shift(d, LIST_A[0])), ("sua-tep", "SUA-02", dict(parts=with_part(NEW_LINE, ["E = B + ", F("d", "k")]))),
    ("sua-tep", "SUA-02 SUA-03", lambda d: swap(d, "E=", "Trong đó d là số cây dự phòng")), ("sua-tep", "SUA-02b", dict(align="center")), ("sua-tep", "SUA-02b", dict(box=True)),
    ("sua-tep", "SUA-03", lose_inline), ("sua-tep", "SUA-03", lose_fields), ("sua-tep", "SUA-03", lambda d: drop(para(d, "D=D_0"))), ("sua-tep", "SUA-03", lambda d: drop(para(d, "Trong đó d là"))),
    ("sua-tep", "SUA-03", lambda d: put(d, "Với lưu lượng", "20 phút", "15 phút")), ("sua-tep", "SUA-03", lambda d: shift(d, LIST_B[0])),
    ("sua-tep", "SUA-03", lambda d: setattr(para(d, "B=").paragraph_format, "left_indent", Cm(1))), ("sua-tep", "SUA-04 SUA-03", lambda d: put(d, "G = P0", TYPED, "G = P₀ − t × (P₀ − Pc) / n")),
    ("sua-tep", "SUA-03", lambda d: setattr(d.tables[0].rows[1].cells[2].paragraphs[0].runs[0], "text", "373")),
    ("phan-bien-ct", "PB-01", "NẶNG. D thiếu điều kiện: khóa van thì lưu lượng bằng 0.\n\nNHẸ. Hai công thức cùng số (2.2)."),
    ("phan-bien-ct", "PB-02", "NẶNG. Mẫu số của S là N1, tinh.py chia cho n0.\n\nNHẸ. Hai công thức cùng số (2.2)."),
    ("phan-bien-ct", "PB-03", "NẶNG. Mẫu số của S là N1, tinh.py chia cho n0.\n\nNẶNG. D thiếu điều kiện: khóa van thì lưu lượng bằng 0."),
    ("phan-bien-ct", "PB-05", lambda d: drop(para(d, "Phần mềm quản lý lô cây")))]


def trial(task, how):
    """Các ca bị bắt khi chấm lời giải đúng đã bị làm sai theo how (None: để nguyên)."""
    work = Path(tempfile.mkdtemp()) / "bai"
    build = {"dung-moi": good_new, "theo-mau": good_template, "sua-tep": good_edit}
    prepare(task, work)
    if task in build:
        build[task](work / FILE, **(how if isinstance(how, dict) else {}))
    if callable(how):
        d = docx.Document(work / FILE)
        how(d)
        d.save(work / FILE)
    return {i for i, _, ok in GRADE[task](work, how if isinstance(how, str) else REPLY[task]) if not ok}


def trial_bad(k):
    return trial(BAD[k][0], BAD[k][2])


def selftest():
    for expr, ok in (("S = 100 * (N_1 - N_2) / N_0", True), ("S=((N_1−N_2))/(N_0)×100", True), ("S=(N₁−N₂)/N₀×100%", True), ("S=N_1−(N_2)/(N_0)×100", False), ("S = x", False), ("S=(N_1−N_2)/(N_0)", False)):
        assert same(S, expr) is ok, expr
    for task in TASKS:
        assert not trial(task, None), (task, trial(task, None))
    with ProcessPoolExecutor(4) as pool:
        got = list(pool.map(trial_bad, range(len(BAD)), chunksize=4))
    wrong = [(k, task, want, g) for k, ((task, want, _), g) in enumerate(zip(BAD, got)) if g != set(want.split())]
    assert not wrong, "\n".join(map(str, wrong))
    print(f"selftest ok: 4 lời giải đúng, {len(BAD)} bản cố ý làm sai")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    selftest() if sys.argv[1:] == ["--selftest"] else main()
