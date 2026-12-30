"""Quét một tệp .docx theo SKILL.md của docx-layout. Dùng: python check_docx.py [--profile thesis|report] [--template mau.docx] file.docx [...]

Chỉ bắt những gì đọc được từ XML: màu chữ, font, nền màu, in đậm ngoài tiêu đề, căn lề, style tiêu đề và đánh số,
hàng tiêu đề bảng, ô bảng xuống dòng còn một chữ, trang ngang, ảnh cắt bằng Word, gạch đầu dòng, ký tự ẩn, ngoặc thẳng,
đích của liên kết nội bộ, thuộc tính tệp,
và chạy luôn máy quét văn phong check.py (skill humanize-writing, nếu có cài) trên chữ của tệp. Bảng xấu hay ảnh mờ vẫn phải xem bằng mắt trên bản PDF.
Phần trước tiêu đề đầu tiên (trang bìa, mục lục) được bỏ qua; tệp không có tiêu đề nào thì kiểm từ trang đầu.
Có --template: style nào mẫu cũng có thì đối chiếu với mẫu, không với mặc định của bộ định dạng (mẫu thắng).
Bảng không viền dùng để dàn trang (ví dụ khối chữ ký trong mẫu của trường) không bị đòi căn đều hay cấm in đậm.
"""
import os
import re
import sys
import unicodedata

import docx
from docx.image.image import Image
from docx.oxml.ns import qn
from docx.shared import Emu
from lxml import etree

FONT = "Times New Roman"
MONO = {"consolas", "courier new", "cascadia mono", "lucida console"}
SHORT_LINE = 15  # số chữ tối đa của dòng ký tên, dòng nhận xét; dài hơn là đoạn văn, vẫn kiểm như thường
CODE_FILL = {"F2F2F2", "EEEEEE", "EFEFEF", "F5F5F5"}
HEADINGS = ("heading", "title", "caption", "toc", "table of figures")
CAPTION = __import__("re").compile(r"^(Bảng|Hình|Table|Figure)\s+(PL\.)?\d")
REFERENCE = __import__("re").compile(r"^\[\d+\]")
CAPTION_NO = __import__("re").compile(r"^(Bảng|Hình)\s+((?:PL\.)?\d+(?:\.\d+)*)")
# Từ ghép “cấu hình 8 GB”, “mô hình 3 lớp”, “màn hình 2” không phải lượt nhắc hình.
MENTION = __import__("re").compile(r"(?<!cấu )(?<!Cấu )(?<!mô )(?<!Mô )(?<!màn )(?<!Màn )(?<!định )(?<!điển )(?<!địa )(?<!ngoại )(?<!hữu )(?<!vô )(?<!đồ )(?<!tình )\b([Bb]ảng|[Hh]ình)\s+((?:PL\.)?\d+(?:\.\d+)*)(?![\d/])")  # "bảng 15/15" là phép đếm
REF_FIELD = r"(?<![A-Z])REF\s+"  # mọi trường REF: trích dẫn, tham chiếu chéo
CITE_FIELD = r"(?<![A-Z])REF\s+TLTK_"  # trích dẫn ws.paragraph: trường REF tới mục của danh mục đánh số tự động
CITE = __import__("re").compile(r"\[(\d+(?:\s*[,–-]\s*\d+)*)(?:,\s*tr\.[^\]]*)?\]")
REF_HEADING = re.compile(r"tài liệu tham khảo|danh mục tài liệu", re.IGNORECASE)
FIELD_ERROR = __import__("re").compile(r"\b(?:Error|Lỗi)! [^.!]{5,80}\.|No table of contents entries found")
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
M = "{http://schemas.openxmlformats.org/officeDocument/2006/math}"


def style_chain(doc, style_id):
    """Style và các style cha, gần nhất trước."""
    chain, seen = [], set()
    while style_id and style_id not in seen:
        seen.add(style_id)
        el = doc.styles.element.find(f'{W}style[@{W}styleId="{style_id}"]')
        if el is None:
            break
        chain.append(el)
        based = el.find(f"{W}basedOn")
        style_id = based.get(f"{W}val") if based is not None else None
    return chain


def para_style_id(p_el):
    ps = p_el.find(f"{W}pPr/{W}pStyle")
    return ps.get(f"{W}val") if ps is not None else "Normal"


def style_name(doc, style_id):
    el = doc.styles.element.find(f'{W}style[@{W}styleId="{style_id}"]')
    name = el.find(f"{W}name") if el is not None else None
    return (name.get(f"{W}val") if name is not None else style_id).lower()


def inherited(doc, p_el, path):
    """Giá trị của pPr/<path> trên đoạn, hoặc từ style của nó."""
    own = p_el.find(f"{W}pPr/{path}")
    if own is not None:
        return own
    for st in style_chain(doc, para_style_id(p_el)):
        el = st.find(f"{W}pPr/{path}")
        if el is not None:
            return el
    return None


def run_font(doc, r_el, p_el):
    for el in [r_el.find(f"{W}rPr/{W}rFonts")] + [st.find(f"{W}rPr/{W}rFonts") for st in style_chain(doc, para_style_id(p_el))]:
        if el is not None and el.get(f"{W}ascii"):
            return el.get(f"{W}ascii")
    return None


def is_bold(doc, r_el, p_el):
    for el in [r_el.find(f"{W}rPr/{W}b")] + [st.find(f"{W}rPr/{W}b") for st in style_chain(doc, para_style_id(p_el))]:
        if el is not None:
            return el.get(f"{W}val") not in ("0", "false")
    return False


def is_italic(doc, r_el, p_el):
    for el in [r_el.find(f"{W}rPr/{W}i")] + [st.find(f"{W}rPr/{W}i") for st in style_chain(doc, para_style_id(p_el))]:
        if el is not None:
            return el.get(f"{W}val") not in ("0", "false")
    return False


def text(el):
    """Chữ của phần tử; ngắt dòng (w:br) và tab tính như dấu cách."""
    return "".join((e.text or "") if e.tag == f"{W}t" else " " for e in el.iter(f"{W}t", f"{W}br", f"{W}tab")
                   if not (e.tag == f"{W}tab" and e.getparent().tag != f"{W}r"))


_FONTS = {}


def width_pt(word, size, bold):
    """Width of a word in Times New Roman, from the Windows font file when PyMuPDF has it, else 0.41 em a character
    (the average measured on a Word PDF of Vietnamese text)."""
    if bold not in _FONTS:
        _FONTS[bold] = None
        try:
            import pymupdf
        except ImportError:  # no PyMuPDF: estimate
            pymupdf = None
        for path in _font_files(bold) if pymupdf else []:
            if os.path.exists(path):
                _FONTS[bold] = pymupdf.Font(fontfile=path)
                break
    key = (word, size, bold)
    if key not in _WIDTH_CACHE:  # chia cột bảng đo cùng một chữ hàng nghìn lần
        font = _FONTS[bold]
        _WIDTH_CACHE[key] = font.text_length(word, fontsize=size) if font else 0.41 * size * len(word)
    return _WIDTH_CACHE[key]


_WIDTH_CACHE = {}


def _font_files(bold):
    win = os.path.join(os.environ.get("WINDIR", "C:/Windows"), "Fonts", "timesbd.ttf" if bold else "times.ttf")
    mac = "Times New Roman Bold.ttf" if bold else "Times New Roman.ttf"
    linux = "Times_New_Roman_Bold.ttf" if bold else "Times_New_Roman.ttf"
    return [win, "/System/Library/Fonts/Supplemental/" + mac, "/Library/Fonts/" + mac,
            "/usr/share/fonts/truetype/msttcorefonts/" + linux,
            # Liberation Serif: cùng bề rộng chữ với Times New Roman, có sẵn trên nhiều bản Linux
            f"/usr/share/fonts/truetype/liberation/LiberationSerif-{'Bold' if bold else 'Regular'}.ttf"]


def layout_table(tbl_el):
    """Bảng dàn trang: mọi viền đặt nil/none, như khối chữ ký trong mẫu của trường."""
    borders = tbl_el.find(f"{W}tblPr/{W}tblBorders")
    return borders is not None and len(borders) > 0 and all(b.get(f"{W}val") in ("nil", "none") for b in borders)


def words_of(text):
    import re
    return [w for w in re.split("[ \t\n\u200b]+", text.strip()) if w]  # a no-break space joins, as in Word


def lines(text, avail_pt, size, bold=False):
    """Lines a cell paragraph takes and words on its last line; breaks between words and after hyphens, as Word."""
    import re
    space = width_pt(" ", size, bold)
    n, current, last = 0, None, 0
    for word in words_of(text):
        for k, part in enumerate(re.split(r"(?<=-)(?=.)", word)):
            w = width_pt(part, size, bold)
            gap = space if k == 0 else 0
            if current is not None and current + gap + w > avail_pt:
                n, current, last = n + 1, w, 1
            else:
                current, last = (w if current is None else current + gap + w), (last + 1 if k == 0 else last)
    return n + (current is not None), last


INVISIBLE = {"\u200b": "U+200B", "\u200c": "U+200C", "\u200d": "U+200D", "\ufeff": "U+FEFF", "\u00ad": "U+00AD", "\u2060": "U+2060"}
LONG_DASH_BULLETS = {"–", "—", "―", "\uf02d"}  # –, —, ―, gạch của font Symbol
TYPED_BULLET = __import__("re").compile(r"^\s*[-–—•+*·▪●]\s")


def _prose_module():
    """check.py của skill humanize-writing: cùng thư mục (bản cũ) hoặc thư mục skill bên cạnh."""
    here = os.path.dirname(os.path.abspath(__file__))
    for base in dict.fromkeys((here, os.path.dirname(os.path.realpath(__file__)))):
        for d in (base, os.path.join(base, "..", "..", "humanize-writing", "scripts")):
            if os.path.exists(os.path.join(d, "check.py")):
                sys.path.insert(0, d)
                import check
                return check
    return None


def canon(style_el):
    """XML của style để so với mẫu, bỏ viền đoạn: skill bỏ đường kẻ dưới tiêu đề kể cả khi mẫu có (F3)."""
    from copy import deepcopy
    el = deepcopy(style_el)
    for b in list(el.iter(f"{W}pBdr")):
        b.getparent().remove(b)
    return etree.tostring(el)


def look(d, style_id):
    """Những gì nhìn thấy của một style đoạn (tính cả style cha và font mặc định của tệp); None nếu không phải style đoạn."""
    st = next((x for x in d.styles if x.style_id == style_id), None)
    if st is None or st.type != 1:  # 1 = WD_STYLE_TYPE.PARAGRAPH
        return None
    chain = []
    while st is not None:
        chain.append(st)
        st = st.base_style
    first = lambda get: next((v for v in map(get, chain) if v is not None), None)
    fonts = d.styles.element.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts")
    show = lambda v: round(v.cm, 2) if hasattr(v, "cm") else v
    out = {"font": first(lambda x: x.font.name) or (fonts.get(f"{W}ascii") if fonts is not None else None),
           "cỡ chữ": show(first(lambda x: x.font.size)) and first(lambda x: x.font.size).pt,
           "đậm": bool(first(lambda x: x.font.bold)), "nghiêng": bool(first(lambda x: x.font.italic)),
           "in hoa": bool(first(lambda x: x.font.all_caps)),
           "màu": color_of(first(lambda x: x.element.find(f"{W}rPr/{W}color"))),
           "gạch chân": str(first(lambda x: x.font.underline))}
    from word_style import _numbering_ind
    lvl = _numbering_ind(d, chain[0])  # style không đặt thụt thì Word dùng thụt của mức đánh số gắn với nó
    # Giá trị hiệu lực: không đặt thì lấy thụt của mức số hoặc mặc định của Word, để “None” không bị coi là khác “0” hay LEFT.
    for name, attr, default in (("căn lề", "alignment", 0), ("giãn dòng", "line_spacing", 1.0),
                                ("thụt đầu dòng (cm)", "first_line_indent", lvl[1] if lvl else 0),
                                ("thụt trái (cm)", "left_indent", lvl[0] if lvl else 0),
                                ("cách trước (cm)", "space_before", 0), ("cách sau (cm)", "space_after", 0),
                                ("sang trang", "page_break_before", False), ("liền đoạn sau", "keep_with_next", False)):
        value = first(lambda x: getattr(x.paragraph_format, attr))
        if lvl and attr in ("first_line_indent", "left_indent") and getattr(chain[0].paragraph_format, attr) is None:
            value = None  # thụt của mức số thắng thụt thừa hưởng từ style cha (Word báo vậy sau khi lưu tệp, 22/12/2026)
        out[name] = show(value if value is not None else default)
        out[name] = int(out[name]) if name == "căn lề" else out[name]
    return out


def color_of(el):
    """Màu của phần tử w:color; đen đặt rõ (000000), “auto” và không đặt đều in ra đen nên đều là None."""
    return (el.get(f"{W}themeColor") or el.get(f"{W}val")) if not_black(el) else None


def not_black(color):
    return color is not None and ((color.get(f"{W}val") or "auto").upper() not in ("000000", "AUTO") or color.get(f"{W}themeColor"))


def colors_by_text(root):
    """(chữ của đoạn, các màu đặt trực tiếp trên những run có chữ) theo thứ tự; "000000" là đen hoặc tự động."""
    out = []
    for p in root.iter(f"{W}p"):
        cols = {(c.get(f"{W}themeColor") or c.get(f"{W}val")).upper() if not_black(c) else "000000"
                for r in p.iter(f"{W}r") if text(r).strip() for c in [r.find(f"{W}rPr/{W}color")]}
        if cols:
            out.append((text(p).strip(), cols))
    return out


def heading_level(d, style_id, level):
    """(chữ số, thụt trái, thụt treo hay thụt dòng đầu) của mức đánh số gắn với style tiêu đề; None nếu style không đánh số."""
    numpr = next((st.find(f"{W}pPr/{W}numPr") for st in style_chain(d, style_id) if st.find(f"{W}pPr/{W}numPr") is not None), None)
    num_id = numpr.find(f"{W}numId") if numpr is not None else None
    if num_id is None or num_id.get(f"{W}val") == "0":
        return None
    ilvl = numpr.find(f"{W}ilvl")
    ilvl = ilvl.get(f"{W}val") if ilvl is not None else str(level - 1)
    numbering = d.part.numbering_part.element
    num = numbering.find(f'{W}num[@{W}numId="{num_id.get(f"{W}val")}"]')
    if num is None:
        return None
    absid = num.find(f"{W}abstractNumId").get(f"{W}val")
    lvl = numbering.find(f'{W}abstractNum[@{W}abstractNumId="{absid}"]/{W}lvl[@{W}ilvl="{ilvl}"]')
    if lvl is None:
        return None
    ind = lvl.find(f"{W}pPr/{W}ind")
    get = lambda k: ind.get(f"{W}{k}") if ind is not None else None
    return (lvl.find(f"{W}lvlText").get(f"{W}val"), f"trái {get('left') or 0}", f"treo {get('hanging')}" if get("hanging") else f"dòng đầu {get('firstLine') or 0}")


def toc_kind(code):
    r""""main" nếu trường TOC lấy tiêu đề (mặc định, \o, \u, \t với style tiêu đề), "list" nếu chỉ lấy chú thích bảng, hình
    (\c, \a, hay \t mà mọi style đều là style chú thích như "Caption Table")."""
    if re.search(r"\\[ca]\b", code):
        return "list"
    if re.search(r"\\[ou]\b", code):
        return "main"
    styles = re.search(r'\\t\s+"([^"]*)"', code)
    if styles:
        names = [n.strip().lower() for n in styles.group(1).split(",")[::2] if n.strip()]
        if names and all("caption" in n or "chú thích" in n or "table of figures" in n for n in names):
            return "list"
    return "main"


def toc_owner(body):
    """Đoạn -> mã của trường TOC đang mở trong đoạn đó. Trường TOC trải qua nhiều đoạn."""
    # stack: [mã] của các trường đang mở. Giữ chính danh sách đó trong owner để mã viết tiếp ở w:instrText sau (Word có
    # thể tách mã thành nhiều phần) vẫn được tính cho dòng đầu.
    owner, stack, current = {}, [], None
    for e in body.iter(f"{W}p", f"{W}fldChar", f"{W}instrText", f"{W}t"):
        if e.tag == f"{W}p":
            current = e
            continue
        kind = e.get(f"{W}fldCharType") if e.tag == f"{W}fldChar" else None
        if kind == "begin":
            stack.append([""])
        elif e.tag == f"{W}instrText" and stack:
            stack[-1][0] += e.text or ""
        toc = next((c for c in stack if re.match(r"\s*TOC\b", c[0])), None)
        if toc is not None and current is not None:
            owner.setdefault(current, toc)
        if kind == "end" and stack:
            stack.pop()
    return {p: c[0] for p, c in owner.items()}


TOC_PREFIX = re.compile(r"^(?:chương\s+[\divxlc]+\s*[:.\-–]?\s*|\d+(?:\.\d+)*\.?\s+)", re.IGNORECASE)


def toc_name(s, line=False):
    """Tên để so dòng mục lục với tiêu đề đích: chữ thường, bỏ tiền tố số (“CHƯƠNG 1:”, “1.2”) và, với dòng mục lục, số
    trang ở cuối. Số nằm trong tên (“Thử nghiệm 2”) và chú thích “Bảng 1.1. ...” giữ nguyên ở cả hai phía."""
    s = " ".join(s.lower().split())
    if line:
        s = re.sub(r"\s+(?:\d+|[ivxlc]+)$", "", s)
    return TOC_PREFIX.sub("", s).strip(" .:")


def fields(el):
    """Mã của từng trường trong phần tử, theo thứ tự (cả trường lồng nhau và w:fldSimple)."""
    out, stack = [], []
    for e in el.iter(f"{W}fldChar", f"{W}instrText", f"{W}fldSimple"):
        if e.tag == f"{W}fldSimple":
            out.append(e.get(f"{W}instr") or "")
        elif e.tag == f"{W}instrText":
            if stack:
                stack[-1] += e.text or ""
        elif e.get(f"{W}fldCharType") == "begin":
            stack.append("")
        elif e.get(f"{W}fldCharType") == "end" and stack:
            out.append(stack.pop())
    return out


def field_results(el):
    """(mã, chữ hiện) của từng trường trong phần tử. Chữ hiện của trường lồng bên trong tính cho cả trường ngoài."""
    out, stack = [], []  # stack: [mã, chữ hiện, đang ở phần kết quả?]
    for e in el.iter(f"{W}fldChar", f"{W}instrText", f"{W}t"):
        kind = e.get(f"{W}fldCharType") if e.tag == f"{W}fldChar" else None
        if kind == "begin":
            stack.append(["", "", False])
        elif kind == "separate" and stack:
            stack[-1][2] = True
        elif kind == "end" and stack:
            code, shown, _ = stack.pop()
            out.append((code, shown))
            if stack and stack[-1][2]:
                stack[-1][1] += shown
        elif e.tag == f"{W}instrText" and stack:
            stack[-1][0] += e.text or ""
        elif e.tag == f"{W}t" and stack and stack[-1][2]:
            stack[-1][1] += e.text or ""
    return out


def bookmark_text(body, name):
    """Chữ nằm giữa w:bookmarkStart và w:bookmarkEnd của dấu trang name trong cùng đoạn; None nếu không có."""
    start = next((b for b in body.iter(f"{W}bookmarkStart") if b.get(f"{W}name") == name), None)
    if start is None:
        return None
    out, el = [], start.getnext()
    while el is not None and not (el.tag == f"{W}bookmarkEnd" and el.get(f"{W}id") == start.get(f"{W}id")):
        out += [t.text or "" for t in el.iter(f"{W}t")]
        el = el.getnext()
    return "".join(out) if el is not None else None


def text_outside(el, pattern, mark=""):
    """Chữ của đoạn, bỏ phần kết quả của những trường có mã khớp pattern (ví dụ trích dẫn REF tới danh mục). mark: chữ đặt
    vào chỗ mỗi trường bị bỏ, để biết trường đứng giữa những ký tự nào."""
    out, stack = [], []  # stack: [mã, đang ở phần kết quả?]
    for e in el.iter(f"{W}fldChar", f"{W}instrText", f"{W}t", f"{W}br", f"{W}tab"):
        kind = e.get(f"{W}fldCharType") if e.tag == f"{W}fldChar" else None
        if kind == "begin":
            stack.append(["", False])
        elif kind == "separate" and stack:
            stack[-1][1] = True
            if mark and re.search(pattern, stack[-1][0]):
                out.append(mark)
        elif kind == "end" and stack:
            stack.pop()
        elif e.tag == f"{W}instrText" and stack:
            stack[-1][0] += e.text or ""
        elif e.tag != f"{W}fldChar" and e.tag != f"{W}instrText" and                 not any(res and re.search(pattern, code) for code, res in stack):
            if e.tag == f"{W}t":
                out.append(e.text or "")
            elif not (e.tag == f"{W}tab" and e.getparent().tag != f"{W}r"):
                out.append(" ")
    return "".join(out)


def math_text(el):
    """Công thức OMML viết trên một dòng, giữ nguyên thứ tự và nhóm phép tính: "(a + b)/(c)", "s_1", "x^2", "√(x)". Dùng
    để đọc lại, đối chiếu và báo lỗi, không phải để đưa vào tài liệu."""
    part = lambda name: math_text(el.find(f"{M}{name}")) if el.find(f"{M}{name}") is not None else ""
    tag = el.tag.replace(M, "")
    if tag == "f":
        return f"({part('num')})/({part('den')})"
    if tag in ("sSub", "sSup", "sSubSup"):
        return part("e") + (f"_{part('sub')}" if tag != "sSup" else "") + (f"^{part('sup')}" if tag != "sSub" else "")
    if tag == "rad":
        return f"√[{part('deg')}]({part('e')})" if part("deg") else f"√({part('e')})"
    if tag == "d":
        return "(" + ", ".join(math_text(e) for e in el.findall(f"{M}e")) + ")"
    if tag == "nary":
        ch = el.find(f"{M}naryPr/{M}chr")
        return f"{ch.get(f'{M}val') if ch is not None else '∫'}_({part('sub')})^({part('sup')}) {part('e')}"
    if tag == "eqArr":
        return "\n".join(math_text(e) for e in el.findall(f"{M}e"))
    return "".join((c.text or "") if c.tag in (f"{M}t", f"{W}t") else math_text(c) for c in el
                   if c.tag.startswith((M, W)) and not c.tag.endswith("Pr"))


def prose_text(el):
    """Chữ của đoạn cho máy quét văn phong: mỗi công thức trong dòng thành một chữ "x", để chỗ công thức không bị tưởng là
    thiếu chữ hay hai dấu cách liền nhau. Đoạn chỉ có công thức thì rỗng."""
    if el.find(f".//{M}oMath") is None or not text(el).strip():
        return text(el)
    return "".join("x" if e.tag == f"{M}oMath" else (e.text or "") if e.tag == f"{W}t" else " "
                   for e in el.iter(f"{W}t", f"{W}br", f"{W}tab", f"{M}oMath")
                   if not (e.tag == f"{W}tab" and e.getparent().tag != f"{W}r")
                   and (e.tag == f"{M}oMath" or not any(a.tag == f"{M}oMath" for a in e.iterancestors())))


FORMULA_NO = re.compile(r"\(\s*((?:PL\.)?\d+(?:\.\d+)*)\s*\)$")
# Dấu của mã nguồn, địa chỉ, cấu hình: dòng có chúng không phải công thức gõ bằng chữ.
CODE_SIGN = re.compile(r"""==|!=|:=|->|=>|://|[;{}\[\]?&"'$\\@]|\b(?:var|let|const|int|float|return|def|if|else|for)\b|\w\.\w+\(""")


def text_formula(t):
    """Dòng chữ là một công thức gõ tay: một vế trái ngắn, dấu quan hệ, vế phải chỉ gồm toán hạng và ít nhất một phép
    tính; không có dấu của mã nguồn, không phải câu văn."""
    m = re.fullmatch(r"([^=≈≤≥<>]{1,60}?)\s*[=≈≤≥<>]\s*(\S.*)", t.strip())
    return bool(m) and len(t) <= 200 and not CODE_SIGN.search(t) and len(m.group(1).split()) <= 6 and \
        bool(re.search(r"[\w)%]\s*[+−*/×·÷^-]\s*[\w(]", m.group(2))) and not re.search(r"[.!?:]$|\w[,.]\s+\w", t.strip())


LATEX = re.compile(r"\\(?:frac|sqrt|sum|int|text|mathrm|mathbf|begin|left|right|overline|hat|bar)\s*[{(\[]|\\(?:cdot|leq|geq|neq|approx|infty)\b"
                   r"|\$(?!\s)[^$\n]*[_^\\][^$\n]*(?<!\s)\$(?!\d)|\b\w[_^]\{[^}]*\}")
FORMULA_MENTION = re.compile(r"(?:[Cc]ông thức|[Pp]hương trình|[Bb]iểu thức)\s*(?:\((?:PL\.)?(\d+(?:\.\d+)*)\)|((?:PL\.)?\d+\.\d+))")


def math_width(el, pt):
    """Bề rộng tối thiểu (pt) của phần công thức: chữ đo bằng Times New Roman, hẹp hơn Cambria Math, không tính khoảng
    quanh dấu. Rộng hơn chỗ chứa theo số này thì chắc chắn tràn; hẹp hơn thì chưa chắc vừa, phải xem PDF."""
    tag = el.tag.replace(M, "")
    if tag == "t":
        return width_pt((el.text or "").replace("&", ""), pt, False)
    parts = [math_width(c, pt * (0.7 if c.tag in (f"{M}sub", f"{M}sup", f"{M}deg") else 1)) for c in el
             if c.tag.startswith(M) and not c.tag.endswith("Pr")]
    return max(parts, default=0) if tag in ("f", "eqArr") else sum(parts)


def display_formulas(doc):
    """[(chữ, kiểu căn, có khung)] của từng công thức Word đứng riêng trên dòng, kể cả trong bảng chỉ chứa công thức và số.
    Khung: khung của công thức, viền đoạn, viền ô hay viền bảng."""
    default = doc.settings.element.find(f"{M}mathPr/{M}defJc")
    lined = lambda b: b is not None and any(e.get(f"{W}val") not in ("nil", "none", None) for e in b)
    out = []
    for p in doc.element.body.iter(f"{W}p"):
        math = p.find(f".//{M}oMath")
        if math is None or text(p).strip():
            continue
        cell, tbl = (next((a for a in p.iterancestors() if a.tag == f"{W}{k}"), None) for k in ("tc", "tbl"))
        borders = None
        if tbl is not None:
            if re.sub(r"\(\s*(?:PL\.)?\d+(?:\.\d+)*\s*\)|\s", "", text(tbl)):
                continue  # bảng dữ liệu
            style = tbl.find(f"{W}tblPr/{W}tblStyle")
            chain = style_chain(doc, style.get(f"{W}val")) if style is not None else []
            borders = next((b for b in [cell.find(f"{W}tcPr/{W}tcBorders")] + [e.find(f"{W}tblPr/{W}tblBorders") for e in [tbl] + chain]
                            if b is not None), None)
        # không ghi kiểu căn thì Word theo defJc của tệp, bỏ qua căn lề của đoạn (đo trên Word 16, 28/12/2026)
        jc = next((e.get(f"{M}val") for e in (math.getparent().find(f"{M}oMathParaPr/{M}jc"), default) if e is not None), "center")
        box = math.find(f".//{M}borderBox") is not None or lined(inherited(doc, p, f"{W}pBdr")) or lined(borders)
        out.append((math_text(math), "center" if jc == "centerGroup" else jc, box))
    return out


def check_template_formulas(doc, tdoc):
    """F14: công thức căn lề, đóng khung khác mọi công thức trong mẫu. Mẫu không có công thức thì không suy ra gì."""
    align = lambda a: {"left": "căn trái", "right": "căn phải"}.get(a, "căn giữa")
    box = lambda b: "có khung" if b else "không khung"
    want = list(dict.fromkeys(k[1:] for k in display_formulas(tdoc)))
    odd = {}
    for name, *look in display_formulas(doc):
        if want and tuple(look) not in want:
            odd.setdefault(tuple(look), []).append(name)
    for (a, b), names in odd.items():
        if len(want) == 1:
            (wa, wb), = want
            says = ", ".join([f"{align(a)} (mẫu {align(wa)})"] * (a != wa) + [f"{box(b)} (mẫu {box(wb)})"] * (b != wb))
        else:
            says = f"{align(a)}, {box(b)} (mẫu có {len(want)} cách: " + "; ".join(f"{align(x)}, {box(y)}" for x, y in want) + ")"
        yield (f"{len(names)} công thức khác mẫu: {says}. Làm theo mẫu; văn bản quy định hay người dùng yêu cầu khác mẫu thì "
               f"theo yêu cầu đó và báo chỗ lệch: {names[0][:50]!r}")


def check_formulas(doc, paragraphs, skip, owner):
    """F14: những lỗi công thức có đủ căn cứ trong XML. skip: đoạn mã nguồn; owner: đoạn thuộc mục lục. Công thức trong
    dòng, không khung, không số, căn trái theo mẫu đều hợp lệ và không bị nhắc."""
    cm = lambda tw: f"{tw / 567:.1f} cm".replace(".", ",")
    side = lambda el, *names: next((int(float(e.get(f"{W}{n}"))) for src in [el] + style_chain(doc, para_style_id(el))
                                    for e in [src.find(f"{W}pPr/{W}ind")] if e is not None for n in names if e.get(f"{W}{n}")), 0)
    size = doc.styles["Normal"].font.size
    pt = size.pt if size else 12
    sects = [p.find(f"{W}pPr/{W}sectPr") for p in paragraphs if p.find(f"{W}pPr/{W}sectPr") is not None] + [doc.element.body.find(f"{W}sectPr")]
    sect, chapter, numbers, mentions = 0, 0, {}, []
    seen = set()

    def width_of(sp):
        page, mar = sp.find(f"{W}pgSz"), sp.find(f"{W}pgMar")
        return int(page.get(f"{W}w")) - int(mar.get(f"{W}left", 1440)) - int(mar.get(f"{W}right", 1440))

    for el in paragraphs:
        room = width_of(sects[min(sect, len(sects) - 1)])
        if el.find(f"{W}pPr/{W}sectPr") is not None:
            sect += 1
        if el in owner or skip(el):
            continue
        t, maths = text(el).strip(), list(el.iter(f"{M}oMath"))
        if style_name(doc, para_style_id(el)).startswith("heading 1"):
            chapter += 1
        shown = "".join(math_text(m) for m in maths).replace("\n", " ")
        name = repr((shown or t)[:50])
        if LATEX.search(t) or LATEX.search(shown):
            yield f"Còn mã LaTeX thô: người đọc thấy nguyên dấu lệnh. Dựng lại bằng ws.equation, ws.math: {(t or shown)[:50]!r}"
            continue
        cell = next((a for a in el.iterancestors() if a.tag == f"{W}tc"), None)
        tbl = next((a for a in el.iterancestors() if a.tag == f"{W}tbl"), None)
        layout = tbl is not None and layout_table(tbl)
        if cell is not None:
            w = cell.find(f"{W}tcPr/{W}tcW")
            room = int(w.get(f"{W}w")) if w is not None and w.get(f"{W}type") == "dxa" else room
        no = FORMULA_NO.search(t)
        picture = el.find(f".//{W}drawing") is not None or el.find(f".//{W}object") is not None
        row = next((a for a in el.iterancestors() if a.tag == f"{W}tr"), None) if layout else None
        with_math = maths or picture or (row is not None and row.find(f".//{M}oMath") is not None)
        if no and with_math and not t[:no.start()].strip():  # số của công thức: cùng đoạn, hoặc ô bên cạnh của bảng dàn trang
            key = (no.group(1), None if "." in no.group(1) else chapter)
            numbers.setdefault(key, []).append(el)
            if row is not None and not maths:
                jc = inherited(doc, el, f"{W}jc")
                if jc is None or jc.get(f"{W}val") not in ("right", "end"):
                    yield f"Số công thức {no.group(0)} không nằm sát lề phải: căn phải ô chứa số"
        elif t:
            mentions.append((t, el))
        if not maths:
            jc = inherited(doc, el, f"{W}jc")
            if cell is None and text_formula(t):
                left, first = effective_ind(doc, el)
                shift = (left + first - side(el, "right", "end")) / 2
                if jc is not None and jc.get(f"{W}val") == "center" and abs(shift) > LIST_TOL:
                    yield f"Công thức gõ bằng chữ căn giữa nhưng lệch {cm(abs(shift))} do thụt đầu dòng: đặt thụt 0: {t[:50]!r}"
                elif re.search(r"\*|\^|\)\s*/|/\s*\(|√|sqrt\(", t) and re.search(r"[A-Za-zÀ-ỹ]", t.split("=")[-1]):
                    yield (f"Xem lại: dòng này giống công thức gõ bằng chữ thường. Là công thức thì dựng bằng ws.equation (phân số, chỉ số "
                           f"thật), là mã thì dùng ws.code; chưa rõ ký hiệu thì hỏi tác giả, không tự đổi: {t[:50]!r}")
            continue
        in_list = inherited(doc, el, f"{W}numPr") is not None
        alone = not t
        para = el.find(f".//{M}oMathPara")
        jc = para.find(f"{M}oMathParaPr/{M}jc") if para is not None else None
        centred = jc is None or jc.get(f"{M}val") in ("center", "centerGroup")
        if alone and centred and not in_list and (cell is None or layout):
            # đứng một mình thì Word bỏ qua thụt dòng đầu, chỉ thụt trái, phải làm lệch (đo trên Word 16, 26/12/2026)
            shift = (effective_ind(doc, el)[0] - side(el, "right", "end")) / 2
            if layout and row is not None:
                tcs = [int(c.find(f"{W}tcPr/{W}tcW").get(f"{W}w")) for c in row.findall(f"{W}tc") if c.find(f"{W}tcPr/{W}tcW") is not None]
                k = row.findall(f"{W}tc").index(cell)
                if len(tcs) == len(row.findall(f"{W}tc")) and all(tcs):
                    shift += (sum(tcs[:k]) - sum(tcs[k + 1:])) / 2
            if abs(shift) > LIST_TOL:
                yield f"Công thức căn giữa nhưng lệch {cm(abs(shift))} khỏi giữa khổ chữ do thụt lề hay độ rộng cột: {name}"
        if no and not t[:no.start()].strip() and cell is None and not in_list:
            tabs = [e for src in [el] + style_chain(doc, para_style_id(el)) for e in src.iterfind(f"{W}pPr/{W}tabs/{W}tab")]
            if not ({"center", "right"} <= {e.get(f"{W}val") for e in tabs} and el.find(f"{W}r/{W}tab") is not None):
                yield (f"Số {no.group(0)} gõ cùng đoạn với công thức: Word coi là công thức trong dòng, không căn giữa, phân số bị thu "
                       f"nhỏ. Dùng ws.equation(..., number=...): {name}")
        tall = any(el.find(f".//{M}{k}") is not None for k in ("f", "rad", "eqArr", "nary"))
        spacing = next((e for src in [el] + style_chain(doc, para_style_id(el)) for e in [src.find(f"{W}pPr/{W}spacing")]
                        if e is not None and e.get(f"{W}line")), None)
        if tall and spacing is not None and spacing.get(f"{W}lineRule") == "exact" and int(spacing.get(f"{W}line")) < 40 * pt:
            yield (f"Đoạn giãn dòng cố định {int(spacing.get(f'{W}line')) / 20:g} pt mà công thức có phân số, căn: có thể bị che mất phần "
                   f"trên, dưới. Đặt giãn dòng đơn cho đoạn này: {name}")
        for part in el.iter(f"{M}f", f"{M}rad", f"{M}eqArr", f"{M}borderBox"):
            wide = math_width(part, pt)
            if wide * 20 > room and not any(a.tag in (f"{M}f", f"{M}rad", f"{M}eqArr", f"{M}borderBox") for a in part.iterancestors()):
                yield (f"Công thức có phần không ngắt dòng được rộng hơn {wide / 28.35:.1f} cm, chỗ chứa chỉ {cm(room)}: sẽ tràn lề. Tách tử số "
                       f"thành đại lượng riêng hoặc chia dòng ở dấu phép tính, không thu nhỏ: {name}")
        for line in (e for a in el.iter(f"{M}eqArr") for e in a.findall(f"{M}e")):
            if re.fullmatch(r"[&\s]*[=+−×·÷*/<>≤≥-]\s*", math_text(line)):
                yield f"Công thức nhiều dòng có một dòng chỉ có dấu {math_text(line).strip('& ')!r}: để dấu ở đầu dòng kế tiếp: {name}"
    for (number, _), els in numbers.items():
        if len(els) > 1:
            yield f"Số công thức ({number}) dùng {'hai' if len(els) == 2 else len(els)} lần: cập nhật trường, số gõ tay thì đổi sang trường"
    have = {n for n, _ in numbers}
    for t, el in mentions:
        for m in FORMULA_MENTION.finditer(t):
            n = m.group(1) or m.group(2)
            if n not in {h.replace("PL.", "") for h in have} and not CITE.search(t) and n not in seen:
                seen.add(n)
                yield f"Nhắc công thức ({n}) nhưng không có công thức nào mang số đó: {t[:50]!r}"


def formula_positions(pdf_path, docx_path, math_font="Math"):
    """F14 trên PDF: khối chữ có công thức (font toán) lấn ra ngoài lề. Lề lấy phần rộng rãi nhất trong các phần của tệp."""
    import pymupdf
    d = docx.Document(docx_path)
    left, right = (min(Emu(getattr(s, k)).pt for s in d.sections) for k in ("left_margin", "right_margin"))
    out = []
    with pymupdf.open(pdf_path) as pdf:
        for n, page in enumerate(pdf, 1):
            math = {b["number"] for b in page.get_text("dict")["blocks"] for l in b.get("lines", []) for sp in l["spans"]
                    if math_font in sp["font"]}
            for k in sorted(math):
                words = [w for w in page.get_text("words") if w[5] == k]  # từng từ: dấu cách cuối dòng được phép qua lề
                if not words:
                    continue
                over = max(w[2] for w in words) - (page.rect.width - right)
                under = left - min(w[0] for w in words)
                if max(over, under) > 3:  # 3 pt: phần nhô của chữ nghiêng
                    out.append(("F14", f"Trang {n}: công thức tràn qua lề {'phải' if over >= under else 'trái'} {max(over, under):.0f} pt: "
                                       f"{' '.join(w[4] for w in words)[:50]!r}"))
    return out


LIST_TOL = 113  # 0,2 cm (twip): lệch ít hơn thì mắt khó thấy; ngưỡng do skill chọn


def _ind(el):
    """(thụt trái, thụt dòng đầu) ghi trong pPr/ind của phần tử; phần không ghi là None. hanging thắng firstLine."""
    e = el.find(f"{W}pPr/{W}ind") if el is not None else None
    if e is None:
        return None, None
    num = lambda *names: next((int(float(e.get(f"{W}{n}"))) for n in names if e.get(f"{W}{n}") is not None), None)
    hang = num("hanging")
    return num("left", "start"), -hang if hang is not None else num("firstLine")


def effective_ind(doc, p_el, lvl=None, num_style=None):
    """(thụt trái, thụt dòng đầu) Word dùng cho đoạn. Từng số lấy riêng, theo thứ tự đo trên Word 16 (26/12/2026): đoạn,
    style từ gần tới xa; mức đánh số lvl đứng ngay sau đoạn khi đoạn tự mang numPr, hoặc ngay sau style mang numPr."""
    chain = style_chain(doc, para_style_id(p_el))
    order = [p_el] + ([lvl] if num_style is None else [])
    for st in chain:
        order += [st] + ([lvl] if st is num_style else [])
    order.append(doc.styles.element.find(f"{W}docDefaults/{W}pPrDefault"))
    pairs = [_ind(el) for el in order]
    return tuple(next((pair[k] for pair in pairs if pair[k] is not None), 0) for k in (0, 1))


def _marker(lvl_text, formats, count):
    """Chữ của ký hiệu ("12.", "b)", "1.2."): thay %k bằng số đếm của cấp k."""
    def one(m):
        k = int(m.group(1)) - 1
        n, fmt = count.get(k, 1), formats.get(k, "decimal")
        if "Letter" in fmt:
            c = chr(97 + (n - 1) % 26) * ((n - 1) // 26 + 1)
        elif "Roman" in fmt:
            c = _roman(n)
        else:
            c = str(n)
        return c.upper() if fmt.startswith("upper") else c
    return re.sub(r"%(\d)", one, lvl_text)


def _roman(n):
    out = ""
    for v, r in ((100, "c"), (90, "xc"), (50, "l"), (40, "xl"), (10, "x"), (9, "ix"), (5, "v"), (4, "iv"), (1, "i")):
        out, n = out + r * (n // v), n % v
    return out


def list_items(doc, headings=False):
    """Từng ý của danh sách do Word đánh, trừ tiêu đề (headings=True: cả tiêu đề, có khóa heading): dict gồm p, num, ilvl, fmt, mark (chữ ký hiệu), left (dòng thứ hai
    trở đi), first (ký hiệu), at (chữ đầu của dòng một), src (chỗ đặt thụt). Đơn vị twip. Đây là vị trí tính từ XML."""
    try:
        numbering = doc.part.numbering_part.element
    except (NotImplementedError, KeyError):  # tệp không có numbering.xml
        return
    abstracts = {a.get(f"{W}abstractNumId"): a for a in numbering.findall(f"{W}abstractNum")}
    nums = {n.get(f"{W}numId"): n for n in numbering.findall(f"{W}num")}
    val = lambda el, path, default=None: el.find(path).get(f"{W}val") if el is not None and el.find(path) is not None else default
    size = doc.styles["Normal"].font.size
    default_tab = int(val(doc.settings.element, f"{W}defaultTabStop", 720))
    counts = {}
    for p in doc.element.body.iter(f"{W}p"):
        chain = style_chain(doc, para_style_id(p))
        own, num_style = p.find(f"{W}pPr/{W}numPr"), None
        if own is None or own.find(f"{W}numId") is None:
            num_style = next((st for st in chain if st.find(f"{W}pPr/{W}numPr/{W}numId") is not None), None)
            own = num_style.find(f"{W}pPr/{W}numPr") if num_style is not None else None
        num = nums.get(val(own, f"{W}numId")) if own is not None else None
        if num is None:
            continue
        ilvl = val(own, f"{W}ilvl", "0")
        aid = val(num, f"{W}abstractNumId")
        a = abstracts.get(aid)
        if a is not None and a.find(f"{W}numStyleLink") is not None:  # định nghĩa nằm ở style danh sách
            linked = val(a, f"{W}numStyleLink")
            a = next((x for x in abstracts.values() if val(x, f"{W}styleLink") == linked), a)
        lvls = {l.get(f"{W}ilvl"): l for l in a.findall(f"{W}lvl")} if a is not None else {}
        lvls.update({o.get(f"{W}ilvl"): o.find(f"{W}lvl") for o in num.findall(f"{W}lvlOverride") if o.find(f"{W}lvl") is not None})
        lvl = lvls.get(ilvl)
        if lvl is None:
            continue
        k = int(ilvl)
        started = [o for o in num.findall(f"{W}lvlOverride") if o.find(f"{W}startOverride") is not None]
        count = counts.setdefault(num.get(f"{W}numId") if started else f"a{aid}", {})
        for deeper in [d for d in count if d > k]:
            del count[deeper]
        start = next((val(o, f"{W}startOverride") for o in started if o.get(f"{W}ilvl") == ilvl), None) or val(lvl, f"{W}start", 1)
        count[k] = count[k] + 1 if k in count else int(start)
        name, outline = style_name(doc, para_style_id(p)), inherited(doc, p, f"{W}outlineLvl")
        heading = name.startswith(HEADINGS) or (outline is not None and outline.get(f"{W}val") != "9")
        if (heading and not headings) or not text(p).strip():
            continue
        fmt = val(lvl, f"{W}numFmt", "decimal")
        mark = _marker(val(lvl, f"{W}lvlText", ""), {int(i): val(l, f"{W}numFmt", "decimal") for i, l in lvls.items()}, count)
        left, first = effective_ind(doc, p, lvl, num_style)
        sz = lvl.find(f"{W}rPr/{W}sz")
        pt = int(sz.get(f"{W}val")) / 2 if sz is not None else next(
            (int(st.find(f"{W}rPr/{W}sz").get(f"{W}val")) / 2 for st in chain if st.find(f"{W}rPr/{W}sz") is not None), size.pt if size else 12)
        end = left + first + width_pt("•" if fmt == "bullet" else mark, pt, is_bold(doc, lvl, p)) * 20
        suff = val(lvl, f"{W}suff", "tab")
        if suff == "tab":
            stops = [int(t.get(f"{W}pos")) for el in [p, lvl] + chain for t in el.iterfind(f"{W}pPr/{W}tabs/{W}tab") if t.get(f"{W}val") != "clear"]
            stops += [left] if first < 0 else []  # thụt treo tự là một nấc tab
            at = min([s for s in stops if s >= end - 1] or [(int(end) // default_tab + 1) * default_tab])
        else:
            at = end + (width_pt(" ", pt, False) * 20 if suff == "space" else 0)
        src = "đoạn" if _ind(p) != (None, None) else f"style {style_name(doc, num_style.get(f'{W}styleId'))!r}" if \
            num_style is not None and _ind(num_style) != (None, None) else "mức đánh số"
        yield dict(p=p, num=num.get(f"{W}numId"), ilvl=k, fmt=fmt, form=val(lvl, f"{W}lvlText", ""), mark=mark, left=left,
                   first=left + first, at=at, src=src, heading=heading)


def check_lists(doc, tdoc=None):
    """F9: thụt treo của danh sách, tính từ XML. Mỗi danh sách, mỗi loại lỗi báo một lần. Danh sách mang đúng định dạng
    của mẫu (tdoc) thì bỏ qua."""
    look_of = lambda i: (i["fmt"], i["form"], round(i["left"]), round(i["first"]))
    allowed = {look_of(i) for i in list_items(tdoc)} if tdoc is not None else set()
    found, prev = {}, None
    cm = lambda tw: f"{tw / 567:.2f} cm".replace(".", ",")
    for i in list_items(doc):
        if look_of(i) in allowed:
            prev = None
            continue
        kind = None
        if abs(i["at"] - i["left"]) > LIST_TOL:
            if i["left"] < i["first"] - LIST_TOL:
                kind = "dòng thứ hai trở đi lùi về phía lề trái, trước cả ký hiệu"
            elif i["left"] <= i["first"] + LIST_TOL:
                kind = "dòng thứ hai trở đi nằm dưới ký hiệu"
            elif i["fmt"] != "bullet" and i["at"] > i["left"]:
                kind = "số {mark!r} rộng hơn chỗ dành cho số nên chữ dòng đầu bị đẩy đi"
            else:
                kind = "dòng thứ hai trở đi không thẳng chữ đầu của ý"
        elif prev is not None and prev["num"] == i["num"] and prev["ilvl"] == i["ilvl"] and prev["p"].getnext() is i["p"] and \
                abs(prev["left"] - i["left"]) > LIST_TOL:
            kind = "các ý cùng cấp đứng liền nhau mà chữ thụt khác nhau"
        found.setdefault((i["num"], i["ilvl"], kind), []).append(i)
        prev = i
    for (_, _, kind), items in found.items():
        if kind is None:
            continue
        i = items[0]
        yield (f"Danh sách thụt lệch, {len(items)} ý: {kind.replace('{mark!r}', repr(i['mark']))} (chữ dòng đầu ở {cm(i['at'])}, dòng sau ở {cm(i['left'])}, "
               f"thụt đặt ở {i['src']}). Đặt thụt treo để hai chỗ bằng nhau: {text(i['p']).strip()[:40]!r}")


def check_typed_numbers(doc, paragraphs, skip):
    """F9: từ hai đoạn liền nhau trở lên mở đầu "1.", "2.", ... gõ tay. Một đoạn lẻ mở đầu bằng số thì không kết luận."""
    run = []
    for el in list(paragraphs) + [None]:
        m = None
        if el is not None and not skip(el) and inherited(doc, el, f"{W}numPr") is None:
            m = re.match(r"\s*(\d{1,2})[.)]\s+\S", text(el))
        n = int(m.group(1)) if m else None
        if n is not None and run and n == run[-1][0] + 1 and run[-1][1].getnext() is el:
            run.append((n, el))
            continue
        if len(run) >= 2:
            yield (f"{len(run)} đoạn liền nhau gõ tay số thứ tự: dùng ws.steps hoặc danh sách đánh số của Word để số tự đổi "
                   f"và dòng sau thẳng chữ đầu: {text(run[0][1]).strip()[:40]!r}")
        run = [(n, el)] if n == 1 else []


def list_positions(pdf_path, docx_path):
    """F9 trên PDF: chữ đầu các dòng của một ý có cùng hoành độ không. Trả về (cảnh báo, số ý đã đối chiếu, tổng số ý).
    Ý chỉ được đối chiếu khi toàn bộ chữ của nó tìm thấy liền mạch trong PDF; không thấy (có công thức, chỉ số trên, chữ
    ở khung khác) thì không kết luận. Đầu trang, chân trang bị bỏ theo lề của phần đầu tiên."""
    import pymupdf
    d = docx.Document(docx_path)
    sec, flat = d.sections[0], []  # flat: (ký tự, x, dòng)
    norm = lambda s: "".join(unicodedata.normalize("NFC", s).split())
    with pymupdf.open(pdf_path) as pdf:
        for n, page in enumerate(pdf):
            rows = {}
            for b in page.get_text("rawdict", flags=pymupdf.TEXTFLAGS_RAWDICT & ~pymupdf.TEXT_PRESERVE_IMAGES)["blocks"]:
                for sp in (sp for l in b.get("lines", []) for sp in l["spans"]):
                    for c in sp["chars"]:
                        x, y = c["origin"]
                        if c["c"].strip() and Emu(sec.top_margin).pt <= y <= page.rect.height - Emu(sec.bottom_margin).pt:
                            rows.setdefault(round(y), []).append((x, c["c"]))
            for y in sorted(rows):
                flat += [(c, x, (n, y)) for x, c in sorted(rows[y])]
    # một ký tự PDF có thể thành nhiều ký tự (ﬁ): trải ra để chỉ số khớp với chuỗi
    flat = [(ch, x, row) for c, x, row in flat for ch in unicodedata.normalize("NFC", c)]
    stream, first_of = "".join(c for c, _, _ in flat), {}
    for c, x, row in flat:
        first_of.setdefault(row, x)
    out, pos, seen, total = [], 0, 0, 0
    for i in list_items(d):
        want = norm(text(i["p"]))
        total += 1
        k = stream.find(want, pos)
        if k < 0:
            continue
        seen, pos = seen + 1, k + len(want)
        x0, row0 = flat[k][1:]
        row = row0
        for j in range(k, pos):
            if flat[j][2] == row:
                continue
            row, x = flat[j][2], flat[j][1]
            if abs(x - x0) > 3:  # 3 pt, khoảng 1 mm: chữ nghiêng, chữ hoa có phần nhô khác nhau
                where = "lùi về phía lề trái" if x < first_of[row0] - 3 else "nằm dưới ký hiệu" if x <= first_of[row0] + 3 else "không thẳng chữ đầu"
                out.append(("F9", f"Trang {row[0] + 1}: một dòng sau của ý {where} (x = {x:.0f} pt, chữ đầu của ý ở {x0:.0f} pt): "
                                  f"{text(i['p']).strip()[:40]!r}"))
                break
    return out, seen, total


def cited_numbers(group):
    """Số trong phần giữa ngoặc của "[1, 3–5]". Khoảng ngược, quá 50 số hay viết lạ ("1-3-5") thì trả về None."""
    out = []
    for part in re.split(r"\s*,\s*", group):
        m = re.fullmatch(r"(\d+)(?:\s*[–-]\s*(\d+))?", part)
        if not m:
            return None
        a, b = int(m.group(1)), int(m.group(2) or m.group(1))
        if b < a or b - a + 1 > 50:
            return None
        out += range(a, b + 1)
    return out


CHAPTER = re.compile(r"chương\s+(\d+)\s*[:.\-–—]\s*(.+)", re.I)


def subsection_test(d):
    """Hàm (tên style, chữ) -> có phải tiêu đề từ cấp hai không, để mục viết hoa toàn bộ không bị nhận là phần chính.
    "1. TÊN" gõ tay chỉ là mục khi tệp đã có chương; không có chương nào thì nó có thể chính là phần chính."""
    chapters = any(CHAPTER.fullmatch(" ".join(unicodedata.normalize("NFC", text(p._p)).split()))
                   or p.style is not None and p.style.name.casefold().startswith("heading 1") for p in d.paragraphs)
    typed = re.compile(r"\d+\.(\d+(\.\d+)*\.?)?\s" if chapters else r"\d+(\.\d+)+\.?\s")
    return lambda name, s: bool(re.match(r"heading [2-9]", name) or not name.startswith("heading") and typed.match(s))


def signature_line(t):
    """Dòng ngắn như tên người ký, ngày tháng; câu có dấu chấm cuối là văn xuôi, vẫn kiểm như thường."""
    t = t.strip()
    return bool(t) and len(t.split()) <= SHORT_LINE and t[-1] not in ".!?"


def template_line_looks(template):
    """{chữ của dòng ngắn trong mẫu: [(căn lề, có đậm), ...] theo thứ tự xuất hiện}. Dòng ký có chữ cố định thì so thẳng với
    dòng cùng chữ, không cần biết tiêu đề của trang đó dùng style gì."""
    looks = {}
    for p in template.paragraphs:
        if p.text.strip() and len(p.text.split()) <= SHORT_LINE:
            jc = inherited(template, p._p, f"{W}jc")
            looks.setdefault(" ".join(p.text.split()).casefold(), []).append((
                jc.get(f"{W}val") if jc is not None else "left",
                any(is_bold(template, r, p._p) for r in p._p.iter(f"{W}r") if text(r).strip())))
    return looks


def template_part_looks(doc, template):
    """{tên phần cấp 1 của bài: (các kiểu căn lề, có dòng đậm)} của đoạn ngắn trong phần cùng tên ở mẫu. Tên phần trong mẫu có thể
    gõ tay nên so theo chữ. Dùng cho dòng ký tên, dòng nhận xét: chữ đã thay nên không so được từng đoạn."""
    name = lambda s: " ".join(s.split()).casefold()
    parts = {name(p.text) for p in doc.paragraphs if p.style.name == "Heading 1" or p.style.name.startswith("Heading 1 ")}
    looks, part = {}, None
    for p in template.paragraphs:
        if name(p.text) in parts:
            part = name(p.text)
        elif CHAPTER.fullmatch(" ".join(p.text.split())) or p.text.isupper() and "<" not in p.text:
            part = None  # tiêu đề gõ tay của phần khác: không gộp dáng của phần đó vào phần trước
        elif part and signature_line(p.text):
            jc = inherited(template, p._p, f"{W}jc")
            aligns, bold = looks.get(part, (set(), False))
            looks[part] = (aligns | {jc.get(f"{W}val") if jc is not None else "left"},
                           bold or any(is_bold(template, r, p._p) for r in p._p.iter(f"{W}r") if text(r).strip()))
    return looks


def template_section_changes(doc, template):
    """Mục cấp hai thiếu hoặc đổi thứ tự so với mẫu, xét từng phần chính có cùng tên ở hai tệp. Mục mẫu ghi là ví dụ, gợi ý,
    không bắt buộc thì bỏ qua; mục mẫu ghi bắt buộc thì nêu riêng. Chỉ nhắc đối chiếu, không kết luận bài sai."""
    # shortcut: chương mà mẫu chỉ có chỗ điền tên thì không so mục con; cần thì ghép chương theo số
    SAMPLE, MUST = "minh họa", "bắt buộc"
    sample_name = re.compile(r"[<>\[\]…]|\.{3}|^(?:tên (?:tiểu )?mục|mục|nội dung)(?: \d+)?$")
    # Chỉ nhận câu nói về chính các mục: "Nêu ví dụ cho từng khái niệm" là hướng dẫn nội dung.
    section = r"\bmục(?! tiêu| đích| lục)"
    sample_note = re.compile(section + r"(?: (?:ví dụ|minh họa|gợi ý)|[^.]*(?:là (?:ví dụ|minh họa|gợi ý)|t(?:ùy|uỳ)|không bắt buộc|có thể (?:thay|đổi|bỏ|thêm|điều chỉnh)))"
                             r"|(?:gợi ý|có thể (?:bỏ|đổi|thay))(?: (?:các|tên|một số))* " + section)
    must_note = re.compile(section + r"[^.]*bắt buộc|bắt buộc[^.]*" + section)

    def parts(d):
        out, default, cur, numbered, is_sub = {}, {}, None, False, subsection_test(d)
        for p in d.paragraphs:
            name = p.style.name.casefold() if p.style is not None else ""
            s = " ".join(unicodedata.normalize("NFC", text(p._p)).split())
            if not s or name.startswith(("toc", "mục lục", "table of figures", "caption")) or re.search(r"\.{3,}\s*\d+$", s):
                continue
            m = CHAPTER.fullmatch(s)
            if len(s) <= 180 and (m or name.startswith("heading 1") or s.isupper() and not is_sub(name, s)):
                cur, numbered = (m[2] if m else s).casefold(), bool(m)
                out.setdefault(cur, [])
            elif cur and len(s) <= 180 and (name.startswith("heading 2") or re.match(r"\d+\.\d+\.?\s" if numbered else r"\d+\.(\d+\.?)?\s", s)):
                s = re.sub(r"^\d+(\.\d+)*\.?\s+", "", s).casefold()
                note = re.search(r"\s*\(([^)]*(?:ví dụ|minh họa|gợi ý|nếu có|t(?:ùy|uỳ)|bắt buộc)[^)]*)\)", s)
                kind = default.get(cur, "")
                if note:
                    s = (s[:note.start()] + s[note.end():]).strip()
                    kind = MUST if "bắt buộc" in note[1] and "không bắt buộc" not in note[1] else SAMPLE
                out[cur].append([s, SAMPLE if sample_name.search(s) else kind])
            elif cur:
                s = s.casefold()
                kind = SAMPLE if sample_note.search(s) else MUST if must_note.search(s) else ""
                if kind and out[cur]:
                    out[cur][-1][1] = kind
                elif kind:
                    default[cur] = kind
        return out

    ref, got, changes = parts(template), parts(doc), []
    for part, names in ref.items():
        names = {s: kind for s, kind in names if kind != SAMPLE}
        if part not in got or not names:
            continue
        have = [s for s, _ in got[part]]
        kept = [s for s in names if s in have]
        lost = {label: [s for s in names if s not in kept and (names[s] == MUST) == must] for label, must in
                (("mẫu ghi bắt buộc", True), ("mẫu không ghi là bắt buộc hay ví dụ", False))}
        if 2 * len(kept) < len(names):
            changes.append(f"Đối chiếu mục con với mẫu, phần “{part}” thiếu {len(names) - len(kept)}/{len(names)} mục — "
                           + "; ".join(f"{label}: " + " / ".join(v) for label, v in lost.items() if v))
        else:
            changes += [f"Kiểm mục thiếu hoặc đổi tên so với mẫu, phần “{part}” — {label}: {s}" for label, v in lost.items() for s in v]
        if sorted(kept, key=have.index) != kept:
            changes.append(f"Kiểm thứ tự mục so với mẫu, phần “{part}” — mẫu: " + " / ".join(kept))
    return changes


def template_outline_changes(doc, template):
    """Chỉ nhắc đối chiếu các phần chính có mốc rõ. Không sửa hoặc xóa nội dung."""
    from difflib import SequenceMatcher
    front = ("mở đầu", "lời mở đầu", "lời nói đầu", "phần mở đầu")
    def main_part(s, h):
        # Dòng viết hoa trên bìa không phải phần chính; phần ghi "nếu có" thì được bỏ.
        return "nếu có" not in s and not blank(s) and (h or s in front or s.startswith(
            ("tóm tắt", "kết luận", "kiến nghị", "tài liệu tham khảo", "danh mục tài liệu", "phụ lục")))
    def blank(s):
        return bool(re.fullmatch(r"nội dung \d+|tên chương(?: \d+)?[\s.…]*|[\s.…_]+|<[^>]+>|\[[^]]+\]", s))
    def rows(d):
        is_sub = subsection_test(d)
        for p in d.paragraphs:
            name = p.style.name.casefold() if p.style is not None else ""
            if name.startswith(("toc", "table of figures", "mục lục", "caption")):
                continue
            s = " ".join(unicodedata.normalize("NFC", text(p._p)).split())
            if not s or len(s) > 180 or re.search(r"\.{3,}\s*\d+$", s):
                continue
            m = CHAPTER.fullmatch(s)
            heading = name in ("heading 1", "heading 1 không số") or (
                p._p.find(f"{W}pPr/{W}outlineLvl[@{W}val='0']") is not None)
            if not heading and re.match(r"^(?:từ khóa|từ khoá|keywords?)\s*:", s, re.I):
                continue
            if m or heading or s.isupper() and not is_sub(name, s):
                yield (m[2] if m else s).casefold(), bool(m or heading), int(m[1]) if m else None

    ref, out = list(rows(template)), list(rows(doc))
    if not ref or not out:
        return []
    names = {s for s,_,_ in out}
    changes = ["Còn tên chương minh họa của mẫu — " + s for s,h,n in out if (h or n) and len(s) > 8 and s not in front
               and any(blank(r) and r[0] in "<[" and s in r for r,_,_ in ref)]
    numbered = [(i,n) for i,(_,_,n) in enumerate(ref) if n is not None]
    if numbered:
        if len(numbered) < 2 or [n for _,n in numbered] != list(range(1, len(numbered)+1)):
            return []
        first, last = numbered[0][0], numbered[-1][0]
        # Dùng phần đứng ngay trước chương đầu làm mốc. Bìa, danh mục và chữ mẫu
        # không nhất thiết dùng Heading 1. Chỉ so khi mốc có thật ở cả hai tệp.
        if first == 0:
            return []
        # Bài thiếu chính phần đó thì lùi về phần trước nữa, phần thiếu vẫn nằm trong danh sách so.
        start = next((i for i in range(first-1, -1, -1) if ref[i][0] in names), None)
        positions = [i for i,(s,_,_) in enumerate(out) if start is not None and s == ref[start][0]]
        if len(positions) != 1:
            return changes
        lead = [s for s,h,_ in ref[start+1:first] if main_part(s, h)]
        expected = lead + [ref[i][0] for i,_ in numbered]
        opening = expected[len(lead)]
        changes += ["Kiểm phần thiếu hoặc đổi tên so với mẫu — " + s for s,h,_ in ref[last+1:]
                    if main_part(s, h) and s not in names]
        body = out[positions[0]+1:]
        # Giới hạn phần so để không lẫn phụ lục, tài liệu tham khảo: dừng trước phần đứng ngay sau
        # chương cuối của mẫu nếu bài có phần đó, không có thì dừng tại chương cuối.
        after = ref[last+1][0] if last + 1 < len(ref) else None
        ends = [i-1 for i,(s,_,_) in enumerate(body) if s == after]
        if len(ends) != 1:
            ends = [i for i,(s,_,_) in enumerate(body) if s == expected[-1]]
        if len(ends) != 1:
            return changes
        actual, numbers, started = [], [], False
        for s, h, n in body[:ends[0]+1]:
            if h or s in expected or not started:
                actual.append(s)
                numbers.append(n)
            started = started or (bool(n or h and s not in front) if blank(opening) else s == opening)
    else:
        expected = [s for s,h,_ in ref if h]
        actual, numbers = [s for s,h,_ in out if h], [n for _,h,n in out if h]
        if len(expected) < 2 or len(set(expected) & set(actual)) < 2:
            return []
    # Thay chỗ điền bằng tên chương của bài. Một chỗ điền thay cho một chương; từ hai chỗ liền nhau
    # là dãy minh họa nên số chương được khác mẫu. Phần Mở đầu không đánh số thì không được thay vào.
    filled, i, k = [], 0, 0
    while i < len(expected):
        j = i
        while j < len(expected) and blank(expected[j]):
            j += 1
        if j == i:
            filled.append(expected[i])
            k = actual.index(expected[i], k) + 1 if expected[i] in actual[k:] else k
            i += 1
            continue
        if j == len(expected):
            stop = len(actual)
        else:
            stop = actual.index(expected[j], k) if expected[j] in actual[k:] else min(k + j - i, len(actual))
        found = [actual[x] for x in range(k, stop) if actual[x] not in front or numbers[x]]
        filled += (found[:1] if j - i == 1 else found) or [re.sub(r"[<>\[\].…_]", "", expected[i]).strip() or "tên chương"]
        i, k = j, stop
    expected = filled
    if len(set(expected)) != len(expected) or any(re.search(r"\.{3}|…|<[^>]+>|\[[^]]+\]", s) for s in expected):
        return changes
    for op, i, j, a, b in SequenceMatcher(None, expected, actual, autojunk=False).get_opcodes():
        if op == "equal":
            continue
        if i != j:
            changes.append("Kiểm phần thiếu, đổi tên hoặc đổi vị trí so với mẫu — " + " / ".join(expected[i:j]))
        if a != b:
            changes.append("Kiểm phần thêm, đổi tên hoặc đổi vị trí so với mẫu — " + " / ".join(actual[a:b]))
    return changes


def check(path, profile="thesis", template=None):
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    from word_style import PROFILES, template_body
    prof = PROFILES[profile]
    doc = docx.Document(path)
    issues = []
    add = lambda code, msg: issues.append((code, msg))
    tpl, tpl_colors, tpl_count = {}, {}, {}
    if template:
        tdoc = docx.Document(template)
        for msg in template_outline_changes(doc, tdoc) + template_section_changes(doc, tdoc):
            add("F12", msg)
        part_looks, line_looks = template_part_looks(doc, tdoc), template_line_looks(tdoc)
        template_body(tdoc)  # mẫu đặt định dạng thân bài trên đoạn mẫu: so với định dạng nhìn thấy, như setup làm
        tpl = {el.get(f"{W}styleId"): canon(el) for el in tdoc.styles.element.iter(f"{W}style")}
        for root in [tdoc.element] + [s.header._element for s in tdoc.sections] + [s.footer._element for s in tdoc.sections]:
            for t, cols in colors_by_text(root):
                if cols - {"000000"}:
                    tpl_colors.setdefault(t, set()).update(cols)
                    tpl_count[t] = tpl_count.get(t, 0) + 1
        # F12: khổ giấy, hướng trang, lề từng phần như mẫu; lệch dưới 1 mm là do Word làm tròn.
        for i, s in enumerate(doc.sections):
            t = tdoc.sections[min(i, len(tdoc.sections) - 1)]
            for label, got, want in (("rộng trang", s.page_width, t.page_width), ("cao trang", s.page_height, t.page_height),
                                     ("lề trên", s.top_margin, t.top_margin), ("lề dưới", s.bottom_margin, t.bottom_margin),
                                     ("lề trái", s.left_margin, t.left_margin), ("lề phải", s.right_margin, t.right_margin)):
                if got is not None and want is not None and abs(got - want) > 36000:
                    add("F12", f"Phần {i + 1}: {label} {Emu(got).cm:.2f} cm, mẫu {Emu(want).cm:.2f} cm")
    else:  # không có mẫu: so với bộ đã chọn, nhắc chạy --template nếu tài liệu thật ra dựng trên mẫu
        want = dict(zip(("lề trên", "lề dưới", "lề trái", "lề phải"), prof["margins_cm"]), **{"rộng trang": 21, "cao trang": 29.7})
        for i, s in enumerate(doc.sections):
            for label, got in (("rộng trang", s.page_width), ("cao trang", s.page_height), ("lề trên", s.top_margin),
                               ("lề dưới", s.bottom_margin), ("lề trái", s.left_margin), ("lề phải", s.right_margin)):
                if got is not None and abs(Emu(got).cm - want[label]) > 0.1:
                    add("F12", f"Phần {i + 1}: {label} {Emu(got).cm:.2f} cm, bộ {profile} là {want[label]:g} cm "
                               f"(dựng trên mẫu của trường thì chạy lại với --template)")

    def from_template(sid, code):
        """Mẫu có style này thì mẫu thắng: True để bỏ phép so với mặc định; style đã bị sửa khác mẫu thì báo."""
        if sid not in tpl:
            return False
        el = doc.styles.element.find(f'{W}style[@{W}styleId="{sid}"]')
        if el is None or canon(el) != tpl[sid]:
            want, got = look(tdoc, sid), look(doc, sid)
            if want and got and prof["chapter_page"] and got["sang trang"] and \
                    any(st.get(f"{W}styleId") == "Heading1" for st in style_chain(doc, sid)):
                want["sang trang"] = True  # quy tắc của bộ: chương mở trang bằng style, thay cho Ctrl+Enter của mẫu
            if want is None or got is None:
                add(code, f"Style {style_name(doc, sid)!r} khác style cùng tên trong mẫu: sửa lại theo mẫu")
            elif want != got:  # khác ở XML mà nhìn giống nhau (thứ tự thuộc tính, rsid, font khai ở chỗ khác) thì bỏ qua
                diff = "; ".join(f"{k}: mẫu {want[k]}, tệp {got[k]}" for k in want if want[k] != got[k])
                add(code, f"Style {style_name(doc, sid)!r} khác mẫu ở {diff}: sửa lại theo mẫu")
        return True

    # F1: màu chữ đặt trực tiếp (thân, đầu trang, chân trang, chú thích) và trong những style tài liệu thực sự dùng.
    # Có mẫu: đoạn nào trong mẫu có chữ màu (dòng ISO đỏ trên bìa) thì đoạn cùng chữ trong tài liệu phải giữ đúng màu đó.
    parts = [doc.element] + [s.header._element for s in doc.sections] + [s.footer._element for s in doc.sections]
    used, seen = set(), {}
    for root in parts:
        for t, cols in colors_by_text(root):
            seen[t] = seen.get(t, 0) + 1
            if t in tpl_colors and cols != tpl_colors[t]:
                add("F1", f"Đoạn {t[:40]!r} (lần thứ {seen[t]} trong tệp) trong mẫu màu {', '.join(sorted(tpl_colors[t]))}, "
                          f"tài liệu màu {', '.join(sorted(cols))}: giữ màu của mẫu")
        for c in root.iter(f"{W}color"):
            p = next((a for a in c.iterancestors() if a.tag == f"{W}p"), None)
            if p is not None and text(p).strip() in tpl_colors:  # đã so với mẫu ở trên
                continue
            r = c.getparent().getparent()
            if not text(r).strip() and (c.get(f"{W}val") or "").upper() in set().union(*tpl_colors.values()):
                continue  # run rỗng mang màu của mẫu: không thấy được, dòng mẫu thiếu đã báo ở dưới
            if not_black(c):
                add("F1", f"Chữ màu {c.get(f'{W}val')} {c.get(f'{W}themeColor') or ''}: {text(c.getparent().getparent())[:50]!r}")
                break
        for tag in ("pStyle", "rStyle", "tblStyle"):
            used |= {e.get(f"{W}val") for e in root.iter(f"{W}{tag}")}
    for t, n in tpl_count.items():  # dòng cố định của mẫu (dòng tô màu) bị xóa hay sửa chữ
        if seen.get(t, 0) < n:
            add("F1", f"Dòng {t[:40]!r} của mẫu có {n} lần, tệp chỉ còn {seen.get(t, 0)}: dòng bị xóa hoặc sửa chữ, khôi phục theo mẫu")
    used.add("Normal")
    for sid in sorted(used):
        if sid in tpl:  # màu của style lấy theo mẫu; style bị sửa khác mẫu được báo ở dưới
            continue
        for st in style_chain(doc, sid):
            c = st.find(f"{W}rPr/{W}color")
            if not_black(c):
                add("F1", f"Style {st.get(f'{W}styleId')} có màu chữ {c.get(f'{W}val')} {c.get(f'{W}themeColor') or ''}")
                break

    # F1, F2: style Normal và Heading.
    counts = {}
    for p in doc.paragraphs:
        if len(p.text) > 80:
            counts[p.style.name] = counts.get(p.style.name, 0) + 1
    normal = doc.styles[max(counts, key=counts.get)] if counts else doc.styles["Normal"]
    defaults = doc.styles.element.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr/{W}rFonts")
    if normal.font.name is None and defaults is not None:
        normal.font.name = defaults.get(f"{W}ascii")
    pf = normal.paragraph_format
    if not from_template(normal.style_id, "F2"):
        if (normal.font.name or "").lower() != FONT.lower():
            add("F1", f"{normal.name} (style thân bài) dùng font {normal.font.name!r}, không phải {FONT}")
        if pf.alignment is None or pf.alignment != 3:  # 3 = JUSTIFY
            add("F2", f"{normal.name} (style thân bài) không căn đều hai bên (alignment = {pf.alignment})")
        lo, hi = prof["line_range"]
        line = pf.line_spacing if isinstance(pf.line_spacing, float) else None  # số đo pt (Exactly) thì không so được
        if pf.line_spacing is None or (line is not None and not lo - 0.01 <= line <= hi + 0.01):
            add("F2", f"{normal.name} (style thân bài) giãn dòng {pf.line_spacing}, bộ {profile} cần {lo}–{hi}")
        if pf.space_after is None or round(pf.space_after.pt) < 6:
            add("F2", f"{normal.name} (style thân bài) cách sau đoạn {pf.space_after.pt if pf.space_after else None} pt, cần từ 6 pt")
    for level in (1, 2, 3):
        try:
            st = doc.styles[f"Heading {level}"]
        except KeyError:
            add("F3", f"Thiếu style Heading {level}")
            continue
        if from_template(st.style_id, "F3"):
            got, want = heading_level(doc, st.style_id, level), heading_level(tdoc, st.style_id, level)
            if want and got != want:
                add("F3", f"Heading {level} đánh số khác mẫu (mẫu {want}, tệp {got}): giữ danh sách đa cấp và thụt của mẫu")
            continue
        fonts = st.element.find(f"{W}rPr/{W}rFonts")
        if fonts is not None and (fonts.get(f"{W}asciiTheme") or fonts.get(f"{W}hAnsiTheme")):
            add("F1", f"Heading {level} còn lấy font theo theme (asciiTheme), không phải {FONT}")
        if st.element.find(f"{W}pPr/{W}numPr/{W}numId") is None:
            add("F3", f"Heading {level} chưa gắn danh sách đa cấp (số chương, mục phải do Word đánh)")

    # Đoạn trong thân bài, sau tiêu đề đầu tiên (trước đó là trang bìa, mục lục).
    body = doc.element.body
    paragraphs = list(body.iter(f"{W}p"))
    body_texts = []  # (chữ, là chú thích?, trong danh mục tài liệu?, nhóm con của danh mục, mã trường) của đoạn thân bài, không kể mã
    in_refs, refs_level, group = False, None, None

    def opens_body(sname, outline):
        """Tiêu đề chương, mục: style Heading, hoặc style riêng của mẫu có mức đề cương (không phải mục lục, chú thích)."""
        return sname.startswith("heading") or (outline is not None and outline.get(f"{W}val") not in ("9", None)
                                               and not sname.startswith(("toc", "caption", "title", "table of figures")))

    owner = toc_owner(body)  # đoạn -> mã trường TOC chứa nó
    toc_line = lambda e: e in owner or bool(re.match(r"toc \d|table of figures", style_name(doc, para_style_id(e))))
    started = not any(opens_body(style_name(doc, para_style_id(e)), inherited(doc, e, f"{W}outlineLvl")) for e in paragraphs)
    if started:
        add("F3", "Không thấy tiêu đề nào (style Heading hay style có mức đề cương): đã kiểm từ trang đầu, kể cả trang bìa. "
                  "Tên chương, mục phải dùng style tiêu đề để Word đánh số và đưa vào mục lục")
    sect_orients = []
    for el in paragraphs:
        sp = el.find(f"{W}pPr/{W}sectPr")
        if sp is not None:
            sect_orients.append(sp)
    sect_orients.append(body.find(f"{W}sectPr"))
    sect_index = 0

    def section_info(sp):
        pg = sp.find(f"{W}pgSz")
        mar = sp.find(f"{W}pgMar")
        w, h = int(pg.get(f"{W}w")), int(pg.get(f"{W}h"))
        left, right = int(mar.get(f"{W}left", 1440)), int(mar.get(f"{W}right", 1440))
        return w > h, (w - left - right) / 1440  # ngang?, bề rộng khổ chữ (inch)

    rels = doc.part.rels
    bordered = set()
    chapter_open, under, flagged_sub = False, "", set()  # trong một Heading 1 có số?; tiêu đề cấp 1 gần nhất; đã báo
    no_page = []  # tiêu đề cấp 1 không mở trang mới (bộ có chapter_page)

    def starts_page(el):
        """Đoạn bắt đầu trang mới: ngắt trang trước (đoạn, style), hay đoạn ngay trước kết thúc bằng ngắt trang, ngắt phần."""
        pbb = inherited(doc, el, f"{W}pageBreakBefore")
        if pbb is not None and pbb.get(f"{W}val") not in ("0", "false"):
            return True
        prev = el.getprevious()
        return prev is None or prev.tag == f"{W}sectPr" or (prev.tag == f"{W}p" and (
            prev.find(f"{W}pPr/{W}sectPr") is not None
            or any(b.get(f"{W}type") == "page" for b in prev.iter(f"{W}br"))))
    if not template:
        part_looks, line_looks = {}, {}
    manual_number = __import__("re").compile(r"^(CHƯƠNG\s+\d+|\d+(\.\d+)+\.?\s)", __import__("re").IGNORECASE)
    for el in paragraphs:
        in_table = any(a.tag == f"{W}tc" for a in el.iterancestors())
        sid = para_style_id(el)
        sname = style_name(doc, sid)
        outline = inherited(doc, el, f"{W}outlineLvl")
        is_heading = any(sname.startswith(h) for h in HEADINGS) or sid.lower().startswith("heading") or \
            any(st.get(f"{W}styleId") == "Heading1" for st in style_chain(doc, sid)) or             (outline is not None and outline.get(f"{W}val") not in ("9", None))
        if opens_body(sname, outline):
            started = True
        landscape, width_in = section_info(sect_orients[min(sect_index, len(sect_orients) - 1)])
        if el.find(f"{W}pPr/{W}sectPr") is not None:
            sect_index += 1
        if not started:
            continue
        tbl = next((a for a in el.iterancestors() if a.tag == f"{W}tbl"), None)
        if tbl is not None and layout_table(tbl):
            continue
        t = text(el).strip()
        # Chú thích: style Caption của Word hoặc của mẫu, hoặc "Bảng 1.1. Tên" có dấu chấm, hai chấm sau số.
        # "Bảng 1.1 cho thấy ..." là câu thân bài nhắc tới bảng, không phải chú thích.
        cap = CAPTION_NO.match(t)
        is_cap = bool(cap) and not in_table and ("caption" in sname or t[cap.end():cap.end() + 2] in (". ", ": ")
                                                 or t[cap.end():] in ("", ".", ":"))
        fill = inherited(doc, el, f"{W}shd")
        fonts = {(run_font(doc, r, el) or FONT).lower() for r in el.iter(f"{W}r") if text(r).strip()}
        is_code = bool(fonts) and fonts <= MONO
        if not is_code and t:
            if opens_body(sname, outline):  # chỉ mục "Tài liệu tham khảo" chứa nguồn, kể cả các nhóm con của nó
                digits = "".join(ch for ch in sname if ch.isdigit())
                level = int(digits) if sname.startswith("heading") and digits else \
                    int(outline.get(f"{W}val")) + 1 if outline is not None else 1
                if in_refs and level > refs_level:  # nhóm con, kể cả "Tài liệu tham khảo tiếng Anh"
                    group = t
                elif REF_HEADING.search(t):
                    in_refs, refs_level, group = True, level, t
                elif refs_level is not None and level <= refs_level:
                    in_refs, refs_level, group = False, None, None
            if not toc_line(el):  # dòng mục lục, danh mục lặp lại chú thích và tiêu đề: không đếm lại, không dò lượt nhắc
                body_texts.append((t, is_cap, in_refs, group, "".join(i.text or "" for i in el.iter(f"{W}instrText")),
                                   text_outside(el, CITE_FIELD).strip(), text_outside(el, REF_FIELD).strip()))
        if fill is not None and (fill.get(f"{W}fill") or "auto").upper() not in ("AUTO", "FFFFFF") and not is_code:
            add("F5", f"Đoạn có nền màu {fill.get(f'{W}fill')} mà không phải mã nguồn: {t[:50]!r}")
        if is_code and (fill is None or (fill.get(f"{W}fill") or "").upper() not in CODE_FILL):
            pass  # mã không nền là được
        for f in fonts - MONO:
            if f != FONT.lower():
                add("F1", f"Font {f!r} trong đoạn: {t[:50]!r}")
                break
        runs = [r for r in el.iter(f"{W}r") if text(r).strip()]
        if runs and is_cap:
            if sid in tpl and sid != normal.style_id:  # chú thích dùng style riêng của mẫu: giữ đúng style đó
                bare = el.makeelement(f"{W}r", {})
                want = (is_bold(doc, bare, el), is_italic(doc, bare, el))
                if any((is_bold(doc, r, el), is_italic(doc, r, el)) != want for r in runs):
                    add("F3", f"Chú thích bị sửa in đậm, in nghiêng khác style {style_name(doc, sid)!r} của mẫu: {t[:50]!r}")
            else:
                # Khảo sát 22 quy định (references/survey.md): tên bảng in đậm 5/6, tên hình in đậm 4/5.
                note = " (mặc định của skill; có mẫu của trường thì chạy lại với --template)"
                if t.startswith(("Bảng", "Table")) and not all(is_bold(doc, r, el) for r in runs):
                    add("F3", f"Tên bảng phải in đậm{note}: {t[:50]!r}")
                if t.startswith(("Hình", "Figure")) and (not all(is_bold(doc, r, el) for r in runs) or any(is_italic(doc, r, el) for r in runs)):
                    add("F3", f"Tên hình phải in đậm, không nghiêng{note}: {t[:50]!r}")
        if opens_body(sname, outline) and t and not is_cap and not toc_line(el):
            direct = el.find(f"{W}pPr/{W}numPr/{W}numId")
            numbered = direct.get(f"{W}val") != "0" if direct is not None else heading_level(doc, sid, 1) is not None
            digits = "".join(ch for ch in sname if ch.isdigit())
            lvl = int(digits) if sname.startswith("heading") and digits else \
                int(outline.get(f"{W}val")) + 1 if outline is not None else 1
            if lvl == 1:
                chapter_open, under = numbered, t
                if prof["chapter_page"] and not starts_page(el):
                    no_page.append(t)
            elif numbered and not chapter_open and under not in flagged_sub:
                flagged_sub.add(under)
                add("F3", f"Mục con có số dưới tiêu đề không số {under[:40]!r}: Word đếm nó vào chương 1 hay chương trước, "
                          f"số chương, mục, bảng, hình sau đó lệch. Dùng style 'Heading 2 Không số' (ws.UNNUMBERED_2): {t[:50]!r}")
        if is_heading:
            if sname.startswith("heading") and manual_number.match(t) and el.find(f"{W}pPr/{W}numPr") is None:
                add("F3", f"Tiêu đề gõ số tay (Word đã đánh số): {t[:50]!r}")
            bdr = inherited(doc, el, f"{W}pBdr")
            where = "đoạn" if el.find(f"{W}pPr/{W}pBdr") is not None else f"style {sname!r}"
            if opens_body(sname, outline) and bdr is not None and where not in bordered and \
                    any(b.get(f"{W}val") not in ("nil", "none") for b in bdr):
                bordered.add(where)
                add("F3", f"Tiêu đề có đường kẻ (viền của {where}, kể cả khi mẫu có): bỏ viền: {t[:50]!r}")
            continue
        has_drawing = el.find(f".//{W}drawing") is not None
        bold_runs = [text(r) for r in el.iter(f"{W}r") if text(r).strip() and is_bold(doc, r, el)]
        first_row = in_table and next((a for a in el.iterancestors() if a.tag == f"{W}tr"), None) is not None and \
            next(a for a in el.iterancestors() if a.tag == f"{W}tbl").find(f"{W}tr") is next(a for a in el.iterancestors() if a.tag == f"{W}tr")
        aligns, bold_line = part_looks.get(" ".join(under.split()).casefold(), ((), False)) if signature_line(t) else ((), False)
        same = line_looks.get(" ".join(t.split()).casefold()) if not in_table else None
        if same:  # mỗi dòng của mẫu chỉ đối chiếu một lần: cùng chữ lặp thêm ở chỗ khác thì kiểm như thường
            align, bold_line = same.pop(0)
            aligns = {align}
        if bold_runs and not first_row and not CAPTION.match(t) and not (bold_line and not in_table):
            add("F8", f"In đậm ngoài tiêu đề: {bold_runs[0][:40]!r} trong {t[:50]!r}")
        # công thức trên dòng riêng căn giữa, không căn đều như câu văn: dòng chữ là công thức, hay công thức kèm số "(2.1)"
        formula = text_formula(t) or (el.find(f".//{M}oMath") is not None and FORMULA_NO.sub("", t).strip() == "")
        if not in_table and not has_drawing and t and not is_code and not formula and not CAPTION.match(t) and \
                not REFERENCE.match(t) and not in_refs:
            jc = inherited(doc, el, f"{W}jc")
            if (jc is None or jc.get(f"{W}val") != "both") and (jc.get(f"{W}val") if jc is not None else "left") not in aligns:
                add("F2", f"Đoạn nội dung không căn đều hai bên ({jc.get(f'{W}val') if jc is not None else 'left'}): {t[:50]!r}")
        if has_drawing:
            for crop in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}srcRect"):
                if any(int(crop.get(k, 0) or 0) for k in "ltrb"):
                    add("F6", "Ảnh bị cắt bằng Word: phần cắt đi vẫn nằm trong tệp và khôi phục được. Ảnh có thông tin "
                              f"riêng thì cắt hoặc chụp lại ảnh gốc rồi chèn lại: {t[:40]!r}")
            for blip in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
                rid = blip.get(qn("r:embed"))
                ext = next(el.iter("{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}extent"), None)
                if rid not in rels or ext is None:
                    continue
                img = Image.from_blob(rels[rid].target_part.blob)
                ratio = img.px_width / img.px_height
                shown_in = int(ext.get("cx")) / 914400
                if img.px_width >= 1000 and shown_in < 0.6 * width_in:
                    add("F6", f"Ảnh {img.px_width}x{img.px_height} px chỉ rộng {shown_in:.1f} in trên khổ chữ {width_in:.1f} in: có thể khó đọc")

    # F10: chữ lỗi trường Word (cả mục lục trước chương đầu), tham chiếu tới bảng, hình, tài liệu không có, số chú thích trùng.
    for el in paragraphs:
        m = FIELD_ERROR.search(text(el))
        if m:
            add("F10", f"Chữ lỗi trường Word {m.group(0)!r}: cập nhật trường (Update Field), sửa tham chiếu hỏng rồi kiểm lại")
    # F10: liên kết nội bộ (mục lục, tham chiếu chéo, trích dẫn) phải trỏ tới dấu trang có thật; dòng mục lục bấm tới
    # đâu thì số trang phải lấy từ đó. Chữ hiển thị vẫn đúng cho tới lần cập nhật trường kế tiếp, nên chỉ XML mới lộ lỗi.
    names = [b.get(f"{W}name") for b in body.iter(f"{W}bookmarkStart")]
    marks = set(names)
    for name in sorted({n for n in names if names.count(n) > 1}):
        add("F10", f"Hai dấu trang cùng tên {name!r}: trích dẫn, tham chiếu tới nó chỉ trỏ được một chỗ; đặt tên riêng cho mỗi đích")
    for el in paragraphs:
        for f in fields(el):
            m = re.match(r"\s*(?:NOTEREF|REF)\s+(\S+)(.*)", f)
            if m and "\\h" not in m.group(2):
                add("F13", f"Trường tham chiếu tới {m.group(1)!r} thiếu \\h nên người đọc không bấm tới đích được: "
                           f"{text(el).strip()[:50]!r}")
        instr = "".join(i.text or "" for i in el.iter(f"{W}instrText"))
        anchors = [h.get(f"{W}anchor") for h in el.iter(f"{W}hyperlink") if h.get(f"{W}anchor")]
        anchors += re.findall(r'HYPERLINK\s+\\l\s+"([^"]+)"', instr)
        pagerefs = re.findall(r"PAGEREF\s+(\S+)", instr)
        targets = re.findall(r"(?<![A-Z])(?:NOTEREF|REF)\s+(\S+)", instr)
        for a in dict.fromkeys(anchors + pagerefs + targets):
            if a not in marks:
                add("F10", f"Liên kết hay trường trỏ tới dấu trang {a!r} không có trong tệp (bấm không tới đâu, cập nhật "
                           f"trường sẽ ra lỗi): {text(el).strip()[:50]!r}")
    # F10: mục lục. Có tiêu đề “Mục lục” thì phải có trường mục lục chính; danh mục bảng, hình (TOC \c, \a hay \t chỉ lấy
    # style chú thích) không thay được nó. Dòng mục lục, danh mục không còn trường cùng loại là chữ tĩnh. Mỗi dòng phải
    # trỏ tới đoạn cùng tên: so nguyên tên sau khi bỏ tiền tố số và số trang, số nằm trong tên vẫn giữ.
    kinds = [toc_kind(f) for f in fields(body) if re.match(r"\s*TOC\b", f)]
    # Dòng của danh mục lấy chú thích cũng có thể mang style “TOC 1” (\t "Caption Table,1"), nên xét dòng nằm trong
    # trường TOC nào chứ không xét style.
    toc_lines = [el for el in paragraphs if re.match(r"toc \d|table of figures", style_name(doc, para_style_id(el)))]
    if any(text(el).strip().upper() == "MỤC LỤC" for el in paragraphs) and "main" not in kinds:
        add("F10", "Có tiêu đề “Mục lục” nhưng không có trường mục lục chính theo cấp tiêu đề (danh mục bảng, hình không "
                   "tính): chèn References > Table of Contents (hoặc ws.toc) ngay dưới tiêu đề rồi cập nhật trường")
    static = [el for el in toc_lines if el not in owner]
    if static:
        add("F10", f"{len(static)} dòng mục lục, danh mục là chữ tĩnh, không nằm trong trường TOC nào: thêm, đổi tiêu đề thì "
                   f"không cập nhật được: {text(static[0]).strip()[:40]!r}")
    holder = {b.get(f"{W}name"): next((a for a in b.iterancestors() if a.tag == f"{W}p"), None) for b in body.iter(f"{W}bookmarkStart")}
    for el in toc_lines:
        links = [h.get(f"{W}anchor") for h in el.iter(f"{W}hyperlink") if h.get(f"{W}anchor")] + \
            re.findall(r'HYPERLINK\s+\\l\s+"([^"]+)"', "".join(fields(el)))
        # Dòng của trường TOC bật liên kết (\h) mà không còn liên kết: bấm không tới mục, dù số trang còn trường hay gõ tay.
        if text(el).strip() and el in owner and re.search(r"\\h\b", owner[el]) and not links:
            add("F10", f"Dòng mục lục mất liên kết (bấm không tới mục): cập nhật toàn bộ mục lục: {text(el).strip()[:50]!r}")
        pagerefs = re.findall(r"PAGEREF\s+(\S+)", "".join(fields(el)))
        if links and pagerefs and set(links) != set(pagerefs):  # chỉ dòng mục lục: đoạn thân bài có thể có hai tham chiếu riêng
            add("F10", f"Dòng mục lục bấm tới {links[0]!r} nhưng số trang lấy từ {pagerefs[0]!r}: {text(el).strip()[:50]!r}")
        goes = links or pagerefs
        target = holder.get(goes[0]) if goes else None
        if target is not None and toc_name(text(target)) and toc_name(text(el), line=True) != toc_name(text(target)):
            add("F10", f"Dòng mục lục {text(el).strip()[:40]!r} trỏ tới đoạn khác tên {text(target).strip()[:40]!r}: cập nhật toàn bộ mục lục")
    captions, refs, first_ref, cited, regrouped = {}, {}, {}, {}, False  # refs: số -> các nhóm có số đó
    has_ref_heading = any(r[2] for r in body_texts)
    typed_caps, typed_cites, typed_mentions, cap_cites = [], [], [], []
    for t, is_cap, in_refs, group, instr, plain, unlinked in body_texts:
        m = CAPTION_NO.match(t)
        if is_cap and "SEQ" not in instr:
            typed_caps.append(t)
        if is_cap:
            key = f"{m.group(1)} {m.group(2)}"
            if key in captions:
                add("F10", f"Số {key} dùng hai lần: {captions[key][:40]!r} và {t[:40]!r}")
            captions.setdefault(key, t)
            if CITE.search(plain):  # chú thích cũng có thể dẫn nguồn ("(nguồn: [4, tr. 5])"), kiểm trước khi bỏ qua
                typed_cites.append(t)
                cap_cites.append(t)
            continue
        if REFERENCE.match(t) and (in_refs or not has_ref_heading):  # có tiêu đề danh mục thì chỉ tin mục đó
            n = int(t[1:t.index("]")])
            if (group, n) in first_ref:  # trùng số trong cùng một nhóm, ở nhóm nào cũng báo
                add("F10", f"Danh mục có hai mục cùng số [{n}]: {first_ref[group, n][:40]!r} và {t[:40]!r}")
            first_ref.setdefault((group, n), t)
            refs.setdefault(n, []).append(group)
            if len(set(refs[n])) > 1 and not regrouped:
                regrouped = True
                add("F10", f"Danh mục đánh số lại theo nhóm ([{n}] có ở cả {refs[n][0]!r} và {group!r}): "
                           f"máy không biết trích [{n}] trỏ tới mục nào, đối chiếu tay")
            continue
        for mm in MENTION.finditer(t):
            cited.setdefault(f"{mm.group(1).capitalize()} {mm.group(2)}", t)
        if MENTION.search(unlinked):  # nhắc bảng, hình bằng chữ, không phải trường REF bấm được
            typed_mentions.append(t)
        # Trích dẫn là trường REF tới danh mục đánh số tự động: đích đã kiểm ở trên; phần chữ còn lại vẫn kiểm như thường.
        if CITE.search(plain) and not re.search(r"ADDIN|CITATION", instr):  # Zotero, Mendeley, Word chèn trích dẫn bằng trường
            typed_cites.append(t)
        for mm in CITE.finditer(plain):
            nums = cited_numbers(mm.group(1))
            if nums is None:
                add("F10", f"Trích dẫn {mm.group(0)!r} bất thường (khoảng ngược, quá rộng hay viết lạ): xem lại: {t[:50]!r}")
            for n in nums or ():
                cited.setdefault(n, t)
    for key, t in cited.items():
        if isinstance(key, str) and key not in captions:
            add("F10", f"Nhắc {key} nhưng không có chú thích nào mang số đó: {t[:50]!r}")
    if no_page:
        add("F3", f"{len(no_page)} tiêu đề chương không bắt đầu trang mới: đặt “ngắt trang trước” cho style Heading 1 "
                  f"(ws.setup làm sẵn), không chèn Ctrl+Enter: {no_page[0][:40]!r}")
    if typed_caps:
        add("F3", f"{len(typed_caps)} chú thích gõ số tay, không có trường SEQ: chèn hay xóa một hình, bảng thì số không tự đổi. "
                  f"Dùng ws.table, ws.picture hoặc References > Insert Caption của Word: {typed_caps[0][:40]!r}")
    if typed_mentions:
        add("F13", f"{len(typed_mentions)} đoạn nhắc bảng, hình bằng chữ tĩnh, không phải trường tham chiếu: người đọc không bấm "
                   f"tới được và số không tự đổi. Bỏ lời nhắc thừa trước (R7), lời nhắc còn cần thì dùng “Bảng {{ref:...}}” "
                   f"hoặc Insert Cross-reference: {typed_mentions[0][:40]!r}")
    if typed_cites:
        where = f" (trong đó {len(cap_cites)} chú thích)" if cap_cites else ""
        add("F10", f"{len(typed_cites)} đoạn có trích dẫn gõ tay{where}, không phải trường: người đọc không bấm tới nguồn được và số không "
                   f"tự đổi khi thêm, bớt nguồn. Dùng {{cite:...}} với ws.references, Insert Cross-reference của Word hoặc "
                   f"Zotero, Mendeley: {typed_cites[0][:40]!r}")
    # Danh mục của ws.references: mục là đoạn đánh số tự động chứa dấu trang TLTK_, số là thứ tự của đoạn trong danh sách.
    text_refs, count, numbered = bool(refs), {}, {}
    for el in paragraphs:
        num = inherited(doc, el, f"{W}numPr/{W}numId")
        if num is not None:
            count[num.get(f"{W}val")] = count.get(num.get(f"{W}val"), 0) + 1
        for name in [b.get(f"{W}name") for b in el.iter(f"{W}bookmarkStart") if (b.get(f"{W}name") or "").startswith("TLTK_")]:
            if num is None or num.get(f"{W}val") == "0":
                add("F10", f"Đích trích dẫn {name!r} không nằm trong danh mục đánh số tự động: số trích dẫn sẽ sai")
                continue
            n = count[num.get(f"{W}val")]
            numbered[name] = f"[{n}]"
            refs.setdefault(n, []).append(None)
            if not text(el).strip():
                add("F10", f"Mục [{n}] của danh mục ({name!r}) không có nội dung: điền nguồn hoặc xóa mục và trích dẫn tới nó")
    # Chữ hiện của trích dẫn, tham chiếu phải khớp số của đích: đổi đích mà chưa cập nhật trường thì người đọc thấy số cũ.
    for el in paragraphs:
        # Chỗ của từng trường trích dẫn trong chữ của đoạn (\x00), để xem số trần có nằm trong cặp ngoặc không.
        marked = text_outside(el, CITE_FIELD, mark="\x00")
        spots = [i for i, ch in enumerate(marked) if ch == "\x00"]
        k = -1
        for code, shown in field_results(el):
            m = re.match(r"\s*REF\s+((?:TLTK|HB)_\w+)", code)
            if re.search(CITE_FIELD, code):
                k += 1
            want = (numbered.get(m.group(1)) if m.group(1).startswith("TLTK_") else bookmark_text(body, m.group(1))) if m else None
            if not want:
                continue
            # Trích dẫn hiện đúng “[11]”, hoặc số trần “11” khi ngoặc nằm ngoài trường (“[{REF … \* Arabic}, tr. 5]”).
            # Không xóa ký tự lạ rồi so: “[1, 1]” không phải “[11]”; số trần không có ngoặc bao quanh là mất ngoặc.
            if m.group(1).startswith("TLTK_"):
                same = shown.strip() == want
                if shown.strip() == want.strip("[]") and k < len(spots):
                    before, after = marked[:spots[k]], marked[spots[k]:]
                    same = before.rfind("[") > before.rfind("]") and after.find("]") != -1 and \
                        (after.find("[") == -1 or after.find("[") > after.find("]"))
            else:
                same = shown.strip() == want.strip()
            if not same:
                add("F10", f"Trường tới {m.group(1)!r} đang hiện {shown.strip()!r} nhưng đích là {want.strip()!r}: cập nhật trường "
                           f"rồi đọc lại xem câu có đúng nguồn, đúng bảng không: {text(el).strip()[:40]!r}")
    nums = sorted(k for k in cited if isinstance(k, int))
    if nums and not refs:
        add("F10", f"Có trích dẫn [{nums[0]}] mà không thấy danh mục tài liệu dạng \"[n] ...\"; danh mục đánh số tự động thì đối chiếu tay")
    elif refs:
        if text_refs and not has_ref_heading:
            add("F10", "Không thấy tiêu đề \"Tài liệu tham khảo\": đã coi mọi đoạn mở đầu bằng [n] là nguồn, kể cả câu thân bài; "
                       "đối chiếu tay các trích dẫn với danh mục")
        for n in nums:
            if n not in refs:
                add("F10", f"Trích [{n}] nhưng danh mục tài liệu không có mục [{n}]: {cited[n][:50]!r}")

    # F6: không quay trang. Sơ đồ rộng thì vẽ lại theo chiều dọc hoặc tách hình.
    n_land = sum(section_info(sp)[0] for sp in sect_orients if sp is not None)
    if n_land:
        add("F6", f"{n_land} section trang ngang: giữ mọi trang dọc, vẽ lại sơ đồ rộng theo chiều dọc hoặc tách thành nhiều hình")

    # F9: gạch đầu dòng ngắn, do Word đánh, thụt vừa phải.
    try:
        numbering = doc.part.numbering_part.element
    except NotImplementedError:  # tệp không có numbering.xml
        numbering = None
    used_nums = {e.get(f"{W}val") for e in body.iter(f"{W}numId")}
    for sid in used:
        for st in style_chain(doc, sid):
            e = st.find(f"{W}pPr/{W}numPr/{W}numId")
            if e is not None:
                used_nums.add(e.get(f"{W}val"))
    if numbering is not None:
        abstract_of = {n.get(f"{W}numId"): n.find(f"{W}abstractNumId").get(f"{W}val") for n in numbering.findall(f"{W}num")}
        for a in numbering.findall(f"{W}abstractNum"):
            if a.get(f"{W}abstractNumId") not in {abstract_of.get(n) for n in used_nums}:
                continue
            for lvl in a.findall(f"{W}lvl"):
                fmt, txt = lvl.find(f"{W}numFmt"), lvl.find(f"{W}lvlText")
                if fmt is None or fmt.get(f"{W}val") != "bullet" or txt is None:
                    continue
                ch = txt.get(f"{W}val") or ""
                if ch in LONG_DASH_BULLETS:
                    add("F9", f"Gạch đầu dòng là {ch!r} (gạch dài): dùng gạch ngắn \"-\" hoặc \"•\"")
    code_only = lambda el: {(run_font(doc, r, el) or FONT).lower() for r in el.iter(f"{W}r") if text(r).strip()} <= MONO
    code_only_text = lambda el: bool(text(el).strip()) and code_only(el)
    no_list = lambda el: el in owner or opens_body(style_name(doc, para_style_id(el)), inherited(doc, el, f"{W}outlineLvl")) or \
        any(a.tag == f"{W}tc" for a in el.iterancestors()) or code_only(el)
    for msg in list(check_lists(doc, tdoc if template else None)) + list(check_typed_numbers(doc, paragraphs, no_list)):
        add("F9", msg)
    for msg in list(check_formulas(doc, paragraphs, code_only_text, owner)) + list(check_template_formulas(doc, tdoc) if template else []):
        add("F14", msg)
    deep, faked, under = set(), set(), None  # under: chỗ chữ của tiêu đề đánh số gần nhất phía trên
    for i in list_items(doc, headings=True):
        if i["heading"]:
            under = i["left"]
            continue
        # dưới mục, tiểu mục thì ký hiệu đứng ở chỗ chữ của tiêu đề (ws.bullets level=2, 3), nên được phép vào sâu hơn
        if i["fmt"] == "bullet" and i["ilvl"] == 0 and i["left"] > 1440 and i["num"] not in deep and \
                (under is None or abs(i["first"] - under) > LIST_TOL):
            deep.add(i["num"])
            add("F9", f"Danh sách cấp 1 thụt {i['left'] / 567:.1f} cm: chữ của gạch đầu dòng nên cách lề không quá 2,5 cm")
        shown = "".join({f"{W}br": "\n", f"{W}tab": "\t"}.get(e.tag, e.text or "") for e in i["p"].iterfind(f"{W}r/*")
                        if e.tag in (f"{W}t", f"{W}br", f"{W}tab"))
        if re.search(r"\n(\t| {2})", shown) and i["num"] not in faked:
            faked.add(i["num"])
            add("F9", f"Ý của danh sách dùng ngắt dòng tay rồi tab hay dấu cách để giả thụt treo: bỏ đi, đặt thụt treo: {shown.strip()[:40]!r}")
    for el in paragraphs:
        t = text(el)
        if TYPED_BULLET.match(t) and inherited(doc, el, f"{W}numPr") is None and                 not ({(run_font(doc, r, el) or FONT).lower() for r in el.iter(f"{W}r") if text(r).strip()} <= MONO):
            add("F9", f"Gõ tay ký tự đầu dòng thay vì dùng danh sách của Word: {t[:50]!r}")
        # dấu ngắt ẩn ngay sau "/" trong đường dẫn ở ô bảng là chỗ xuống dòng ws.table cố ý đặt, không phải dấu vết văn máy
        bad = sorted({INVISIBLE[c] for k, c in enumerate(t) if c in INVISIBLE and not (c == "\u200b" and t[k - 1:k] == "/")})
        if bad:
            add("C8", f"Ký tự ẩn {', '.join(bad)} (máy kiểm tra coi là dấu hiệu văn máy): {t.replace(chr(0x200b), '|')[:50]!r}")
        fonts = {(run_font(doc, r, el) or FONT).lower() for r in el.iter(f"{W}r") if text(r).strip()}
        if ('"' in t or "'" in t) and not REFERENCE.match(t) and not (fonts and fonts <= MONO) and not any(
                a.tag == f"{W}tc" for a in el.iterancestors()):
            add("C2", f"Ngoặc thẳng trong tài liệu Word (Word tự đổi thành “ ” khi gõ): {t[:50]!r}")

    # F11: thuộc tính tệp không để lộ công cụ sinh ra tệp.
    cp = doc.core_properties
    for field in ("author", "last_modified_by", "comments", "title", "subject", "keywords"):
        v = getattr(cp, field) or ""
        if "python-docx" in v.lower() or "docx4j" in v.lower() or "generated" in v.lower():
            add("F11", f"Thuộc tính tệp {field} = {v!r}: đặt tên người viết, xoá chú thích của công cụ")
    if not (cp.author or "").strip():
        add("F11", "Thuộc tính tệp chưa có tác giả")

    # Văn phong: máy quét check.py trên chữ của tệp (bỏ khối mã).
    prose = _prose_module()
    if prose is None:
        print("Không thấy check.py của skill humanize-writing: bỏ qua phần quét văn phong.", file=sys.stderr)
    else:
        texts = []
        for el in paragraphs:
            fonts = {(run_font(doc, r, el) or FONT).lower() for r in el.iter(f"{W}r") if text(r).strip()}
            texts.append("" if (fonts and fonts <= MONO) or toc_line(el) else prose_text(el))
        # Số thứ tự ô bảng của từng đoạn (ô lồng trong ô lấy ô trong cùng). Không dùng id(): lxml tạo lại đối tượng.
        cell_of = {}
        for i, tc in enumerate(body.iter(f"{W}tc")):
            for p in tc.iter(f"{W}p"):
                cell_of[p] = i
        cells = {no: cell_of[el] for no, el in enumerate(paragraphs, 1) if el in cell_of}
        # Bìa phụ lặp bìa chính là chủ ý: mỗi dòng trước tiêu đề đầu tiên là một ô riêng nên repeats() không so chúng.
        first = next((no for no, el in enumerate(paragraphs, 1)
                      if opens_body(style_name(doc, para_style_id(el)), inherited(doc, el, f"{W}outlineLvl"))), 1)
        cells.update({no: -no for no in range(1, first)})
        for no, code, hit in prose.scan(texts):
            if code == "C8":  # đã báo một lần cho mỗi đoạn ở trên
                continue
            add(code, f"Văn phong: {hit!r} trong {texts[no - 1][:60]!r}")
        for code, msg in prose.extras(texts, cells):
            add(code, msg)

    # F4, F7: bảng.
    for ti, tbl in enumerate(doc.tables, 1):
        trs = tbl._tbl.findall(f"{W}tr")
        if not trs or layout_table(tbl._tbl):
            continue
        if len(trs) == 1 and len(trs[0].findall(f"{W}tc")) == 1:
            # Bảng một ô là một khung (hộp lệnh, ô lưu ý): chỉ khối mã nguồn được tô nền.
            tc = trs[0].find(f"{W}tc")
            fills = {(e.get(f"{W}fill") or "auto").upper() for e in tc.iter(f"{W}shd")} - {"AUTO", "FFFFFF"}
            fonts = {(run_font(doc, r, p) or FONT).lower() for p in tc.iter(f"{W}p") for r in p.iter(f"{W}r") if text(r).strip()}
            if fills and not (fonts and fonts <= MONO):
                add("F5", f"Khung (bảng {ti}) có nền {sorted(fills)[0]} mà không phải mã nguồn: {text(tc).strip()[:50]!r}")
            continue
        for tc in trs[0].findall(f"{W}tc"):
            for p in tc.findall(f"{W}p"):
                t = text(p).strip()
                if not t:
                    continue
                jc = inherited(doc, p, f"{W}jc")
                if jc is None or jc.get(f"{W}val") != "center":
                    add("F4", f"Bảng {ti}: ô tiêu đề {t!r} chưa căn giữa")
                if not all(is_bold(doc, r, p) for r in p.iter(f"{W}r") if text(r).strip()):
                    add("F4", f"Bảng {ti}: ô tiêu đề {t!r} chưa in đậm")
        for shd in tbl._tbl.iter(f"{W}shd"):
            if (shd.get(f"{W}fill") or "auto").upper() not in ("AUTO", "FFFFFF"):
                add("F4", f"Bảng {ti} có ô tô nền {shd.get(f'{W}fill')}")
                break
        size = doc.styles["Normal"].font.size
        pt = size.pt if size else 12
        orphans = []
        for ri, tr in enumerate(trs):
            for tc in tr.findall(f"{W}tc"):
                tcw = tc.find(f"{W}tcPr/{W}tcW")
                if tcw is None or tcw.get(f"{W}type") != "dxa":
                    continue
                avail = int(tcw.get(f"{W}w")) / 20 - 10.8  # Word's cell margins: 0.19 cm a side
                for p in tc.findall(f"{W}p"):
                    t = text(p).strip()
                    sz = next((r.find(f"{W}rPr/{W}sz") for r in p.iter(f"{W}r") if r.find(f"{W}rPr/{W}sz") is not None), None)
                    if sz is None:
                        sz = next((st.find(f"{W}rPr/{W}sz") for st in style_chain(doc, para_style_id(p)) if st.find(f"{W}rPr/{W}sz") is not None), None)
                    cell_pt = int(sz.get(f"{W}val")) / 2 if sz is not None else pt
                    bold = any(is_bold(doc, r, p) for r in p.iter(f"{W}r") if text(r).strip())
                    n, last = lines(t, avail, cell_pt, bold)
                    if n >= 2 and last == 1 and len(t.split()) >= 3:
                        orphans.append(t[:40])
                    elif ri == 0 and n >= 2 and len(words_of(t)) <= 2:
                        add("F7", f"Bảng {ti}: tiêu đề cột {t!r} bị tách hai dòng")
                    parts = [x for w in words_of(t) for x in __import__("re").split(r"(?<=-)(?=.)", w)]  # Word ngắt sau "-"
                    if any(width_pt(x, cell_pt, bold) > avail for x in parts):
                        add("F7", f"Bảng {ti}: chữ dài hơn bề rộng ô, bị bẻ giữa từ: {t[:50]!r}")
        if orphans:
            add("F7", f"Bảng {ti}: {len(orphans)} ô có thể xuống dòng còn một chữ (ước lượng; xem trang rồi nới cột, "
                      f"không cắt chữ): " + ", ".join(repr(o) for o in orphans))
    return issues


def selftest():
    import tempfile
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import word_style as ws
    # Mẫu trường hay viết “CHƯƠNG 1 – TÊN”; dấu gạch là dấu ngăn, không thuộc tên chương.
    assert [_num_name(s) for s in ("CHƯƠNG 1 – TỔNG QUAN", "Chương 1: Tổng quan", "Chương 1 Tổng quan")] == [("chương 1", "tổng quan")] * 3
    assert _num_name("1.10. Quan hệ đối tượng – quan hệ") == ("1.10", "quan hệ đối tượng – quan hệ")
    tmp = tempfile.mkdtemp()
    wide = os.path.join(tmp, "wide.png")
    _png(wide, 3000, 1000)

    for profile in ("thesis", "report"):
        good = docx.Document()
        ws.setup(good, profile)
        good.add_paragraph("Tổng quan", style="Heading 1")
        good.add_paragraph("Bài toán", style="Heading 2")
        good.add_paragraph("Nội dung căn đều hai bên, chữ đen.")
        ws.table(good, [["Việc", "Ai làm", "Cách kiểm tra"], ["Cắm dây LAN vào máy chủ", "Người ở trường", "Máy có Internet"]], caption="Bảng 1.1. Việc")
        # Tiêu đề cột vừa khít bề rộng ô: làm tròn sang twip không được đẩy nó xuống dòng.
        ws.table(good, [["Bộ", "Dùng cho", "Cỡ chữ", "Giãn dòng", "Đánh số tiêu đề"],
                        ["thesis", "Đồ án, khóa luận, luận văn", "13 pt", "1,5", "CHƯƠNG 1: / 1.1 / 1.1.1"],
                        ["report", "Báo cáo, đề xuất trong công ty", "13 pt", "1,5", "1. / 1.1. / 1.1.1."],
                        ["trường", "Báo cáo thực tập", "14 pt", "Đơn", "Gõ tay theo mẫu khoa"]], caption="Bảng 1.2. Bộ")
        ws.code(good, ["dotnet build"])
        ws.picture(good, wide, "Hình 1.1. Sơ đồ rộng")
        good.add_paragraph(ws.smart_quotes('Sau hình, máy chủ ghi "bài làm" của thí sinh.'))
        ws.bullets(good, ["Máy chủ chạy MySQL", "Máy thí sinh chỉ cần trình duyệt"])
        ws.steps(good, ["Cài .NET 8", "Chạy dotnet run"])
        ws.metadata(good, author="Người viết", title="Mẫu")
        path = os.path.join(tmp, f"good-{profile}.docx")
        good.save(path)
        found = check(path, profile)
        assert found == [], (profile, found)
        assert round(good.sections[0].page_width.mm) == 210 and round(good.sections[0].left_margin.mm) == 30
        sec = good.sections[0]
        # Khảo sát 22 quy định (references/survey.md): tên bảng in đậm 5/6, tên hình in đậm 4/5; không in nghiêng.
        tcap = next(q for q in good.paragraphs if q.text.startswith("Bảng 1.1"))
        fcap = next(q for q in good.paragraphs if q.text.startswith("Hình 1.1"))
        assert tcap.style.font.bold and fcap.style.font.bold and not fcap.style.font.italic, profile
        if profile == "thesis":
            assert round(sec.right_margin.mm) == 20 and round(good.styles["Normal"].paragraph_format.first_line_indent.cm, 2) == 1.0
            assert good.styles["Heading 1"].paragraph_format.page_break_before  # mỗi chương sang trang mới
        assert "PAGE" in sec.footer._element.xml, profile  # số trang ở chân trang
        assert sec.different_first_page_header_footer == (profile == "thesis")  # thesis: trang bìa không số
        tbl = good.tables[0]._tbl
        assert all(tr.find(qn("w:trPr") + "/" + qn("w:cantSplit")) is not None for tr in tbl.findall(qn("w:tr")))
        spacer = tbl.getnext()  # đoạn đệm 6 pt ngay sau bảng
        assert spacer.tag == qn("w:p") and not text(spacer).strip() and "w:spacing" in spacer.xml

    # Mẫu thắng: setup(template=True) không đổi style mẫu đã có.
    tpl = docx.Document()
    tpl.styles["Normal"].font.name = "Arial"
    tpl.styles["Normal"].paragraph_format.line_spacing = 1.0
    ws.setup(tpl, "thesis", template=True)
    assert tpl.styles["Normal"].font.name == "Arial" and tpl.styles["Normal"].paragraph_format.line_spacing == 1.0
    assert tpl.styles["Code"] is not None

    bad = docx.Document()
    bad.add_paragraph("Tổng quan", style="Heading 1")  # style gốc: màu xanh, font theme, không đánh số
    p = bad.add_paragraph("Nội dung có ")
    p.add_run("chữ đậm").bold = True
    t = bad.add_table(rows=2, cols=2)
    t.cell(0, 0).text = "Việc"
    bad.add_paragraph("- gạch gõ tay, đường\u200bdẫn, ngoặc \"thẳng\"")
    ws.bullets(bad, ["mục"], char="–")
    bad.add_paragraph("Bảng 1.1. Tên bảng không đậm")
    bad.add_paragraph("Hình 1.1. Tên hình in nghiêng, không đậm").runs[0].italic = True
    bad.core_properties.author = "python-docx"
    bad_path = os.path.join(tmp, "bad.docx")
    bad.save(bad_path)
    # Lần lưu cuối bằng Word ghi tên tài khoản máy: phải thấy được, nhưng tên khác tác giả chưa phải lỗi.
    luu = docx.Document()
    ws.metadata(luu, "Nhóm A", "Báo cáo")
    luu.core_properties.last_modified_by = "Tài khoản thử"
    luu_path = os.path.join(tmp, "luu.docx")
    luu.save(luu_path)
    assert "“Nhóm A”" in properties(luu_path) and "“Tài khoản thử”" in properties(luu_path), properties(luu_path)
    assert not any(c == "F11" for c, _ in check(luu_path))
    codes = {c for c, _ in check(bad_path)}
    assert {"F1", "F2", "F3", "F4", "F8", "F9", "F11", "F12", "C2", "C8"} <= codes, codes  # F12: lề mặc định của python-docx
    msgs = [m for c, m in check(bad_path) if c == "F3"]
    assert any("Tên bảng" in m for m in msgs) and any("Tên hình" in m for m in msgs), msgs

    # Không có style tiêu đề nào: vẫn kiểm thân bài và báo thiếu tiêu đề, không im lặng bỏ qua cả tệp.
    plain = docx.Document()
    ws.setup(plain, "thesis")
    plain.add_paragraph("Hình 1.1. Sơ đồ hệ thống").runs[0].italic = True
    ws.metadata(plain, author="Người viết", title="Mẫu")
    plain_path = os.path.join(tmp, "plain.docx")
    plain.save(plain_path)
    msgs = [m for c, m in check(plain_path) if c == "F3"]
    assert any("Tên hình" in m for m in msgs) and any("Không thấy tiêu đề" in m for m in msgs), msgs

    # Mẫu đặt tên style tiêu đề riêng ("Chương") có mức đề cương: trang bìa trước nó vẫn được bỏ qua.
    custom = docx.Document()
    ws.setup(custom, "thesis")
    chuong = custom.styles.add_style("Chương", 1)
    chuong.element.get_or_add_pPr().append(chuong.element.makeelement(qn("w:outlineLvl"), {qn("w:val"): "0"}))
    cover = custom.add_paragraph()
    cover.add_run("TRƯỜNG ĐẠI HỌC").bold = True
    cover.alignment = 1
    custom.add_paragraph("Tổng quan", style="Chương")
    custom.add_paragraph("Hình 1.1. Sơ đồ hệ thống").runs[0].italic = True
    ws.metadata(custom, author="Người viết", title="Mẫu")
    custom_path = os.path.join(tmp, "custom.docx")
    custom.save(custom_path)
    found = check(custom_path)
    assert not any("Không thấy tiêu đề" in m or "TRƯỜNG" in m for _, m in found), found
    assert any("Tên hình" in m for _, m in found), found

    # Mẫu của trường để tên hình in nghiêng, không đậm: có --template thì đối chiếu với mẫu, không với mặc định.
    school = docx.Document()
    ws.setup(school, "thesis")
    school.styles["Caption"].font.bold, school.styles["Caption"].font.italic = False, True
    school_path = os.path.join(tmp, "mau-truong.docx")
    school.save(school_path)
    fromtpl = docx.Document(school_path)
    ws.setup(fromtpl, "thesis", template=True)
    fromtpl.add_paragraph("Tổng quan", style="Heading 1")
    fromtpl.add_paragraph("Hình 1.1. Sơ đồ hệ thống", style="Caption")
    fromtpl.add_paragraph("Hình 1.2. Sơ đồ lớp", style="Caption").runs[0].bold = True  # sửa tay, khác mẫu
    ws.metadata(fromtpl, author="Người viết", title="Mẫu")
    tpl_doc = os.path.join(tmp, "theo-mau.docx")
    fromtpl.save(tpl_doc)
    with_tpl = check(tpl_doc, "thesis", template=school_path)
    assert [m for _, m in with_tpl if "1.1" in m and "SEQ" not in m] == [] and any("1.2" in m and "mẫu" in m for _, m in with_tpl), with_tpl
    no_tpl = [m for c, m in check(tpl_doc) if c == "F3" and "Hình 1.1" in m]
    assert no_tpl and "mặc định" in no_tpl[0], no_tpl
    # Lề lệch mẫu dù style vẫn khớp.
    fromtpl.sections[0].left_margin = Emu(int(0.5 / 2.54 * 914400))
    fromtpl.save(tpl_doc)
    assert any(c == "F12" and "trái" in m for c, m in check(tpl_doc, "thesis", template=school_path))

    # Chữ lỗi trường Word, tham chiếu không có đích, số chú thích trùng (F10).
    refs = docx.Document()
    ws.setup(refs, "thesis")
    refs.add_paragraph("Tổng quan", style="Heading 1")
    refs.add_paragraph("Bảng 1.1 và Bảng 9.9 tóm tắt kết quả, theo [1] và [42]; xem Error! Reference source not found.")
    refs.add_paragraph("Tên bảng đặt trên bảng 15/15 quy định, tên hình in đậm ở 4/5.")  # phép đếm, không nhắc bảng nào
    ws.table(refs, [["Việc", "Ai làm"], ["Cài máy", "Nhóm"]], caption="Bảng 1.1. Việc")
    ws.picture(refs, wide, "Hình 1.1. Sơ đồ")
    ws.picture(refs, wide, "Hình 1.1. Sơ đồ khác")
    refs.add_paragraph("Hệ thống đã xử lý 90 yêu cầu.")
    refs.add_paragraph("Hệ thống đã xử lý 90 yêu cầu.")  # dán trùng: A7 của check.py phải chạy cả với tệp Word
    ws.table(refs, [["Ca", "Kết quả mong đợi"], ["Ca 1", "Hệ thống từ chối truy cập khi mật khẩu hết hạn."],
                    ["Ca 2", "Hệ thống từ chối truy cập khi mật khẩu hết hạn."]], caption="Bảng 1.2. Ca kiểm thử")
    refs.add_paragraph("[1] Bộ Giáo dục và Đào tạo, Quy chế đào tạo, 2021.")
    ws.metadata(refs, author="Người viết", title="Mẫu")
    refs_path = os.path.join(tmp, "refs.docx")
    refs.save(refs_path)
    f10 = [m for c, m in check(refs_path) if c == "F10"]
    assert any("Bảng 9.9" in m for m in f10) and any("[42]" in m for m in f10), f10
    assert any("Error!" in m for m in f10) and any("Hình 1.1" in m and "hai lần" in m for m in f10), f10
    assert any("Không thấy tiêu đề" in m and "Tài liệu tham khảo" in m for m in f10), f10
    a7 = [m for c, m in check(refs_path) if c == "A7"]
    assert len(a7) == 1 and "90 yêu cầu" in a7[0], a7  # đoạn dán trùng có; hai ô bảng giống nhau thì không
    assert not any(m.startswith(("Nhắc Bảng 1.1 ", "Trích [1] ", "Số Bảng")) for m in f10), f10

    # Trích dẫn theo khoảng, câu mở đầu bằng [42], phụ lục sau danh mục.
    cites = docx.Document()
    ws.setup(cites, "thesis")
    cites.add_paragraph("Kết quả", style="Heading 1")
    for line in ("Xem [1, 3].", "Xem [1-3].", "Xem [1–3].", "Theo [42], kết quả khác.", "[42] cho thấy kết quả khác.",
                 "Xem [1, 3–5] và [1–3, 5, 7–9].", "Xem [5–3]."):
        cites.add_paragraph(line)
    cites.add_paragraph("Tài liệu tham khảo", style="Heading 1")
    cites.add_paragraph("[1] Nguồn A")
    cites.add_paragraph("Tài liệu tham khảo tiếng Anh", style="Heading 2")
    cites.add_paragraph("[3] Nguồn C")
    cites.add_paragraph("Tài liệu tiếng Pháp", style="Heading 2")
    cites.add_paragraph("[6] Nguồn F")
    cites.add_paragraph("[6] Nguồn G")  # hai nguồn cùng số trong một nhóm
    cites.add_paragraph("Phụ lục", style="Heading 1")
    cites.add_paragraph("[10] là mã lỗi trong nhật ký máy chủ.")
    ws.metadata(cites, author="Người viết", title="Mẫu")
    cites_path = os.path.join(tmp, "cites.docx")
    cites.save(cites_path)
    f10 = [m for c, m in check(cites_path) if c == "F10"]
    missing = {int(m[len("Trích ["):m.index("]")]) for m in f10 if m.startswith("Trích [")}
    assert missing == {2, 4, 5, 7, 8, 9, 10, 42}, f10
    assert sum("[6]" in m and "hai mục" in m for m in f10) == 1, f10
    assert sum("bất thường" in m for m in f10) == 1, f10
    assert len(cited_numbers("1–50")) == 50 and cited_numbers("1–51") is None
    regroup = docx.Document()
    ws.setup(regroup, "thesis")
    regroup.add_paragraph("Kết quả", style="Heading 1")
    regroup.add_paragraph("Xem [1].")
    regroup.add_paragraph("Tài liệu tham khảo", style="Heading 1")
    regroup.add_paragraph("Tài liệu tiếng Việt", style="Heading 2")
    regroup.add_paragraph("[1] Nguồn A")
    regroup.add_paragraph("Tài liệu tiếng Anh", style="Heading 2")
    regroup.add_paragraph("[1] Nguồn B")
    ws.metadata(regroup, author="Người viết", title="Mẫu")
    regroup_path = os.path.join(tmp, "regroup.docx")
    regroup.save(regroup_path)
    f10 = [m for c, m in check(regroup_path) if c == "F10" and "gõ tay" not in m]
    assert len(f10) == 1 and "đánh số lại" in f10[0], f10
    # Số mục [1] trong nhóm tiếng Việt, tiếng Anh -> (số cảnh báo trùng trong nhóm, có nhắc giữa nhóm?).
    # Đổi thứ tự hai nhóm không được làm mất cảnh báo.
    for vi, en, dup, cross in ((1, 0, 0, False), (2, 0, 1, False), (1, 1, 0, True), (2, 1, 1, True), (1, 2, 1, True)):
        for order in ((("Tài liệu tiếng Việt", vi), ("Tài liệu tiếng Anh", en)), (("Tài liệu tiếng Anh", en), ("Tài liệu tiếng Việt", vi))):
            grp = docx.Document()
            ws.setup(grp, "thesis")
            grp.add_paragraph("Kết quả", style="Heading 1")
            grp.add_paragraph("Theo [1], hệ thống chạy.")
            grp.add_paragraph("Theo [1], hệ thống dừng.")
            grp.add_paragraph("Tài liệu tham khảo", style="Heading 1")
            for name, count in order:
                if count:
                    grp.add_paragraph(name, style="Heading 2")
                for k in range(count):
                    grp.add_paragraph(f"[1] {name} {k}")
            ws.metadata(grp, author="Người viết", title="Mẫu")
            grp.save(regroup_path)
            f10 = [m for c, m in check(regroup_path) if c == "F10"]
            assert sum("hai mục cùng số" in m for m in f10) == dup and any("đánh số lại" in m for m in f10) == cross, (vi, en, f10)

    # Màu chữ theo mẫu, đích liên kết, đường kẻ dưới tiêu đề, ảnh cắt bằng Word.
    from docx.shared import RGBColor
    red = docx.Document()
    ws.setup(red, "thesis")
    red.add_paragraph().add_run("ISO 9001:2015").font.color.rgb = RGBColor(0xEE, 0, 0)
    red_tpl = os.path.join(tmp, "mau-do.docx")
    red.save(red_tpl)
    cover = docx.Document(red_tpl)
    cover.paragraphs[0].runs[0].font.color.rgb = None  # mất màu đỏ của mẫu
    cover.add_paragraph("Tổng quan", style="Heading 1")
    p = cover.add_paragraph("Mục lục: ", style=cover.styles.add_style("toc 1", 1))  # dòng mục lục như Word ghi
    run = p.add_run()
    hl = p._p.makeelement(qn("w:hyperlink"), {qn("w:anchor"): "_Toc1"})
    hl.append(run._r)
    p._p.append(hl)
    run.text = "Tổng quan"
    for kind, instr in (("begin", None), (None, " PAGEREF _Toc2 \\h "), ("end", None)):
        r = p.add_run()._r
        r.append(etree.fromstring(f'<w:fldChar xmlns:w="{W[1:-1]}" w:fldCharType="{kind}"/>') if kind else
                 etree.fromstring(f'<w:instrText xmlns:w="{W[1:-1]}" xml:space="preserve">{instr}</w:instrText>'))
    ws.metadata(cover, author="Người viết", title="Mẫu")
    cover_path = os.path.join(tmp, "bia.docx")
    cover.save(cover_path)
    found = check(cover_path, "thesis", template=red_tpl)
    assert any(c == "F1" and "ISO" in m and "EE0000" in m for c, m in found), found
    assert sum("_Toc1" in m and "không có" in m for _, m in found) == 1 and any("_Toc2" in m and "số trang" in m for _, m in found), found
    cover.paragraphs[0].runs[0].font.color.rgb = RGBColor(0xEE, 0, 0)  # trả lại màu của mẫu
    cover.add_paragraph().add_run("Đoạn thân bài tô đỏ.").font.color.rgb = RGBColor(0xEE, 0, 0)
    cover.save(cover_path)
    f1 = [m for c, m in check(cover_path, "thesis", template=red_tpl) if c == "F1"]
    assert len(f1) == 1 and "tô đỏ" in f1[0], f1
    border = docx.Document()
    ws.setup(border, "thesis")
    ppr = border.styles["Heading 1"].element.get_or_add_pPr()
    ppr.append(etree.fromstring(f'<w:pBdr xmlns:w="{W[1:-1]}"><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr>'))
    border.add_paragraph("Tổng quan", style="Heading 1")
    border.add_paragraph("Kết quả", style="Heading 1")
    ws.picture(border, wide, "Hình 1.1. Ảnh chụp màn hình")
    pic = next(border.element.body.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip")).getparent()
    pic.append(etree.fromstring('<a:srcRect xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" b="20000"/>'))
    ws.metadata(border, author="Người viết", title="Mẫu")
    border_path = os.path.join(tmp, "vien.docx")
    border.save(border_path)
    found = check(border_path)
    assert sum("đường kẻ" in m for _, m in found) == 1 and any(c == "F6" and "bị cắt" in m for c, m in found), found
    # setup bỏ viền tiêu đề kể cả của mẫu; so với mẫu không tính viền đã bỏ.
    border.save(border_path)
    from_border = docx.Document(border_path)
    ws.setup(from_border, "thesis", template=True)
    from_border.add_paragraph("Tổng quan", style="Heading 1")
    ws.metadata(from_border, author="Người viết", title="Mẫu")
    from_border.save(cover_path)
    found = check(cover_path, "thesis", template=border_path)
    assert not any("đường kẻ" in m or "khác style" in m for _, m in found), found

    # Số chú thích, trích dẫn và tham chiếu là trường của Word; gõ tay thì nhắc.
    fields = docx.Document()
    ws.setup(fields, "thesis")
    fields.add_paragraph("Tổng quan", style="Heading 1")
    ws.paragraph(fields, "Theo {cite:beta} và {cite:alpha}, kết quả ở Bảng {ref:kq} và Hình {ref:so}.")
    ws.table(fields, [["Chỉ số", "Giá trị"], ["HR@8", "0,46"]], caption="Bảng 1.1. Kết quả", label="kq")
    ws.picture(fields, wide, "Hình 1.1. Sơ đồ", label="so")
    fields.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(fields, [("alpha", "A. Alpha, Lọc nội dung, 2020."), ("beta", "B. Beta, Lọc cộng tác, 2021.")])
    ws.metadata(fields, author="Người viết", title="Mẫu")
    fields_path = os.path.join(tmp, "truong.docx")
    fields.save(fields_path)
    assert check(fields_path) == [], check(fields_path)
    shown = text(fields.paragraphs[1]._p)
    assert shown == "Theo [2] và [1], kết quả ở Bảng 1.1 và Hình 1.1.", shown  # chữ hiện trước lần Update Field đầu
    assert "SEQ Bảng" in fields.element.xml and "STYLEREF 1" in fields.element.xml
    typed = [m for c, m in check(refs_path) if "gõ tay" in m or "gõ số tay" in m]
    assert len(typed) == 1 and "trích dẫn" in typed[0], typed  # refs.docx: trích [1] gõ tay; chú thích đã là trường
    plain_caps = [m for c, m in check(plain_path) if "SEQ" in m]
    assert len(plain_caps) == 1, plain_caps
    # Có mẫu: đánh số tiêu đề phải giữ mức và thụt của mẫu.
    numbered = docx.Document(fields_path)
    lvl = numbered.part.numbering_part.element.find(f'{W}abstractNum[@{W}abstractNumId="{ws.NUM_ID}"]/{W}lvl[@{W}ilvl="1"]')
    lvl.find(f"{W}pPr/{W}ind").set(f"{W}left", "0")
    numbered.save(cover_path)
    f3 = [m for c, m in check(cover_path, "thesis", template=fields_path) if c == "F3"]
    assert len(f3) == 1 and "Heading 2 đánh số khác mẫu" in f3[0], f3

    # Mẫu thiếu style không số; trích dẫn trộn trường và số gõ tay; dấu trang trùng; REF thiếu \h;
    # khóa chưa thay; dòng mục lục mất liên kết; dòng cố định của mẫu bị xóa; danh sách theo cấp mục.
    bare_tpl = os.path.join(tmp, "mau-thieu.docx")
    docx.Document().save(bare_tpl)
    for src in (bare_tpl, fields_path):  # mẫu thiếu và mẫu đã có "Heading 1 Không số"
        t = docx.Document(src)
        ws.setup(t, "thesis", template=True)
        h = t.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
        ppr = t.styles[ws.UNNUMBERED].element.find(qn("w:pPr"))
        assert ppr.find(qn("w:outlineLvl")).get(qn("w:val")) == "0" and ppr.find(qn("w:numPr") + "/" + qn("w:numId")).get(qn("w:val")) == "0"
        assert inherited(t, h._p, f"{W}pBdr") is None, src
    mixed = docx.Document(fields_path)
    ws.paragraph(mixed, "Theo {cite:alpha} và [99], kết quả khác.")
    mixed.add_paragraph("Theo {cite:nguyen-2020}, hệ thống chạy.")  # khóa gõ sai, chưa được thay
    marks_ = list(mixed.element.body.iter(qn("w:bookmarkStart")))
    marks_[1].set(qn("w:name"), marks_[0].get(qn("w:name")))  # hai dấu trang cùng tên
    instr = next(i for i in mixed.element.body.iter(qn("w:instrText")) if "REF HB_kq" in i.text)
    instr.text = " REF HB_kq "  # mất \h
    mixed.save(cover_path)
    found = check(cover_path)
    assert any(c == "F10" and "[99]" in m for c, m in found), found
    assert any(c == "F10" and "cùng tên" in m for c, m in found), found
    assert any(c == "F13" and "HB_kq" in m for c, m in found), found
    assert any(c == "D3" and "nguyen-2020" in m for c, m in found), found
    try:
        ws.references(docx.Document(), [("A", "a"), ("A", "b")])
        raise AssertionError("khóa trùng phải bị từ chối")
    except ValueError:
        pass
    toc = docx.Document()
    ws.setup(toc, "thesis")
    toc1 = toc.styles.add_style("toc 1", 1)
    line = toc.add_paragraph("Tổng quan", style=toc1)
    for kind, code in (("begin", None), (None, r' TOC \o "1-3" \h '), ("separate", None)):
        r = line.add_run()._r
        r.append(etree.fromstring(f'<w:fldChar xmlns:w="{W[1:-1]}" w:fldCharType="{kind}"/>') if kind else
                 etree.fromstring(f'<w:instrText xmlns:w="{W[1:-1]}" xml:space="preserve">{code}</w:instrText>'))
    hl = line._p.makeelement(qn("w:hyperlink"), {})  # liên kết mất w:anchor
    line._p.append(hl)
    for kind, code in (("begin", None), (None, r" PAGEREF _Toc1 \h "), ("end", None), ("end", None)):
        r = line.add_run()._r
        r.append(etree.fromstring(f'<w:fldChar xmlns:w="{W[1:-1]}" w:fldCharType="{kind}"/>') if kind else
                 etree.fromstring(f'<w:instrText xmlns:w="{W[1:-1]}" xml:space="preserve">{code}</w:instrText>'))
    toc.add_paragraph("Tổng quan", style="Heading 1")._p.insert(0, etree.fromstring(f'<w:bookmarkStart xmlns:w="{W[1:-1]}" w:id="1" w:name="_Toc1"/>'))
    ws.metadata(toc, author="Người viết", title="Mẫu")
    toc.save(cover_path)
    assert any("mất liên kết" in m for _, m in check(cover_path)), check(cover_path)
    # Dòng mục lục mất cả liên kết lẫn PAGEREF (số trang gõ tay) vẫn bị báo; PAGEREF \h trong thân bài tới
    # đích có thật không bị coi là dòng mục lục.
    for r in list(line._p.iter(qn("w:r"))) + [hl]:
        if r.find(qn("w:fldChar")) is None or r.find(qn("w:fldChar")).get(qn("w:fldCharType")) != "end":
            r.getparent().remove(r)
    line._p.insert(1, etree.fromstring(f'<w:r xmlns:w="{W[1:-1]}"><w:fldChar w:fldCharType="begin"/></w:r>'))
    line._p.insert(2, etree.fromstring(f'<w:r xmlns:w="{W[1:-1]}"><w:instrText xml:space="preserve"> TOC \\o "1-3" \\h </w:instrText></w:r>'))
    line._p.insert(3, etree.fromstring(f'<w:r xmlns:w="{W[1:-1]}"><w:fldChar w:fldCharType="separate"/></w:r>'))
    line._p.insert(4, etree.fromstring(f'<w:r xmlns:w="{W[1:-1]}"><w:t xml:space="preserve">Tổng quan\t13</w:t></w:r>'))
    for extra in list(line._p.iter(qn("w:fldChar")))[3:-1]:  # giữ đúng một end cho trường TOC
        extra.getparent().getparent().remove(extra.getparent())
    toc.save(cover_path)
    found = check(cover_path)
    assert sum("mất liên kết" in m for _, m in found) == 1, found
    body_ref = toc.add_paragraph("Xem trang ")
    ws._field(body_ref, r"PAGEREF _Toc1 \h", "13")
    toc.save(cover_path)
    assert sum("mất liên kết" in m for _, m in check(cover_path)) == 1, check(cover_path)  # đoạn thân bài không bị báo
    lost = docx.Document(red_tpl)
    lost.paragraphs[0].runs[0].text = ""  # xóa dòng ISO
    lost.add_paragraph("Tổng quan", style="Heading 1")
    ws.metadata(lost, author="Người viết", title="Mẫu")
    lost.save(cover_path)
    assert any(c == "F1" and "chỉ còn 0" in m for c, m in check(cover_path, "thesis", template=red_tpl)), check(cover_path, "thesis", template=red_tpl)
    lists = docx.Document()
    ws.setup(lists, "thesis")
    for level, text_at in ((2, 709), (3, 709 + 851)):
        p = ws.bullets(lists, ["Một ý"], level=level)[0]
        assert round(p.paragraph_format.left_indent / 635) == text_at + 357 and round(p.paragraph_format.first_line_indent / 635) == -357

    # Trích dẫn trộn trường và số gõ tay, có đối chứng [2]; nguồn rỗng; thử lại sau khóa sai; mục lục.
    def cite_doc(sentence, empty=False):
        d = docx.Document()
        ws.setup(d, "thesis")
        d.add_paragraph("Kết quả", style="Heading 1")
        try:
            ws.paragraph(d, sentence.replace("{cite:B}", "{cite:nguyen-2020}"))  # khóa sai: tài liệu phải không đổi
            raise AssertionError("khóa sai phải bị từ chối")
        except ValueError:
            pass
        ws.paragraph(d, sentence)
        d.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
        items = ws.references(d, [("A", "A. Alpha, 2020."), ("B", "B. Beta, 2021.")])
        assert all(p.paragraph_format.keep_together for p in items)  # chỗ bấm tới cùng trang với số [n]
        if empty:
            for r in items[0].runs:
                r._r.getparent().remove(r._r)
        ws.metadata(d, author="Người viết", title="Mẫu")
        d.save(cover_path)
        assert sum(text(p._p).startswith("Theo") for p in d.paragraphs) == 1, [p.text for p in d.paragraphs]
        return [m for c, m in check(cover_path) if c == "F10"]
    assert cite_doc("Theo {cite:A} và {cite:B}.") == []
    f10 = cite_doc("Theo {cite:A}, {cite:B} và [2].")
    assert len(f10) == 1 and "gõ tay" in f10[0], f10  # [2] có thật: chỉ nhắc gõ tay
    f10 = cite_doc("Theo {cite:A}, {cite:B}, [2] và [99].")
    assert len(f10) == 2 and any(m.startswith("Trích [99] ") for m in f10) and not any(m.startswith("Trích [2] ") for m in f10), f10
    f10 = cite_doc("Theo {cite:A} và {cite:B}.", empty=True)
    assert len(f10) == 1 and "[1]" in f10[0] and "không có nội dung" in f10[0], f10
    contents = docx.Document()
    ws.setup(contents, "thesis")
    title = contents.add_paragraph("MỤC LỤC", style=ws.UNNUMBERED)
    contents.add_paragraph("Tổng quan", style="Heading 1")
    ws.metadata(contents, author="Người viết", title="Mẫu")
    contents.save(cover_path)
    assert any("mục lục chính" in m for _, m in check(cover_path)), check(cover_path)
    ws.toc(contents, after=title)
    contents.save(cover_path)
    assert not any("mục lục" in m.lower() for _, m in check(cover_path)), check(cover_path)
    # Màu, gạch chân của style tiêu đề khác mẫu (kể cả khi chữ không tô màu trực tiếp).
    restyled = docx.Document(fields_path)
    restyled.styles["Heading 2"].font.color.rgb = RGBColor(0xFF, 0, 0)
    restyled.styles["Heading 2"].font.underline = True
    restyled.save(cover_path)
    msgs = [m for c, m in check(cover_path, "thesis", template=fields_path) if "heading 2" in m]
    assert len(msgs) == 1 and "màu" in msgs[0] and "gạch chân" in msgs[0], msgs

    # Danh mục bảng, hình bằng \t "Caption..." không thay mục lục chính; chương trỏ nhầm tiểu mục có tên
    # ngắn hơn; trích dẫn đổi đích mà chữ hiện vẫn là số cũ.
    def toc_doc(codes, line_target="_Toc2", line_text="KẾT LUẬN VÀ HƯỚNG PHÁT TRIỂN\t56"):
        d = docx.Document()
        ws.setup(d, "thesis")
        title = d.add_paragraph("MỤC LỤC", style=ws.UNNUMBERED)
        for code in codes[1:] if codes and toc_kind(codes[0]) == "main" else codes:
            p = d.add_paragraph()
            ws._field(p, code, "")
        line = d.add_paragraph(style=d.styles.add_style("toc 1", 1) if "toc 1" not in [s.name for s in d.styles] else "toc 1")
        hl = line._p.makeelement(qn("w:hyperlink"), {qn("w:anchor"): line_target})
        line._p.append(hl)
        hl.append(line.add_run(line_text)._r)
        if codes and toc_kind(codes[0]) == "main":  # dòng mục lục nằm trong trường TOC chính, như Word ghi
            runs = ws._field(line, codes[0], "")
            for r in runs[:3]:
                hl.addprevious(r._r)
        for name, heading, style in (("_Toc1", "Kết luận và hướng phát triển", "Heading 1"), ("_Toc2", "Kết luận", "Heading 2")):
            h = d.add_paragraph(heading, style=style)
            h._p.insert(1, etree.fromstring(f'<w:bookmarkStart xmlns:w="{W[1:-1]}" w:id="{name[-1]}" w:name="{name}"/>'))
            h._p.append(etree.fromstring(f'<w:bookmarkEnd xmlns:w="{W[1:-1]}" w:id="{name[-1]}"/>'))
        ws.metadata(d, author="Người viết", title="Mẫu")
        d.save(cover_path)
        return [m for c, m in check(cover_path) if c == "F10"]
    lists = [r'TOC \h \z \t "Caption Table,1"', r'TOC \h \z \t "Caption,1"']
    f10 = toc_doc(lists, line_target="_Toc1")
    assert any("mục lục chính" in m for m in f10) and any("chữ tĩnh" in m for m in f10), f10
    assert toc_doc([r'TOC \o "1-3" \h \z \u'] + lists, line_target="_Toc1") == []
    f10 = toc_doc([r'TOC \o "1-3" \h \z \u'] + lists)  # chương 5 trỏ tới mục 5.1 “Kết luận”
    assert len(f10) == 1 and "khác tên" in f10[0], f10
    assert toc_name("Thử nghiệm 1\t12", line=True) != toc_name("Thử nghiệm 2")
    # Mã TOC tách thành hai w:instrText vẫn được đọc đủ (\h ở phần sau); đoạn thân bài có liên kết và
    # PAGEREF tới hai đích khác nhau không bị so như dòng mục lục.
    assert toc_doc([r'TOC \o "1-3" \h \z \u'] + lists, line_target="_Toc1") == []
    split = docx.Document(cover_path)
    instr = next(i for i in split.element.body.iter(qn("w:instrText")) if "TOC \\o" in i.text)
    head, tail = instr.text.split("\\h", 1)
    instr.text = head
    instr.getparent().addnext(etree.fromstring(f'<w:r xmlns:w="{W[1:-1]}"><w:instrText xml:space="preserve">\\h{tail}</w:instrText></w:r>'))
    for h in split.element.body.iter(qn("w:hyperlink")):
        h.attrib.pop(qn("w:anchor"), None)
    split.save(cover_path)
    assert sum("mất liên kết" in m for _, m in check(cover_path)) == 1, check(cover_path)
    two = docx.Document(cover_path)
    for h in two.element.body.iter(qn("w:hyperlink")):
        h.set(qn("w:anchor"), "_Toc1")
    body_p = two.add_paragraph("Xem mục ")
    link = body_p._p.makeelement(qn("w:hyperlink"), {qn("w:anchor"): "_Toc1"})
    body_p._p.append(link)
    link.append(body_p.add_run("Kết luận và hướng phát triển")._r)
    body_p.add_run(", trang ")
    ws._field(body_p, r"PAGEREF _Toc2 \h", "56")
    two.save(cover_path)
    assert [m for c, m in check(cover_path) if c == "F10"] == [], check(cover_path)
    stale = docx.Document()
    ws.setup(stale, "thesis")
    stale.add_paragraph("Kết quả", style="Heading 1")
    ws.paragraph(stale, "Theo {cite:A}, kết quả ở Bảng {ref:kq}.")
    ws.table(stale, [["Chỉ số", "Giá trị"], ["HR@8", "0,46"]], caption="Bảng 1.1. Kết quả", label="kq")
    stale.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(stale, [("A", "A. Alpha, 2020."), ("B", "B. Beta, 2021.")])
    ws.metadata(stale, author="Người viết", title="Mẫu")
    stale.save(cover_path)
    assert check(cover_path) == [], check(cover_path)
    instr = next(i for i in stale.element.body.iter(qn("w:instrText")) if "TLTK_A" in i.text)
    instr.text = instr.text.replace("TLTK_A", "TLTK_B")  # đổi đích, chữ hiện vẫn [1]
    stale.save(cover_path)
    f10 = [m for c, m in check(cover_path) if c == "F10"]
    assert len(f10) == 1 and "'[1]'" in f10[0] and "'[2]'" in f10[0], f10
    # Nguồn số 11 hiện “[11]”, hay “11” với ngoặc ngoài trường (“[11]”, “[11, tr. 5]”) là đúng;
    # “[1, 1]”, “[12]” và số trần “11” không có ngoặc nào là sai.
    eleven = docx.Document()
    ws.setup(eleven, "thesis")
    eleven.add_paragraph("Kết quả", style="Heading 1")
    ws.paragraph(eleven, "Theo {cite:S11}, hệ thống chạy.")
    eleven.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(eleven, [(f"S{k}", f"Nguồn {k}, 2020.") for k in range(1, 12)])
    ws.metadata(eleven, author="Người viết", title="Mẫu")
    shown = next(t for t in eleven.element.body.iter(qn("w:t")) if t.text == "[11]")
    lead = next(t for t in eleven.element.body.iter(qn("w:t")) if t.text == "Theo ")
    tail = next(t for t in eleven.element.body.iter(qn("w:t")) if t.text == ", hệ thống chạy.")
    for value, before, after, bad in (("[11]", "Theo ", ", hệ thống chạy.", False), ("11", "Theo [", "], hệ thống chạy.", False),
                                      ("11", "Theo [", ", tr. 5], hệ thống chạy.", False), ("11", "Theo ", ", hệ thống chạy.", True),
                                      ("[1, 1]", "Theo ", ", hệ thống chạy.", True), ("[12]", "Theo ", ", hệ thống chạy.", True)):
        shown.text, lead.text, tail.text = value, before, after
        eleven.save(cover_path)
        assert any("đang hiện" in m for c, m in check(cover_path) if c == "F10") == bad, (value, before, after, check(cover_path))

    # Dựng thử báo cáo (22/12/2026): Heading 2 có số dưới MỞ ĐẦU làm lệch mọi số chương sau; mục con dùng UNNUMBERED_2.
    # Chú thích phụ lục "Bảng PL.1" là trường SEQ \r, có dấu trang để tham chiếu.
    def sub_flags(sub_style, title_style):
        d = docx.Document()
        ws.setup(d, "thesis")
        d.add_paragraph("MỞ ĐẦU", style=title_style)
        d.add_paragraph("1. Lý do chọn đề tài", style=sub_style)
        ws.paragraph(d, "Đề tài xuất phát từ nhu cầu thi trên máy của trung tâm.")
        d.add_paragraph("Tổng quan", style="Heading 1")
        d.add_paragraph("Giới thiệu", style="Heading 2")
        d.add_paragraph("PHỤ LỤC", style=ws.UNNUMBERED)
        d.add_paragraph("1. Danh sách API", style=sub_style)
        ws.table(d, [["Mã", "Ý nghĩa"], ["GET", "Đọc"]], caption="Bảng PL.1. Danh sách endpoint", label="PL1")
        ws.paragraph(d, "Bảng {ref:PL1} liệt kê các endpoint.")
        path = os.path.join(tmp, "muc-con.docx")
        d.save(path)
        return d, [m for c, m in check(path) if c == "F3" and "Mục con" in m]
    # Word lưu lại tệp thì bỏ thụt ghi trên style tiêu đề khi nó trùng thụt của mức số; Normal có thụt dòng đầu 1,27 cm.
    # Word vẫn đặt tiêu đề theo mức số, nên máy quét không được lấy thụt của Normal cho tiêu đề.
    saved = docx.Document()
    ws.setup(saved, "thesis")
    h1 = saved.styles["Heading 1"]
    want = look(saved, h1.style_id)["thụt đầu dòng (cm)"], look(saved, h1.style_id)["thụt trái (cm)"]
    ind = h1.element.find(f"{W}pPr/{W}ind")
    ind.getparent().remove(ind)
    saved.styles["Normal"].paragraph_format.first_line_indent = ws.Cm(1.27)
    got = look(saved, h1.style_id)["thụt đầu dòng (cm)"], look(saved, h1.style_id)["thụt trái (cm)"]
    assert got == want, (got, want)

    d, found = sub_flags("Heading 2", ws.UNNUMBERED)
    assert len(found) == 2 and "MỞ ĐẦU" in found[0] and "PHỤ LỤC" in found[1], found
    d, found = sub_flags(ws.UNNUMBERED_2, ws.UNNUMBERED)
    assert found == [], found
    instr = [i.text for i in d.element.body.iter(f"{W}instrText")]
    assert any(re.fullmatch(r"SEQ Bảng \\r 1 \\\* ARABIC", s.strip()) for s in instr), instr
    assert "PL.1" in [p.text for p in d.paragraphs if p.text.startswith("Bảng")][0], [p.text for p in d.paragraphs]
    assert any(p.text.startswith("Bảng PL.1 liệt kê") for p in d.paragraphs), [p.text for p in d.paragraphs]

    # Chữ có định dạng viết một cách ở đoạn văn, ô bảng, chú thích, danh sách, tài liệu; trang đầu báo cáo.
    rich = docx.Document()
    ws.setup(rich, "thesis")
    rich.add_paragraph("MỤC LỤC", style=ws.TITLE_NOTOC)
    ws.toc(rich)
    rich.add_paragraph("DANH MỤC BẢNG BIỂU", style=ws.UNNUMBERED)
    ws.caption_list(rich, "Bảng")
    rich.add_paragraph("Tổng quan", style="Heading 1")
    ws.paragraph(rich, "Theo *Cambridge English* {cite:A, tr. 5} và {cite:B}, xem Bảng {ref:kq}; dấu \\* giữ nguyên.")
    long_word = "MySql.EntityFrameworkCore"
    ws.table(rich, [["Gói", "Ghi chú"], [long_word, "*Unlock and Select* {cite:A} " + "chữ dài " * 30]],
             caption="Bảng 1.1. Kết quả (nguồn: {cite:B, tr. 2})", label="kq")
    ws.bullets(rich, ["Ý có *nghiêng* và {cite:A}"])
    ws.signature(rich, ["*Vĩnh Long, ngày … tháng … năm 2026*", "**Sinh viên thực hiện**", "*(Ký và ghi rõ họ tên)*", "",
                        "**Người Viết**"])
    ws.comment_page(rich, "NHẬN XÉT CỦA GIẢNG VIÊN", "Giảng viên hướng dẫn", 3)
    rich.add_paragraph("TÀI LIỆU THAM KHẢO", style=ws.UNNUMBERED)
    ws.references(rich, [("A", "A. Alpha, *Sách A*. Hà Nội, 2020."), ("B", "B. Beta, 2021.")])
    rich_path = os.path.join(tmp, "chu-dinh-dang.docx")
    rich.save(rich_path)
    body = rich.element.body
    shown = field_results(body)
    cites = [(c.strip(), s) for c, s in shown if re.match(r"\s*REF TLTK_", c)]
    assert len(cites) == 5, cites  # đoạn văn 2, ô bảng 1, chú thích 1, gạch đầu dòng 1
    assert sorted(s for c, s in cites if "Arabic" in c) == ["1", "2"], cites  # có chỉ trang: chỉ số là trường
    assert sorted(s for c, s in cites if "Arabic" not in c) == ["[1]", "[1]", "[2]"], cites
    assert [s for c, s in shown if re.match(r"\s*REF HB_kq", c)] == ["1.1"], shown
    full = "\n".join(text(p) for p in body.iter(f"{W}p"))
    assert "[1, tr. 5]" in full and "[2, tr. 2]" in full and "dấu * giữ nguyên" in full, full[:400]
    italic = {text(r) for r in body.iter(f"{W}r") if r.find(f"{W}rPr/{W}i") is not None}
    for want in ("Cambridge English", "Unlock and Select", "nghiêng", "Sách A", "Vĩnh Long, ngày … tháng … năm 2026",
                 "(Ký và ghi rõ họ tên)"):
        assert want in italic, (want, italic)
    bold = {text(r) for r in body.iter(f"{W}r") if r.find(f"{W}rPr/{W}b") is not None}
    assert {"Sinh viên thực hiện", "Người Viết", "Giảng viên hướng dẫn"} <= bold, bold
    assert "*" not in full.replace("dấu * giữ", ""), [l for l in full.split("\n") if "*" in l]  # không còn dấu sao đánh dấu
    notoc = rich.styles[ws.TITLE_NOTOC].element.find(f"{W}pPr/{W}outlineLvl")
    assert notoc is not None and notoc.get(f"{W}val") == "9"
    assert sum(1 for p in body.iter(f"{W}p") if p.find(f"{W}pPr/{W}tabs/{W}tab[@{W}leader='dot']") is not None) == 3
    assert any(re.match(r'\s*TOC \\h \\z \\c "Bảng"', c) for c, _ in field_results(body))
    for word, path in (("/api/candidate/auth/preferences", True), ("docker/compose.prod.yml", True), ("10/10–11/10", False),
                       ("1501/1501", False), ("p50/p95/p99", False), ("17/17", False)):
        assert ws._is_path(word) == path, word  # chỉ đường dẫn mới được ngắt sau "/"
    tbl = rich.tables[0]
    assert tbl.columns[0].width.cm + 0.01 >= width_pt(long_word, 13, False) / 72 * 2.54 + 0.38, tbl.columns[0].width.cm
    msgs = check(rich_path)
    assert not [m for c, m in msgs if c in ("F10", "F13") or "trang mới" in m], [m for c, m in msgs if c in ("F10", "F13", "F3")]

    # Bảng ít hàng mà cao thì được tách trang (Bảng 3.21: 8 hàng, giữ trọn làm trống 3/4 trang trước); bảng thấp thì giữ.
    kept = docx.Document()
    ws.setup(kept, "thesis")
    keeps = lambda t: [row.cells[0].paragraphs[0].paragraph_format.keep_with_next is True for row in t.rows]
    low = ws.table(kept, [["Mã", "Ý nghĩa"]] + [["a", "b"]] * 5)
    tall = ws.table(kept, [["Mã", "Ý nghĩa"]] + [["a", "biện pháp bảo mật " * 25]] * 7)
    assert keeps(low) == [True] * 5 + [False] and keeps(tall) == [True] + [False] * 5 + [True, False], (keeps(low), keeps(tall))
    # Danh mục tài liệu căn trái, và máy quét không báo F2 cho nó.
    assert all(p.alignment == ws.WD_ALIGN_PARAGRAPH.LEFT for p in rich.paragraphs if "Alpha" in p.text)
    assert not [m for c, m in check(rich_path) if c == "F2" and "Alpha" in m]

    # F10 có kiểm chú thích: trích dẫn gõ tay trong chú thích bị báo.
    typed = docx.Document()
    ws.setup(typed, "thesis")
    typed.add_paragraph("Tổng quan", style="Heading 1")
    ws.paragraph(typed, "Đoạn văn không có trích dẫn.")
    ws.table(typed, [["A", "B"], ["1", "2"]], caption="Bảng 1.1. Quy trình (tổng hợp từ [9] và [11])")
    typed_path = os.path.join(tmp, "chu-thich-go-tay.docx")
    typed.save(typed_path)
    f10 = [m for c, m in check(typed_path) if c == "F10"]
    assert any("trong đó 1 chú thích" in m for m in f10), f10

    # Chương không mở trang mới thì báo (bộ thesis): bản thử 2.10.2 có 16 tiêu đề như vậy mà máy quét im.
    inline = docx.Document()
    ws.setup(inline, "thesis")
    for name in ("Heading 1", ws.UNNUMBERED):
        inline.styles[name].paragraph_format.page_break_before = False
    inline.add_paragraph("MỞ ĐẦU", style=ws.UNNUMBERED)
    ws.paragraph(inline, "Đoạn mở đầu đủ dài để là thân bài của báo cáo, không phải trang bìa hay mục lục.")
    inline.add_paragraph("Tổng quan", style="Heading 1")
    inline_path = os.path.join(tmp, "chuong-noi-tiep.docx")
    inline.save(inline_path)
    assert any("1 tiêu đề chương không bắt đầu trang mới" in m for c, m in check(inline_path)), check(inline_path)

    # Dáng tiêu đề lấy theo đoạn mẫu, không chỉ theo style. Mẫu ghi Heading 2 13 pt nhưng đoạn mẫu đặt
    # 14 pt căn đều; tiêu đề chương mẫu là đoạn Normal 14 pt. Bỏ chỗ giữ chỗ “…” và đoạn đặt cỡ lẫn lộn.
    tpl_h = docx.Document()
    tpl_h.styles["Normal"].font.size = ws.Pt(14)
    tpl_h.styles["Heading 2"].font.size = ws.Pt(13)
    q = tpl_h.add_paragraph()
    q.add_run("CHƯƠNG 1: TỔNG QUAN").bold = True
    q.paragraph_format.alignment = ws.WD_ALIGN_PARAGRAPH.CENTER
    for t in ("Nội dung 1", "Nội dung 2"):
        q = tpl_h.add_paragraph(style="Heading 2")
        q.add_run(t).font.size = ws.Pt(14)
        q.paragraph_format.alignment = ws.WD_ALIGN_PARAGRAPH.JUSTIFY
    q = tpl_h.add_paragraph(style="Heading 2")
    q.add_run("Nội").font.size = ws.Pt(14)
    q.add_run(" dung 3")
    tpl_h.add_paragraph("…", style="Heading 2")
    for _ in range(3):
        tpl_h.add_paragraph("Đoạn thân bài mẫu của trường, đủ dài để được lấy làm kiểu chữ của Normal khi dựng báo cáo.")
    tpl_h_path = os.path.join(tmp, "mau-tieu-de.docx")
    tpl_h.save(tpl_h_path)
    got = docx.Document(tpl_h_path)
    ws.setup(got, "thesis", template=True)
    h1, h2 = got.styles["Heading 1"], got.styles["Heading 2"]
    assert ws._style_value(h1, lambda s: s.font.size) == ws.Pt(14), ws._style_value(h1, lambda s: s.font.size)
    assert h2.font.size == ws.Pt(14) and h2.paragraph_format.alignment == ws.WD_ALIGN_PARAGRAPH.JUSTIFY
    assert got.styles[ws.UNNUMBERED].paragraph_format.space_before == 0  # luôn đầu trang

    # Chế độ mẫu: chương mở trang bằng style; đoạn bìa dùng Normal giữ dáng khi Normal nhận định dạng thân bài mẫu.
    base = docx.Document()
    cover = base.add_paragraph("TRƯỜNG ĐẠI HỌC")
    for _ in range(3):
        q = base.add_paragraph("Đoạn thân bài mẫu của trường, đủ dài để được lấy làm kiểu chữ của Normal khi dựng báo cáo.")
        q.paragraph_format.alignment, q.paragraph_format.first_line_indent = ws.WD_ALIGN_PARAGRAPH.JUSTIFY, ws.Cm(1.27)
    base_path = os.path.join(tmp, "mau-bia.docx")
    base.save(base_path)
    made = docx.Document(base_path)
    ws.setup(made, "thesis", template=True)
    cover = made.paragraphs[0]
    assert made.styles["Normal"].paragraph_format.first_line_indent == ws.Cm(1.27)
    assert cover.paragraph_format.first_line_indent == ws.Cm(0) and cover.paragraph_format.alignment == ws.WD_ALIGN_PARAGRAPH.LEFT
    assert made.styles["Heading 1"].paragraph_format.page_break_before is True

    # Sau khi cập nhật trường, kiểm đích của liên kết trong PDF. Các ca: trùng
    # số khác loại, lời văn “Xem Hình 4.1.”, mục lục trùng tên khác số, đoạn văn cũng nhắc [11], sai chỗ trên trang có
    # nguồn, chỉ số 11 trong “[11, tr. 5]” bấm được, vùng bấm bị mất (đối chiếu với tệp Word).
    try:
        import pymupdf
    except ImportError:
        pymupdf = None
    font = next((f for f in _font_files(False) if os.path.exists(f)), None)
    if pymupdf is not None and font is None:  # font có sẵn của PyMuPDF thiếu dấu tiếng Việt
        print("bỏ qua phần kiểm liên kết PDF: không thấy Times New Roman hay Liberation Serif")
    if pymupdf is not None and font is not None:
        kw = dict(fontfile=font, fontname="tnr")
        doc_pdf = pymupdf.open()
        doc_pdf.new_page(), doc_pdf.new_page(), doc_pdf.new_page()
        src, dst, top = doc_pdf[0], doc_pdf[1], doc_pdf[2]
        top.insert_text((72, 100), "[20] Nguồn T", **kw)  # mục cuối danh mục ở đầu trang, không có mục kế tiếp
        for y, line in ((100, "CHƯƠNG 1: TỔNG QUAN"), (130, "Bảng 3.1. Kết quả"), (160, "Hình 3.1. Kiến trúc"),
                        (190, "Xem Hình 4.1. để biết thêm"), (300, "[10] Nguồn J"), (330, "Theo [11] ở đoạn này"),
                        (360, "[11] Nguồn K"), (400, "4.7 Kết luận"), (430, "1.10 Kết luận"),
                        (460, "1.1 Kết luận về tốc độ"), (520, "1.2 Kết luận về"), (537, "tốc độ")):
            dst.insert_text((72, y), line, **kw)
        # (dòng trên trang 1, phần bấm được, điểm đích trên trang 2 (y), có phải báo không)
        cases = [("Theo Hình 3.1 thì", "3.1", 160, False), ("Bảng 3.1 sai loại", "3.1", 160, True),
                 ("Xem Hình 4.1 nhé", "4.1", 190, True), ("1.1 Kết luận .......... 2", "1.1 Kết luận .......... 2", 400, True),
                 ("Đoạn [11] nhắc", "[11]", 330, True),
                 ("Sai chỗ [11] ở", "[11]", 300, True), ("Đúng [11] ở", "[11]", 360, False),
                 ("Theo [11, tr. 5] thì", "11", 360, False), ("Thiếu [12] ở", "[12]", 360, True),
                 ("Ô bảng câu trả [10, tr. 5] ở", "trả [10", 300, False),  # vùng bấm trong ô rộng hơn con số
                 # Trùng phần đầu số mục, trùng phần đầu tên; tiêu đề dài hai dòng thì đúng
                 ("1.1 Kết luận .......... 2", "1.1 Kết luận .......... 2", 430, True),
                 ("1.1 Kết luận .......... 2", "1.1 Kết luận .......... 2", 460, True),
                 ("1.2 Kết luận về tốc độ .......... 2", "1.2 Kết luận về tốc độ .......... 2", 520, False)]
        for k, (line, part, y, _) in enumerate(cases):
            src.insert_text((72, 80 + 40 * k), line, **kw)
        src.insert_text((72, 770), "GVHD: Người hướng dẫn", **kw)  # chân trang lặp lại
        for k, (line, part, y, _) in enumerate(cases):
            box = [b for b in src.search_for(part) if abs(b.y1 - (80 + 40 * k)) < 6][0]
            src.insert_link({"kind": pymupdf.LINK_GOTO, "from": box, "page": 1, "to": pymupdf.Point(72, y - 10)})
        # [20] ở đầu trang, đích nhảy xuống y = 650 pt khi không có mục kế tiếp; đích đúng thì qua
        for k, (y, bad) in enumerate(((650, True), (100, False))):
            yy = 80 + 40 * (len(cases) + k)
            src.insert_text((72, yy), f"Mục cuối [20] ở {k}", **kw)
            box = [b for b in src.search_for("[20]") if abs(b.y1 - yy) < 6][0]
            src.insert_link({"kind": pymupdf.LINK_GOTO, "from": box, "page": 2, "to": pymupdf.Point(72, y - 10)})
        # dòng mục lục cuối trang: vùng bấm phủ cả chân trang, vẫn tới đúng tiêu đề chương
        src.insert_text((72, 740), "CHƯƠNG 1: TỔNG QUAN .......... 2", **kw)
        box = [b for b in src.search_for("CHƯƠNG 1: TỔNG QUAN .......... 2") if abs(b.y1 - 740) < 6][0]
        src.insert_link({"kind": pymupdf.LINK_GOTO, "from": pymupdf.Rect(box.x0, box.y0, box.x1, 775), "page": 1,
                         "to": pymupdf.Point(72, 90)})
        pdf_path = os.path.join(tmp, "lien-ket.pdf")
        doc_pdf.save(pdf_path)
        doc_pdf.close()
        found = sorted(m.split(",")[0].split(" (")[0] for _, m in check_pdf(pdf_path))
        assert found == sorted(["Tham chiếu Bảng 3.1 tới sai đích", "Tham chiếu Hình 4.1 tới sai đích",
                                "Dòng mục lục không tới đúng mục", "Dòng mục lục không tới đúng mục",
                                "Dòng mục lục không tới đúng mục", "Trích dẫn [20] tới sai chỗ trên trang",
                                "Trích dẫn [11] tới sai chỗ trên trang",
                                "Trích dẫn [11] tới sai chỗ trên trang", "Trích dẫn tới trang không có nguồn [12]"]), found
        # Tệp trên chỉ dùng phông đã nhúng. Phông mặc định bên dưới lặp trên hai trang.
        with pymupdf.open() as sample:
            for _ in range(2):
                sample.new_page().insert_text((72, 100), "Test")
            sample.save(os.path.join(tmp, "font.pdf"))
        notices = check_pdf(os.path.join(tmp, "font.pdf"))
        assert len(notices) == 1 and notices[0][1].count("Helvetica") == 1, notices
        # Hai mục, hai tiêu đề đứng sát nhau; đích phải ở đúng mục, không ở mục ngay dưới.
        near = [(68.4, "[11] Nguồn A"), (90.4, "[12] Nguồn B")]
        inside = lambda y, n: _entry_span(near, n)[0] <= y <= _entry_span(near, n)[1]
        assert [inside(y, 11) for y in (68, 90, 110, 650)] == [True, False, False, False] and inside(90, 12)
        long = [(533.2, "[7] Nguồn G"), (555, "a"), (578, "b"), (600, "c"), (623, "url"), (651, "[8] Nguồn H")]
        assert _entry_span(long, 7)[0] <= 623 <= _entry_span(long, 7)[1]  # đích thật cách dòng đầu 90 pt
        heads = [(68.4, "1.1 Kết luận"), (90.4, "1.2 Đề xuất"), (130, "1.3 Đánh giá về"), (152, "tốc độ")]
        assert _heading_at(heads, 68, "1.1 Kết luận") and not _heading_at(heads, 90, "1.1 Kết luận")
        assert _heading_at(heads, 78, "1.2 Đề xuất") and _heading_at(heads, 118, "1.3 Đánh giá về tốc độ")  # khoảng trước 12 pt
        # Ghép từng dòng mục lục PDF với Word. Tiêu đề khác trùng tên với phần bị cắt không được che lỗi; số
        # trang in phải bằng PAGEREF.
        from docx.oxml import parse_xml
        from docx.oxml.ns import nsdecls
        pair = docx.Document()
        ws.setup(pair, "thesis")
        heads = ("Kết luận về tốc độ", "Kết luận")
        for k, h in enumerate(heads, 1):
            q = pair.add_paragraph()
            if k == 1:  # mở trường TOC, để kết thúc ở dòng cuối
                for r in ws._field(q, 'TOC \\o "1-3" \\h', "")[-2:]:
                    r._r.getparent().remove(r._r)
            q.add_run(f"1.{k}\t{h}\t")
            ws._field(q, f"PAGEREF _Toc{k} \\h", "2")
        q.add_run()._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>'))
        for k, h in enumerate(heads, 1):
            q = pair.add_paragraph(h, style="Heading 2")
            ws._bookmark(pair, q, f"_Toc{k}", q.runs[0], q.runs[0])
        pair_path = os.path.join(tmp, "ghep-muc-luc.docx")
        pair.save(pair_path)
        good = [("1.1 Kết luận về tốc độ", "2", "t"), ("1.2 Kết luận", "2", "t")]
        for rows_, want_ in ((good, []), ([("1.1 Kết luận", "2", "t"), good[1]], ["khác tiêu đề"]),
                             ([("1.1 Kết luận về tốc độ", "9", "t"), good[1]], ["in số trang 9"]),
                             ([("1.3 Kết luận về tốc độ", "2", "t"), good[1]], ["khác tiêu đề"]), (good[:1], ["kiểm tay"])):
            msgs_ = [m for _, m in _links_vs_docx(pair_path, [], rows_)]
            assert len(msgs_) == len(want_) and all(w in m for w, m in zip(want_, msgs_)), (rows_, msgs_)
        # Giới hạn đã biết: Word chưa cập nhật trường, cả PAGEREF lẫn PDF cùng ghi 9 thì phép ghép không thấy.
        for code_run in pair.element.body.iter(f"{W}t"):
            if code_run.text == "2":
                code_run.text = "9"
        pair.save(pair_path)
        assert _links_vs_docx(pair_path, [], [(n, "9", w) for n, _, w in good]) == []
        # mất vùng bấm: Word có hai trích dẫn bấm được, PDF chỉ còn một
        lost_doc = docx.Document()
        ws.setup(lost_doc, "thesis")
        ws.paragraph(lost_doc, "Theo {cite:A} và {cite:B}.")
        ws.references(lost_doc, [("A", "A. Alpha, 2020."), ("B", "B. Beta, 2021.")])
        lost_path = os.path.join(tmp, "mat-lien-ket.docx")
        lost_doc.save(lost_path)
        assert _links_vs_docx(lost_path, [("1", "trang 1")], []) and not _links_vs_docx(lost_path, [("1", "t"), ("2", "t")], [])
    print("selftest ok")


def _png(path, w, h):
    import struct
    import zlib
    raw = b"".join(b"\x00" + b"\xff" * (w * 3) for _ in range(h))
    chunk = lambda t, d: struct.pack(">I", len(d)) + t + d + struct.pack(">I", zlib.crc32(t + d) & 0xFFFFFFFF)
    with open(path, "wb") as f:
        f.write(b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", w, h, 8, 2, 0, 0, 0)) + chunk(b"IDAT", zlib.compress(raw)) + chunk(b"IEND", b""))


NUM_IN = re.compile(r"(?:PL\.)?\d+(?:\.\d+)?")
CAP_START = re.compile(r"(Bảng|Hình) (PL\.\d+|\d+\.\d+)\.")


def _pdf_lines(page):
    """(y trên, chữ) của từng dòng trên trang, từ trên xuống."""
    out = []
    for b in page.get_text("dict")["blocks"]:
        for l in b.get("lines", []):
            s = " ".join("".join(sp["text"] for sp in l["spans"]).split())
            if s:
                out.append((l["bbox"][1], s))
    return sorted(out)


def _pdf_links(pdf):
    """Liên kết nội bộ theo thứ tự, gộp các vùng bấm liền nhau của cùng một mục (dòng mục lục dài xuống hai dòng, “[n]”
    bị chia nhiều vùng chữ): cùng trang, cùng đích, vùng sau ở dòng kế hay sát bên phải. Hai trích dẫn cùng nguồn cách
    nhau bằng chữ vẫn là hai liên kết. Mỗi phần tử: [trang, vùng bấm, các vùng, trang đích, điểm đích]."""
    import pymupdf
    out = []
    for i, pg in enumerate(pdf):
        edge = max([b[2] for b in pg.get_text("blocks")] + [0])  # lề phải của chữ trên trang
        for lk in pg.get_links():
            if lk.get("kind") != pymupdf.LINK_GOTO:
                continue
            r, to = pymupdf.Rect(lk["from"]), lk.get("to") or pymupdf.Point(0, 0)
            last = out[-1] if out else None
            if last and last[0] == i and last[3] == lk["page"] and abs(last[4].y - to.y) < 1 and abs(last[4].x - to.x) < 1:
                prev = last[2][-1]
                # dòng kế của cùng một mục: vùng trước chạm lề phải, vùng sau bắt đầu lùi về trái. Hai trích dẫn cùng
                # nguồn ở hai dòng liền nhau thì không gộp.
                next_line = r.y0 > prev.y0 + 2 and r.y0 - prev.y1 < 6 and prev.x1 > edge - 20 and r.x0 < prev.x0 + 1
                beside = abs(r.y0 - prev.y0) < 2 and -1 <= r.x0 - prev.x1 < 2.5
                if next_line or beside:
                    last[1] |= r
                    last[2].append(r)
                    continue
            out.append([i, r, [r], lk["page"], to])
    return out


def _num_name(text):
    """(số mục, tên) của một tiêu đề hay dòng mục lục: “1.10 Kết luận” -> ("1.10", "kết luận"), “CHƯƠNG 2: X” ->
    ("chương 2", "x"), “Bảng 3.1. Tên” -> ("bảng 3.1", "tên"), tiêu đề không số -> (None, tên)."""
    t = " ".join(unicodedata.normalize("NFC", text).lower().split())
    m = re.match(r"(chương \d+|(?:bảng |hình )?(?:pl\.\d+|\d+(?:\.\d+)*))(?:[.:]|\s*[–—-](?=\s))?(?:\s+|$)", t)
    return (m.group(1), t[m.end():].strip(" .:")) if m else (None, t.strip(" .:"))


def _heading_at(rows, y, entry):
    """Dòng đầu tiên từ điểm đích y trở xuống có là tiêu đề cùng số, cùng tên với dòng mục lục entry không. Word đặt đích ở
    mép trên của đoạn, kể cả khoảng cách trước, nên tiêu đề khác đứng sát bên không được tính. Tiêu đề dài thì ghép các
    dòng kế tiếp. So trọn số (“1.1” khác “1.10”) và trọn tên."""
    num, name = _num_name(entry)
    below = [(yy, s) for yy, s in rows if yy >= y - 6]
    if not below or below[0][0] > y + 45:
        return False
    text = ""
    for _, s in below:
        text = f"{text} {s}".strip()
        got_num, got_name = _num_name(text)
        if got_num == num and got_name == name:
            return True
        if not name.startswith(got_name):
            return False
    return False


def _entry_span(rows, n):
    """(y đầu, y cuối) mà đích của trích dẫn [n] được phép nằm: từ dòng bắt đầu bằng “[n]” đến dòng cuối liền mạch của mục
    (các dòng cách nhau không quá 30 pt), luôn dừng trước mục kế tiếp. Không có mục [n] thì None."""
    k = next((i for i, (_, s) in enumerate(rows) if s.startswith(f"[{n}]")), None)
    if k is None:
        return None
    first = last = rows[k][0]
    for y, s in rows[k + 1:]:
        if re.match(r"\[\d+\]", s):
            return first - 6, min(last + 15, y - 6)
        if y - last > 30:
            break
        last = y
    return first - 6, last + 15


def check_pdf(path, docx_path=None):
    """F10 trên bản PDF xuất sau khi cập nhật trường. Mỗi liên kết nội bộ phải tới đúng thứ nó trỏ tới, ở gần điểm đích:
    trích dẫn “[n]” (cả khi chỉ số n bấm được) tới mục [n] của danh mục, không tới mục khác hay đoạn văn nhắc [n];
    “Bảng 3.1” tới chú thích Bảng 3.1 (đúng loại, đầu dòng); dòng mục lục, danh mục tới tiêu đề cùng số và tên. Có tệp
    Word (docx_path) thì còn đối chiếu từng trường REF có liên kết với vùng bấm trong PDF để thấy liên kết bị mất. Cần
    PyMuPDF. Đây là phép kiểm vị trí trên PDF: không thay việc bấm thử trong Word, 0 cảnh báo không phải là nghiệm thu."""
    import collections
    import unicodedata
    import pymupdf
    pdf, out = pymupdf.open(path), []
    # Danh sách tài nguyên có thể chứa phông không dùng. Type3 tự định nghĩa hình chữ trong PDF.
    missing = sorted({name for page in pdf for _, ext, kind, name, *_ in page.get_fonts()
                      if ext == "n/a" and kind != "Type3"})
    if missing:
        out.append(("F10", "PDF có tài nguyên phông chưa nhúng (" + ", ".join(missing)
                    + "). In thử một trang để kiểm tra dấu tiếng Việt và ngắt dòng."))
    texts = [" ".join(p.get_text().split()) for p in pdf]
    lines = {}
    get = lambda n: lines.setdefault(n, _pdf_lines(pdf[n]))
    # đầu trang, chân trang: dòng lặp lại ở nhiều trang, bỏ khi đọc chữ trong vùng bấm
    freq = collections.Counter(s for n in range(len(pdf)) for s in {s for _, s in get(n)})
    repeated = {s for s, c in freq.items() if c >= max(3, len(pdf) // 2)}
    for i, t in enumerate(texts):
        for m in FIELD_ERROR.finditer(t):
            out.append(("F10", f"Trang {i + 1}: chữ lỗi trường {m.group(0)!r}"))
    links = _pdf_links(pdf)
    body_tokens = []  # (số đọc được trong vùng bấm, nơi) của liên kết thân bài, để đối chiếu với Word
    toc_rows = []  # (dòng, số trang in, nơi) của mục lục và danh mục
    for i, rect, rects, dest, to in links:
        pg = pdf[i]
        # chữ theo vị trí trên trang: chân trang lọt vào vùng bấm đứng sau cùng, bị cắt cùng dấu chấm dẫn
        parts = [s for r in rects for s in pg.get_text("text", clip=r, sort=True).split("\n")]
        word = " ".join(" ".join(s for s in parts if " ".join(s.split()) not in repeated).split())
        where = f"trang {i + 1} → trang {dest + 1}: {word[:40]!r}"
        window = [(y, s) for y, s in get(dest) if to.y - 80 <= y <= to.y + 25]
        # dòng mục lục, danh mục: có dấu chấm dẫn, hoặc tên dài kín dòng (chỉ còn một dấu chấm) và số trang ở cuối
        if re.search(r"\.{4,}", word) or (rect.width > 0.6 * pg.rect.width and re.search(r"\d\s*$", word)):
            # bỏ dấu chấm dẫn và số trang; dòng kín không còn dấu chấm dẫn thì bỏ số trang đứng sau dấu cách, dấu chấm
            entry = re.sub(r"\s*\.{4,}.*$", "", word) if re.search(r"\.{4,}", word) else \
                re.sub(r"[\s.]+(?:\d+|[ivxlc]+)\s*$", "", word)
            page = re.search(r"\.{4,}\s*(\d+|[ivxlc]+)\b", word) or re.search(r"(\d+|[ivxlc]+)\s*$", word)
            toc_rows.append((entry, page.group(1) if page else "", where))
            rows = [(y, s) for y, s in get(dest) if s not in repeated]
            if not _heading_at(rows, to.y, entry):
                out.append(("F10", f"Dòng mục lục không tới đúng mục (cùng số, cùng tên ở gần điểm đích), {where}"))
            continue
        # chữ ngay bên trái vùng bấm (không lấn vào vùng bấm), bỏ dấu cách: “[” của “[11, tr. 5]”, “Bảng” của “Bảng 3.1”
        left = "".join(pg.get_textbox(pymupdf.Rect(rect.x0 - 50, rect.y0, rect.x0 - 0.5, rect.y1)).split())
        bare = re.fullmatch(r"\d+", word.strip("[],;.)( "))
        # trích dẫn, kể cả “[n, tr. 5]” chỉ có n bấm được (vùng bấm Word xuất trong ô bảng có thể rộng hơn con số)
        inner = re.search(r"\[(\d+)(?:[,\]]|$)", word)
        if word.startswith("[") or (bare and left.endswith("[")) or (inner and len(re.findall(r"\[\d+", word)) == 1):
            n = re.search(r"\d+", word[inner.start():] if inner and not word.startswith("[") else word).group(0)
            body_tokens.append((n, where))
            span = _entry_span([(y, s) for y, s in get(dest) if s not in repeated], n)
            if f"[{n}]" not in texts[dest] or span is None:
                out.append(("F10", f"Trích dẫn tới trang không có nguồn [{n}], {where}"))
            elif not span[0] <= to.y <= span[1]:
                out.append(("F10", f"Trích dẫn [{n}] tới sai chỗ trên trang (đích y={to.y:.0f} pt, mục [{n}] từ y={span[0]:.0f} "
                                   f"đến {span[1]:.0f} pt), {where}"))
            continue
        num = NUM_IN.search(word)
        if num and "." in num.group(0):
            kind = re.search(r"(Bảng|Hình)$", unicodedata.normalize("NFC", left)) or re.match(r"(Bảng|Hình)", word)
            kind = kind.group(1) if kind else None
            body_tokens.append((num.group(0), where))
            caps = [(y, m.group(1), m.group(2)) for y, s in window for m in [CAP_START.match(s)] if m and y <= to.y + 20]
            ok = caps and caps[-1][2] == num.group(0) and (kind is None or caps[-1][1] == kind)
            # công thức: số trong ngoặc ở cuối dòng của chính công thức, không phải câu nhắc "công thức (2.1)"
            ok = ok or (kind is None and any(t.endswith(f"({num.group(0)})") and "công thức" not in t.lower() for _, t in window))
            if not ok:
                got = f"{caps[-1][1]} {caps[-1][2]}" if caps else "không có chú thích"
                out.append(("F10", f"Tham chiếu {kind or ''} {num.group(0)} tới sai đích (gần điểm đích: {got}), {where}".replace("  ", " ")))
            continue
        out.append(("F10", f"Không nhận ra loại liên kết, xem tay: {where}"))
    if docx_path:
        out += _links_vs_docx(docx_path, body_tokens, toc_rows)
    return out


def _toc_vs_docx(body, lines, toc_rows):
    """Ghép từng dòng mục lục, danh mục của PDF với dòng cùng thứ tự trong Word (lines), rồi so số mục, trọn tên với chính
    tiêu đề mà dòng đó trỏ tới (không phải một tiêu đề trùng tên khác) và số trang in với kết quả PAGEREF đã lưu."""
    # bỏ khác biệt chỉ do cách xuống dòng, loại gạch nối
    norm = lambda t: "".join(t.replace("\u2011", "-").replace("\u200b", "").split())
    marked = {b.get(f"{W}name"): p for p in body.iter(f"{W}p") for b in p.iter(f"{W}bookmarkStart")}
    out = []
    for el, (entry, shown, where) in zip(lines, toc_rows):
        ref = next(((m.group(1), res.strip()) for code, res in field_results(el)
                    for m in [re.match(r"\s*PAGEREF\s+(\S+)", code)] if m), None)
        if ref is None or ref[0] not in marked:
            out.append(("F10", f"Dòng mục lục trong Word không có số trang PAGEREF tới tiêu đề nào, kiểm tay: {text(el).strip()[:40]!r}"))
            continue
        num, name = _num_name(entry)
        word_num = _num_name(text(el))[0]
        head = _num_name(text(marked[ref[0]]))[1]
        if num != word_num or norm(name) != norm(head):
            out.append(("F10", f"Dòng mục lục trong PDF khác tiêu đề nó trỏ tới trong Word ({word_num or ''} {head[:50]}), {where}"))
        if shown.lower() != ref[1].lower():
            out.append(("F10", f"Mục lục PDF in số trang {shown or 'trống'}, Word ghi {ref[1]}: xuất lại PDF, {where}"))
    return out


def _links_vs_docx(docx_path, body_tokens, toc_rows):
    """Đối chiếu trường Word với vùng bấm PDF: mỗi trường REF có \\h (trích dẫn, tham chiếu) ngoài mục lục phải có một
    vùng bấm, theo thứ tự, cùng số; mỗi dòng mục lục, danh mục phải có một vùng bấm cùng số, tên và số trang in."""
    import difflib
    d = docx.Document(docx_path)
    body = d.element.body
    owner = toc_owner(body)
    want, toc_lines = [], []
    for el in body.iter(f"{W}p"):
        if el in owner:
            if text(el).strip():
                toc_lines.append(el)
            continue
        for code, shown in field_results(el):
            if re.match(r"\s*REF\s", code) and re.search(r"\\h\b", code):
                m = NUM_IN.search(shown)
                want.append((m.group(0) if m else shown.strip(), text(el).strip()[:40]))
    out = []
    got = [n for n, _ in body_tokens]
    sm = difflib.SequenceMatcher(None, [n for n, _ in want], got, autojunk=False)
    lost = [want[k] for tag, i1, i2, j1, j2 in sm.get_opcodes() if tag in ("delete", "replace") for k in range(i1, i2)]
    extra = [body_tokens[k] for tag, i1, i2, j1, j2 in sm.get_opcodes() if tag in ("insert", "replace") for k in range(j1, j2)]
    if lost:
        out.append(("F10", f"{len(lost)}/{len(want)} trích dẫn, tham chiếu có liên kết trong Word không thấy vùng bấm tương ứng "
                           f"trong PDF (mất liên kết khi xuất, hay số khác): [{lost[0][0]}] trong {lost[0][1]!r}"))
    if extra:
        out.append(("F10", f"{len(extra)} vùng bấm trong PDF không khớp trường nào trong Word: {extra[0][1]}"))
    if len(toc_lines) != len(toc_rows):  # không ghép được theo thứ tự: đừng so lệch hàng
        out.append(("F10", f"Mục lục và danh mục có {len(toc_lines)} dòng trong Word nhưng {len(toc_rows)} dòng bấm được trong PDF: "
                           "chưa so được từng dòng, kiểm tay"))
        return out
    return out + _toc_vs_docx(body, toc_lines, toc_rows)


def properties(path):
    """Dòng thuộc tính tệp để người giao đối chiếu. Người sửa cuối khác tác giả chưa phải lỗi nên không tính là cảnh báo."""
    cp = docx.Document(path).core_properties
    return (f"{path}: thuộc tính tệp: tác giả “{cp.author or ''}”, người sửa cuối “{cp.last_modified_by or ''}”, tiêu đề “{cp.title or ''}”, "
            f"lưu lần cuối {cp.modified or 'không ghi'} (UTC)")


def main(argv):
    if argv == ["--selftest"]:
        return selftest()
    profile, template, pdfs = "thesis", None, []
    while argv[:1] in (["--profile"], ["--template"], ["--pdf"]):
        if argv[0] == "--profile":
            profile = argv[1]
        elif argv[0] == "--pdf":
            pdfs.append(argv[1])
        else:
            template = argv[1]
        argv = argv[2:]
    total = 0
    for path in pdfs:  # một tệp Word kèm theo: đối chiếu trường của nó với vùng bấm của PDF
        found = check_pdf(path, argv[0] if len(argv) == 1 else None)
        if len(argv) == 1:
            lists, seen, count = list_positions(path, argv[0])
            found += lists + formula_positions(path, argv[0])
            if count:
                print(f"{path}: vị trí chữ của {seen}/{count} ý danh sách đã đối chiếu trên PDF"
                      + (", các ý còn lại phải xem bằng mắt" if seen < count else ""), file=sys.stderr)
        for code, msg in found:
            print(f"{path}: [{code}] {msg}")
            total += 1
    for path in argv:
        for code, msg in check(path, profile, template):
            print(f"{path}: [{code}] {msg}")
            total += 1
        print(properties(path), file=sys.stderr)
    print(f"{total} chỗ cần xem lại (bộ định dạng {profile}).", file=sys.stderr)


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    main(sys.argv[1:])
