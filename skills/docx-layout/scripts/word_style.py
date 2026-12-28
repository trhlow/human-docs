"""Dựng tài liệu Word theo SKILL.md của docx-layout bằng python-docx. Thông số từng bộ định dạng: references/profiles.md.

    import sys; sys.path.insert(0, "<thư mục skill docx-layout>/scripts")
    import docx, word_style as ws
    doc = docx.Document()                      # có mẫu: docx.Document("mau.docx") rồi ws.setup(doc, "thesis", template=True)
    ws.setup(doc, "thesis")                    # "thesis" (đồ án) | "report" (báo cáo)
    doc.add_paragraph("Tổng quan", style="Heading 1")          # thesis -> CHƯƠNG 1: TỔNG QUAN; report -> 1. Tổng quan
    doc.add_paragraph("Bài toán", style="Heading 2")           # -> 1.1 Bài toán
    doc.add_paragraph("Nội dung ...")                          # Normal: căn đều hai bên
    ws.paragraph(doc, "Theo {cite:nguyen2014}, việc cần làm ở Bảng {ref:viec}.")  # trích dẫn, tham chiếu bấm được
    ws.table(doc, [["Việc", "Ai làm"], ["Cắm dây LAN", "Người ở trường"]], caption="Bảng 1.1. Việc cần làm", label="viec")
    ws.picture(doc, "erd.png", "Hình 1.1. Sơ đồ ERD", text_px=12)  # cảnh báo khi chữ trong ảnh in ra dưới 8 pt
    ws.bullets(doc, ["Máy chủ chạy MySQL", "Máy thí sinh chỉ cần trình duyệt"])
    ws.steps(doc, ["Cài .NET 8", "Chạy dotnet run"])  # danh sách đánh số 1., 2., ...
    ws.code(doc, ["dotnet build", "dotnet test"])
    ws.equation(doc, ["m = ", ws.frac("a + b", "2")], number="1.1", label="tb")  # công thức: references/formulas.md
    doc.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(doc, [("nguyen2014", "N. H. Dũng, N. T. Nghe, ...")])  # đánh số tự động, thứ tự theo quy định
    ws.metadata(doc, author="Tên người viết", title="Báo cáo")
    doc.save("bao-cao.docx")

Mục lục, số trang, số chú thích (SEQ), trích dẫn và tham chiếu (REF) do Word tính lại khi Update Field.
"""
import docx
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.image.image import Image
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Emu, Pt, RGBColor

FONT = "Times New Roman"
MONO = "Consolas"
BLACK = RGBColor(0, 0, 0)
CODE_FILL = "F2F2F2"
NUM_ID = 9017  # id riêng cho danh sách đa cấp của tiêu đề, khó trùng với id có sẵn trong mẫu
UNNUMBERED = "Heading 1 Không số"
TITLE_NOTOC = "Tiêu đề ngoài mục lục"  # MỤC LỤC, trang nhận xét: như Heading 1 Không số nhưng không vào mục lục
UNNUMBERED_2 = "Heading 2 Không số"  # mục con của MỞ ĐẦU, PHỤ LỤC: Heading 2 có số sẽ bị đếm vào chương
TABLE_CAPTION = "Caption Table"  # tên bảng: in đậm, đặt trên bảng; style Caption (tên hình): in đậm, đặt dưới hình
SHORT = 25  # ô ngắn hơn chừng này ký tự không được xuống dòng

# Lề (trên, dưới, trái, phải) cm trên khổ A4 dọc. report lấy cận dưới của NĐ 30/2020 Phụ lục I, Mục I.3 (trên, dưới
# 2–2,5; trái 3–3,5; phải 1,5–2). line_range: khoảng giãn dòng check_docx chấp nhận cho style thân bài.
PROFILES = {
    # Đồ án, khóa luận, luận văn khi trường không phát mẫu. Lề phải 2 cm, thụt đầu dòng, cách đoạn 6 pt, chương sang trang
    # mới: theo khảo sát 22 quy định trình bày của các trường (references/survey.md). Còn lại là mặc định của skill.
    "thesis": dict(margins_cm=(2, 2, 3, 2), body_pt=13, line=1.5, after=6, indent_cm=1.0, chapter_page=True,
                   levels=("CHƯƠNG %1:", "%1.%2", "%1.%2.%3"), h1_caps=True, h1_center=True,
                   line_range=(1.5, 1.5)),
    # Báo cáo thực tập, báo cáo công việc, báo cáo khác. Thụt đầu dòng 1,27 cm như phần nội dung của NĐ 30 (II.6.e).
    "report": dict(margins_cm=(2, 2, 3, 1.5), body_pt=13, line=1.5, after=6, indent_cm=1.27, chapter_page=False,
                   levels=("%1.", "%1.%2.", "%1.%2.%3."), h1_caps=False, h1_center=False,
                   line_range=(1.0, 1.5)),
}


def _black_font(style_or_run_font, name=FONT, size=None, bold=None, caps=None):
    f = style_or_run_font
    f.name = name
    f.color.rgb = BLACK
    if size is not None:
        f.size = Pt(size)
    if bold is not None:
        f.bold = bold
    if caps is not None:
        f.all_caps = caps
    rpr = f._element.get_or_add_rPr()
    fonts = rpr.get_or_add_rFonts()
    # Các style Heading của Word lấy font và màu từ theme: thuộc tính theme thắng tên font, nên phải xoá đi.
    for attr in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
        fonts.attrib.pop(qn(attr), None)
    for attr in ("w:eastAsia", "w:cs"):
        fonts.set(qn(attr), name)
    color = rpr.find(qn("w:color"))
    if color is not None:
        for attr in ("w:themeColor", "w:themeShade", "w:themeTint"):
            color.attrib.pop(qn(attr), None)


# Các phần tử đứng sau w:shd và w:outlineLvl trong w:pPr: Word cần đúng thứ tự của đặc tả, nên chèn trước phần tử đầu tiên có mặt.
_AFTER_SHD = ("tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
              "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
              "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId",
              "cnfStyle", "rPr", "sectPr", "pPrChange")
_AFTER_OUTLINE = ("divId", "cnfStyle", "rPr", "sectPr", "pPrChange")


def _insert(ppr, el, after):
    for child in ppr:
        if child.tag in {qn(f"w:{n}") for n in after}:
            child.addprevious(el)
            return
    ppr.append(el)


def _style(doc, name, base="Normal"):
    try:
        return doc.styles[name]
    except KeyError:
        s = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = doc.styles[base]
        return s


def _paragraph_format(style, align, line=1.5, before=0, after=6, keep_next=False):
    pf = style.paragraph_format
    pf.alignment = align
    pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE if line != 1 else WD_LINE_SPACING.SINGLE
    pf.line_spacing = line
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.keep_with_next = keep_next
    pf.first_line_indent = Cm(0)  # không thừa hưởng thụt đầu dòng của Normal


def _heading_indents(center_h1):
    """(left, hanging) twip của Heading 1–3: mặc định của skill. Số mục 1.1 ở lề, số tiểu mục 1.1.1 lùi tới chỗ chữ của
    mục; dòng thứ hai của tiêu đề dài thẳng với chữ đầu, không về lề. Hanging vừa số "3.10." (1,03 cm) và "3.10.1."
    (1,38 cm) ở cỡ 13 đậm. Chương căn giữa thì không thụt."""
    return [(0, 0) if center_h1 else (425, 425), (709, 709), (709 + 851, 851)]


def _numbering(doc, texts, center_h1=False):
    """Danh sách đa cấp (ví dụ CHƯƠNG 1: / 1.1 / 1.1.1) gắn vào Heading 1–3 (Word tự đánh số, mục lục lấy số theo)."""
    numbering = doc.part.numbering_part.element
    if numbering.find(f'{qn("w:num")}[@{qn("w:numId")}="{NUM_ID}"]') is not None:
        return
    lvl = "".join(
        f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="Heading{i + 1}"/>'
        f'<w:lvlText w:val="{text}"/><w:lvlJc w:val="left"/><w:suff w:val="{"space" if hang == 0 else "tab"}"/>'
        f'<w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr></w:lvl>'
        for i, (text, (left, hang)) in enumerate(zip(texts, _heading_indents(center_h1)))
    )
    abstract = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{NUM_ID}"><w:multiLevelType w:val="multilevel"/>{lvl}</w:abstractNum>')
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)  # mọi abstractNum phải đứng trước các num
    else:
        numbering.append(abstract)
    numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{NUM_ID}"><w:abstractNumId w:val="{NUM_ID}"/></w:num>'))


def _has_style(doc, name):
    try:
        doc.styles[name]
        return True
    except KeyError:
        return False


def setup(doc, profile="thesis", template=False):
    """Khổ A4 dọc, lề, Normal, Heading 1–3, Heading 1 Không số, Caption, Code theo PROFILES[profile].

    template=True: tài liệu mở từ mẫu của nơi nhận. Mẫu thắng: không đổi khổ giấy, lề hay style nào mẫu đã có, chỉ
    thêm Caption, Code và Heading 1 Không số nếu mẫu thiếu."""
    p = PROFILES[profile]
    body_pt = p["body_pt"]
    for name in ("Heading 1", "Heading 2", "Heading 3", UNNUMBERED):  # không đường kẻ dưới tiêu đề, kể cả viền của mẫu
        if _has_style(doc, name):
            for b in doc.styles[name].element.findall(f'{qn("w:pPr")}/{qn("w:pBdr")}'):
                b.getparent().remove(b)
    if template:
        if not _has_style(doc, "Caption"):
            _paragraph_format(_style(doc, "Caption"), WD_ALIGN_PARAGRAPH.CENTER, line=1, before=3, after=6)
        if not _has_style(doc, "Code"):
            _code_style(doc)
        if not _has_style(doc, TABLE_CAPTION):
            _table_caption_style(doc, body_pt)
        if not _has_style(doc, UNNUMBERED):
            _unnumbered_style(doc, body_pt)
        if not _has_style(doc, UNNUMBERED_2):
            _unnumbered_sub_style(doc)
        if not _has_style(doc, TITLE_NOTOC):
            _title_notoc_style(doc)
        if p["chapter_page"]:  # mẫu dùng Ctrl+Enter trước mỗi chương; nội dung mới mở trang bằng thuộc tính của style
            for name in ("Heading 1", UNNUMBERED, TITLE_NOTOC):
                if doc.styles[name].paragraph_format.page_break_before is None:
                    doc.styles[name].paragraph_format.page_break_before = True
            # tiêu đề không số luôn đứng đầu trang: khoảng trước 0. Word bỏ khoảng này sau ngắt trang nhưng giữ sau ngắt
            # phần, nên tiêu đề đầu tiên sau bìa thấp hơn các trang khác 12 pt
            doc.styles[UNNUMBERED].paragraph_format.space_before = Pt(0)
        template_body(doc)
        return doc

    top, bottom, left, right = p["margins_cm"]
    for s in doc.sections:
        s.page_width, s.page_height = Cm(21), Cm(29.7)
        s.top_margin, s.bottom_margin, s.left_margin, s.right_margin = Cm(top), Cm(bottom), Cm(left), Cm(right)

    normal = doc.styles["Normal"]
    _black_font(normal.font, size=body_pt, bold=False)
    _paragraph_format(normal, WD_ALIGN_PARAGRAPH.JUSTIFY, line=p["line"], after=p["after"])
    normal.paragraph_format.first_line_indent = Cm(p["indent_cm"])

    _numbering(doc, p["levels"], p["h1_center"])
    h1 = WD_ALIGN_PARAGRAPH.CENTER if p["h1_center"] else WD_ALIGN_PARAGRAPH.LEFT
    specs = [("Heading 1", body_pt + 1, h1, p["h1_caps"], 12, 12),
             ("Heading 2", body_pt, WD_ALIGN_PARAGRAPH.LEFT, False, 12, 6),
             ("Heading 3", body_pt, WD_ALIGN_PARAGRAPH.LEFT, False, 6, 6)]
    for level, ((name, size, align, caps, before, after), (left, hang)) in enumerate(zip(specs, _heading_indents(p["h1_center"]))):
        s = doc.styles[name]
        _black_font(s.font, size=size, bold=True, caps=caps)
        s.font.italic = False
        _paragraph_format(s, align, line=p["line"], before=before, after=after, keep_next=True)
        # Thụt đặt cả trên style, như danh sách thường: thụt của style thắng thụt của mức đánh số.
        s.paragraph_format.left_indent, s.paragraph_format.first_line_indent = Emu(left * 635), Emu(-hang * 635)
        numpr = s.element.get_or_add_pPr().get_or_add_numPr()
        numpr.get_or_add_ilvl().val = level
        numpr.get_or_add_numId().val = NUM_ID

    _unnumbered_style(doc, body_pt)
    _unnumbered_sub_style(doc)
    _title_notoc_style(doc)

    caption = _style(doc, "Caption")
    _black_font(caption.font, size=body_pt, bold=True)  # khảo sát: tên hình in đậm 4/5 (references/survey.md)
    caption.font.italic = False
    _paragraph_format(caption, WD_ALIGN_PARAGRAPH.CENTER, line=1, before=3, after=6)
    _table_caption_style(doc, body_pt)
    if p["chapter_page"]:  # mỗi chương, kể cả MỞ ĐẦU, KẾT LUẬN, bắt đầu trang mới: không chèn Ctrl+Enter tay
        doc.styles["Heading 1"].paragraph_format.page_break_before = True
        doc.styles[UNNUMBERED].paragraph_format.space_before = Pt(0)  # luôn đầu trang, xem nhánh template ở trên

    _code_style(doc)

    for name in ("Title", "Subtitle", "TOC Heading", "Header", "Footer", "List Paragraph",
                 "toc 1", "toc 2", "toc 3", "table of figures"):
        try:
            _black_font(doc.styles[name].font)
        except KeyError:
            pass
    _page_numbers(doc, body_pt, skip_first=profile == "thesis")  # mặc định của skill: giữa chân trang; thesis bỏ số ở trang bìa
    return doc


def _style_value(style, get):
    """Giá trị đầu tiên khác None theo chuỗi style cha."""
    while style is not None:
        v = get(style)
        if v is not None:
            return v
        style = style.base_style
    return None


def _template_headings(doc):
    """Dáng nhìn thấy của tiêu đề mẫu (cỡ chữ, căn lề), chép vào Heading 1–3. Mẫu hay đặt trực tiếp trên đoạn mẫu cái mà
    style không có: mẫu của trường ghi Heading 2 13 pt nhưng các đoạn “Nội dung 1”, “Nội dung 2” đặt 14 pt căn đều; tiêu
    đề chương mẫu là đoạn Normal 14 pt, đậm, căn giữa. Mỗi cấp lấy giá trị gặp nhiều nhất trong các đoạn
    mẫu, chỉ khi giá trị đó chiếm quá nửa. Gọi trước khi Normal đổi theo thân bài, vì tiêu đề chương thừa hưởng Normal."""
    import re
    from collections import Counter
    out = {}
    for level in (1, 2, 3):
        name = f"Heading {level}"
        if not _has_style(doc, name):
            continue
        samples = [p for p in doc.paragraphs if p.text.strip() and (p.style.name == name or (
            level == 1 and p.style.name == "Normal" and re.match(r"(?:CHƯƠNG|Chương)\s+\d+\s*[:.]", p.text.strip())))]
        # bỏ chỗ giữ chỗ (“…”, không có chữ) và đoạn đặt cỡ chữ lẫn lộn giữa các run: chúng không cho biết ý của mẫu
        samples = [p for p in samples if re.search(r"[^\W\d_]", p.text) and
                   len({r.font.size for r in p.runs if r.text.strip()}) == 1]
        if not samples:
            continue
        def size(p):
            count = Counter()
            for r in p.runs:
                if r.text.strip():
                    count[r.font.size or _style_value(p.style, lambda s: s.font.size)] += len(r.text.strip())
            return count.most_common(1)[0][0] if count else None
        align = lambda p: p.paragraph_format.alignment if p.paragraph_format.alignment is not None else \
            _style_value(p.style, lambda s: s.paragraph_format.alignment)
        style = doc.styles[name]
        for attr, get, cur in (("size", size, _style_value(style, lambda s: s.font.size)),
                               ("alignment", align, _style_value(style, lambda s: s.paragraph_format.alignment))):
            value, n = Counter(get(p) for p in samples).most_common(1)[0]
            if value is not None and n * 2 > len(samples) and value != cur:
                out.setdefault(name, {})[attr] = value
    return out


def template_body(doc):
    """Mẫu của trường hay đặt định dạng thân bài trực tiếp trên các đoạn mẫu (Times New Roman, căn đều) trong khi style
    Normal còn font cũ (.VnTime). Chép định dạng nhìn thấy của đoạn thân bài mẫu vào Normal để đoạn mới viết giống mẫu.
    Đoạn mẫu là kiểu định dạng gặp nhiều nhất trong các đoạn Normal dài; mẫu không đặt trực tiếp gì thì không đổi. Tiêu
    đề cũng vậy: Heading 1–3 nhận cỡ chữ, căn lề nhìn thấy trên tiêu đề mẫu (_template_headings).
    check_docx gọi hàm này trên mẫu trước khi so, nên Normal và tiêu đề đã chép không bị báo là khác mẫu."""
    from collections import Counter
    for name, attrs in _template_headings(doc).items():
        if "size" in attrs:
            doc.styles[name].font.size = attrs["size"]
        if "alignment" in attrs:
            doc.styles[name].paragraph_format.alignment = attrs["alignment"]
    normal = doc.styles["Normal"]
    samples = [p for p in doc.paragraphs if p.style.name == "Normal" and len(p.text) > 60 and p.runs]
    if not samples:
        return
    look = lambda p: (p.paragraph_format.alignment, p.paragraph_format.line_spacing, p.paragraph_format.first_line_indent)
    common = Counter(look(p) for p in samples).most_common(1)[0][0]
    p = next(q for q in samples if look(q) == common)
    runs = [r for r in p.runs if r.text.strip()]
    fonts, sizes = {r.font.name for r in runs}, {r.font.size for r in runs}
    if len(fonts) == 1 and None not in fonts and fonts != {normal.font.name}:
        _black_font(normal.font, name=fonts.pop())
    if len(sizes) == 1 and None not in sizes:
        normal.font.size = sizes.pop()
    attrs = ("alignment", "line_spacing", "first_line_indent", "left_indent", "space_before", "space_after")
    changed = {a: getattr(p.paragraph_format, a) for a in attrs if getattr(p.paragraph_format, a) is not None}
    if not changed:
        return
    # Style con của Normal (tiêu đề, chú thích, mục lục) giữ đúng vị trí nhìn thấy: ghi rõ giá trị chúng đang thừa hưởng.
    defaults = {"alignment": WD_ALIGN_PARAGRAPH.LEFT, "line_spacing": 1.0, "first_line_indent": Cm(0), "left_indent": Cm(0),
                "space_before": Pt(0), "space_after": Pt(0)}
    children = [s for s in doc.styles if s.type == WD_STYLE_TYPE.PARAGRAPH and s.base_style is not None and s is not normal]
    before = {s.style_id: {a: _inherited(s, a) for a in changed} for s in children}
    # Đoạn có sẵn dùng Normal (bìa, trang ký của mẫu) giữ đúng dáng: ghi rõ giá trị đang hiện. Không làm thì bìa có thể
    # tràn trang khi Normal nhận thụt và giãn dòng của thân bài.
    from docx.text.paragraph import Paragraph
    for el in doc.element.body.iter(qn("w:p")):
        q = Paragraph(el, doc._body)
        if q.style is not None and q.style.style_id != normal.style_id:
            continue
        for a in changed:
            if getattr(q.paragraph_format, a) is None:
                old = getattr(normal.paragraph_format, a)
                setattr(q.paragraph_format, a, old if old is not None else defaults[a])
    for a, value in changed.items():
        setattr(normal.paragraph_format, a, value)
    for s in children:
        lvl_ind = _numbering_ind(doc, s)
        for a in changed:
            if getattr(s.paragraph_format, a) is not None or _inherited(s, a) == before[s.style_id][a]:
                continue
            if a in ("first_line_indent", "left_indent") and lvl_ind is not None:  # tiêu đề đánh số: lấy thụt của mức số
                s.paragraph_format.left_indent, s.paragraph_format.first_line_indent = lvl_ind
            else:
                setattr(s.paragraph_format, a, before[s.style_id][a] if before[s.style_id][a] is not None else defaults[a])


def _inherited(style, attr):
    while style is not None:
        value = getattr(style.paragraph_format, attr)
        if value is not None:
            return value
        style = style.base_style
    return None


def _numbering_ind(doc, style):
    """(thụt trái, thụt dòng đầu) của mức đánh số gắn với style, None nếu style không đánh số."""
    st = style
    while st is not None and st.element.find(f'{qn("w:pPr")}/{qn("w:numPr")}/{qn("w:numId")}') is None:
        st = st.base_style
    if st is None:
        return None
    numpr = st.element.find(f'{qn("w:pPr")}/{qn("w:numPr")}')
    num_id, ilvl = numpr.find(qn("w:numId")).get(qn("w:val")), numpr.find(qn("w:ilvl"))
    numbering = doc.part.numbering_part.element
    num = numbering.find(f'{qn("w:num")}[@{qn("w:numId")}="{num_id}"]')
    if num is None:
        return None
    absid = num.find(qn("w:abstractNumId")).get(qn("w:val"))
    lvl = numbering.find(f'{qn("w:abstractNum")}[@{qn("w:abstractNumId")}="{absid}"]/{qn("w:lvl")}'
                         f'[@{qn("w:ilvl")}="{ilvl.get(qn("w:val")) if ilvl is not None else 0}"]')
    ind = lvl.find(f'{qn("w:pPr")}/{qn("w:ind")}') if lvl is not None else None
    if ind is None:
        return None
    left = int(ind.get(qn("w:left")) or ind.get(qn("w:start")) or 0)
    first = -int(ind.get(qn("w:hanging"))) if ind.get(qn("w:hanging")) else int(ind.get(qn("w:firstLine")) or 0)
    return Emu(left * 635), Emu(first * 635)


def _unnumbered_style(doc, pt):
    """MỞ ĐẦU, KẾT LUẬN, TÀI LIỆU THAM KHẢO, PHỤ LỤC: như Heading 1 nhưng không số, không làm lệch số chương sau."""
    plain = _style(doc, UNNUMBERED, base="Heading 1")
    _black_font(plain.font, size=pt + 1, bold=True, caps=True)
    _paragraph_format(plain, WD_ALIGN_PARAGRAPH.CENTER, before=12, after=12, keep_next=True)
    plain.paragraph_format.left_indent = Cm(0)  # không thừa hưởng thụt của Heading 1
    ppr = plain.element.get_or_add_pPr()
    ppr.get_or_add_numPr().get_or_add_numId().val = 0  # numId 0: tắt số thừa hưởng từ Heading 1
    if ppr.find(qn("w:outlineLvl")) is None:  # vẫn vào mục lục ở cấp 1
        _insert(ppr, ppr.makeelement(qn("w:outlineLvl"), {qn("w:val"): "0"}), _AFTER_OUTLINE)
    return plain


def _unnumbered_sub_style(doc):
    """Mục con dưới tiêu đề không số ("1. Lý do chọn đề tài" trong MỞ ĐẦU, các mục của PHỤ LỤC): như Heading 2 nhưng
    không số. Heading 2 có số đặt trước chương đầu hay sau PHỤ LỤC bị Word đếm vào chương 1 hay chương cuối, mọi số chương,
    mục, bảng, hình sau đó lệch một (dựng thử báo cáo, 22/12/2026). Số "1." của mục con này gõ tay."""
    sub = _style(doc, UNNUMBERED_2, base="Heading 2")
    ppr = sub.element.get_or_add_pPr()
    ppr.get_or_add_numPr().get_or_add_numId().val = 0
    sub.paragraph_format.left_indent = sub.paragraph_format.first_line_indent = Cm(0)
    if ppr.find(qn("w:outlineLvl")) is None:  # vào mục lục ở cấp 2
        _insert(ppr, ppr.makeelement(qn("w:outlineLvl"), {qn("w:val"): "1"}), _AFTER_OUTLINE)
    return sub


def _title_notoc_style(doc):
    """Tiêu đề trang như MỤC LỤC, NHẬN XÉT CỦA GIẢNG VIÊN: giống Heading 1 Không số, mức đề cương thân bài (không vào
    mục lục). Mục lục không tự liệt kê chính nó."""
    s = _style(doc, TITLE_NOTOC, base=UNNUMBERED)
    ppr = s.element.get_or_add_pPr()
    old = ppr.find(qn("w:outlineLvl"))
    if old is not None:
        ppr.remove(old)
    _insert(ppr, ppr.makeelement(qn("w:outlineLvl"), {qn("w:val"): "9"}), _AFTER_OUTLINE)
    return s


def _table_caption_style(doc, pt):
    s = _style(doc, TABLE_CAPTION, base="Caption")
    _black_font(s.font, size=pt, bold=True)
    s.font.italic = False
    _paragraph_format(s, WD_ALIGN_PARAGRAPH.CENTER, line=1, before=6, after=3, keep_next=True)
    return s


def _code_style(doc):
    code = _style(doc, "Code")
    _black_font(code.font, name=MONO, size=10, bold=False)
    _paragraph_format(code, WD_ALIGN_PARAGRAPH.LEFT, line=1, before=0, after=0)
    cppr = code.element.get_or_add_pPr()
    if cppr.find(qn("w:shd")) is None:
        _insert(cppr, parse_xml(f'<w:shd {nsdecls("w")} w:val="clear" w:color="auto" w:fill="{CODE_FILL}"/>'), _AFTER_SHD)


def _page_numbers(doc, pt, skip_first):
    """Trường PAGE canh giữa ở chân trang; skip_first: không hiện số ở trang thứ nhất."""
    for s in doc.sections:
        s.different_first_page_header_footer = skip_first
        p = s.footer.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.first_line_indent = Cm(0)
        for kind, extra in (("begin", ""), (None, " PAGE "), ("end", "")):
            r = p.add_run()
            r.font.size = Pt(pt)
            if kind:
                r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{kind}"/>'))
            else:
                r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{extra}</w:instrText>'))


def text_width_cm(section):
    return Emu(section.page_width - section.left_margin - section.right_margin).cm


def _cm(text, pt, bold=False):
    """Bề rộng chữ in ra (cm), đo bằng font Times New Roman thật khi có PyMuPDF (xem check_docx.width_pt)."""
    from check_docx import width_pt
    return width_pt(text, pt, bold) / 72 * 2.54


PATH = __import__("re").compile(r"/?[^/\s]+(?:/[^/\s]*)+")


def _is_path(word):
    """Đường dẫn, địa chỉ ("/api/admin/exams", "docker/compose.yml"): có "/" và có chữ cái. Khoảng ngày "10/10–11/10",
    phép đếm "1501/1501", "p50/p95/p99" cũng có "/" nhưng không được ngắt giữa chừng."""
    import re
    return bool(PATH.fullmatch(word)) and bool(re.search(r"[A-Za-z]{2,}", word)) and not re.fullmatch(r"(?:p?\d+/)+p?\d+", word)


def _pieces(text):
    """Những khúc chữ Word không được ngắt: từng từ; đường dẫn dài ("/api/admin/exams") được phép xuống dòng sau "/"."""
    import re
    out = []
    for w in text.split():
        out += [x for x in re.split(r"(?<=/)(?=.)", w) if x] if _is_path(w) else [w]
    return out


def _hard(rows, pt, cols):
    """Bề rộng tối thiểu (cm) của từng cột: vừa khúc chữ dài nhất, cộng lề trong của ô. Hẹp hơn thì Word bẻ giữa từ
    ("p50/p95/p9" | "9", "MySql.EntityFrameworkCor" | "e"). Tiêu đề cột một, hai từ ("Máy chủ") nằm trọn một dòng."""
    head = lambda c: rows[0][c] if c < len(rows[0]) else ""
    return [max([_cm(w, pt, r == 0) for r, row in enumerate(rows) if c < len(row) for w in _pieces(row[c])] + [0.3]
                + ([_cm(head(c).strip(), pt, True)] if len(head(c).split()) <= 2 else [])) + 0.48
            for c in range(cols)]


def _respect(widths, hard):
    """Nới các cột hẹp hơn bề rộng tối thiểu, lấy phần dư của các cột khác (giữ tổng). Không đủ chỗ thì giữ nguyên."""
    lack = [max(h - w, 0) for w, h in zip(widths, hard)]
    spare = [max(w - h, 0) for w, h in zip(widths, hard)]
    if not sum(lack) or sum(spare) < sum(lack):
        return widths
    return [max(w, h) - s * sum(lack) / sum(spare) for w, h, s in zip(widths, hard, spare)]


def column_widths(rows, total_cm, pt):
    """Chia bề rộng theo nội dung: cột có chữ dài rộng hơn, không cột nào hẹp hơn chữ dài nhất của nó. Chỉ là điểm
    xuất phát: sau khi dựng vẫn chạy check_docx (F7) và xem PDF, rồi chỉnh tay cột hay chữ của ô còn lẻ một chữ."""
    pad = 0.38 + 0.1  # lề trong của ô Table Grid 0,19 cm mỗi bên, cộng chút dự phòng
    cols = max(len(r) for r in rows)
    def cells(c):
        return [(r[c] if c < len(r) else "", i == 0) for i, r in enumerate(rows)]

    # Ô ngắn (đến SHORT ký tự, như tiêu đề cột hay "Người ở trường") phải nằm trọn một dòng; ô dài thì ít nhất vừa chữ dài nhất.
    need = [max([_cm(w, pt, b) for t, b in cells(c) for w in t.split()] + [_cm(t, pt, b) for t, b in cells(c) if len(t) <= SHORT] + [0.3]) + pad
            for c in range(cols)]
    want = [min(max(_cm(t, pt, b) for t, b in cells(c)), 25) + pad for c in range(cols)]
    free = total_cm - sum(need)
    extra = [max(w - n, 0) for w, n in zip(want, need)]
    hard = _hard(rows, pt, cols)
    if free <= 0 and sum(hard) <= total_cm:  # không đủ chỗ cho mọi ô ngắn trên một dòng: bớt phần đó, không bớt dưới từ dài nhất
        soft = [n - h for n, h in zip(need, hard)]
        share = (total_cm - sum(hard)) / sum(soft) if sum(soft) else 0
        return [h + s * share for h, s in zip(hard, soft)]
    if free <= 0 or sum(extra) == 0:
        scale = total_cm / sum(need)
        return [n * scale for n in need]
    share = min(1, free / sum(extra))
    widths = [n + e * share for n, e in zip(need, extra)]
    rest = total_cm - sum(widths)
    return [w + rest * w / sum(widths) for w in widths]


SLACK_PT = 1.0


def _score(rows, widths, pt):
    """(số ô lẻ một chữ ở dòng cuối + tiêu đề cột ngắn bị tách dòng, tổng số dòng): càng nhỏ càng tốt."""
    from check_docx import lines
    bad = height = 0
    for r, row in enumerate(rows):
        tallest = 1
        for c, t in enumerate(row):
            # Chừa 1 pt: bề rộng vừa khít bị làm tròn sang twip khi ghi tệp, Word ngắt dòng theo số đã làm tròn.
            avail = (widths[c] - 0.38) / 2.54 * 72 - SLACK_PT
            n, last = lines(t, avail, pt, r == 0)
            # dòng sát mép có thể ngắt khác trong Word: thử cả hẹp hơn, rộng hơn một chút (như bộ dựng gốc của báo cáo)
            lone = len(t.split()) >= 3 and any(k >= 2 and l == 1 for k, l in
                                                (lines(t, avail * (1 + d), pt, r == 0) for d in (-0.02, 0, 0.01)))
            bad += lone or (r == 0 and n >= 2 and len(t.split()) <= 2)
            tallest = max(tallest, n)
        height += tallest
    return bad, height


def fit_widths(rows, widths, pt, step=0.1, rounds=400):
    """Chọn bề rộng cột (giữ tổng) cho ít ô lẻ một chữ nhất, rồi bảng thấp nhất. Bảng đến 3 cột: thử mọi cách chia theo
    bước 1 mm. Nhiều cột hơn: chuyển bề rộng giữa hai cột, bước 1 mm đến 2 cm, chừng nào còn tốt hơn. Cột không hẹp hơn
    chữ dài nhất của nó. Ô vẫn lẻ một chữ sau bước này thì sửa câu chữ của ô."""
    import math
    n = len(widths)
    need = _hard(rows, pt, n)
    rows = [list(r) + [""] * (n - len(r)) for r in rows]
    total = sum(widths)
    widths = _respect(list(widths), need)
    best = _score(rows, widths, pt)
    if 2 <= n <= 3:
        steps = int(total / step + 1e-9)
        lo = [math.ceil(h / step - 1e-9) for h in need]
        for a in range(lo[0], steps + 1):
            for b in (range(lo[1], steps - a + 1) if n == 3 else [None]):
                cand = [a * step, total - a * step] if n == 2 else [a * step, b * step, total - (a + b) * step]
                if all(c >= h for c, h in zip(cand, need)):
                    score = _score(rows, cand, pt)
                    if score < best:
                        best, widths = score, cand
        return widths
    for _ in range(rounds):
        found = None
        for d in (step, 3 * step, 6 * step, 10 * step, 20 * step):
            for i in range(n):
                for j in range(n):
                    if i == j or widths[j] - d < need[j]:
                        continue
                    cand = list(widths)
                    cand[i] += d
                    cand[j] -= d
                    score = _score(rows, cand, pt)
                    if score < best:
                        best, found = score, cand
        if found is None:
            break
        widths = found
    return widths


KEEP_PART = 1 / 3  # bảng cao tới chừng này phần khổ chữ không bị tách trang; giữ bảng cao hơn để lại trang trống lớn
NUMERIC = __import__("re").compile(r"^[\d.,%/:+-]{1,8}$")


CAPTION_PARTS = __import__("re").compile(r"^(Bảng|Hình)\s+(\d+|PL)\.(\d+)(.*)$", __import__("re").S)
PLACEHOLDER = __import__("re").compile(r"\{(cite|ref):([^{}]*)\}")
KEY = __import__("re").compile(r"[A-Za-z][A-Za-z0-9_]{0,35}")  # tên dấu trang của Word: chữ không dấu, số, _
# Chữ có định dạng: trích dẫn, tham chiếu, **đậm**, *nghiêng*; "\*" là dấu sao thường.
RICH = __import__("re").compile(r"(\{(?:cite|ref):[^{}]*\}|\*\*[^*]+\*\*|\*[^*]+\*)")


def _check_keys(text):
    """Kiểm mọi khóa trước khi tạo đoạn: bị từ chối thì tài liệu không đổi, sửa khóa rồi gọi lại."""
    bad = [m.group(0) for m in PLACEHOLDER.finditer(text) if not KEY.fullmatch(m.group(2).partition(",")[0].strip())]
    if bad:
        raise ValueError(f"Khóa {', '.join(bad)} không hợp lệ: chỉ chữ không dấu, số, _ (ví dụ nguyen_2020)")


def _display(text):
    """Chữ in ra của text, gần đúng, để đo bề rộng: trích dẫn thành "[00]" hay "[00, tr. 5]", tham chiếu thành "0.00"."""
    def one(m):
        key, _, loc = m.group(2).partition(",")
        return "0.00" if m.group(1) == "ref" else f"[00, {loc.strip()}]" if loc.strip() else "[00]"
    return PLACEHOLDER.sub(one, text).replace("\\*", "*").replace("**", "").replace("*", "")


def _rich(doc, p, text, bold=False, italic=False):
    """Thêm text vào đoạn p: *nghiêng*, **đậm**, {cite:khoa} ra "[1]", {cite:khoa, tr. 5} ra "[1, tr. 5]" (chỉ số là
    trường, phần chỉ trang không ngắt dòng), {ref:nhan} ra số "1.2" của bảng, hình có label=nhan. Trích dẫn, tham chiếu
    bấm được và đổi số khi Update Field. Dùng chung cho đoạn văn, ô bảng, chú thích, danh sách và tài liệu tham khảo."""
    for chunk in RICH.split(text.replace("\\*", "\x00")):
        if not chunk:
            continue
        if len(chunk) > 4 and chunk.startswith("**") and chunk.endswith("**"):
            _rich(doc, p, chunk[2:-2].replace("\x00", "\\*"), True, italic)
            continue
        if len(chunk) > 2 and chunk[0] == "*" and chunk[-1] == "*":
            _rich(doc, p, chunk[1:-1].replace("\x00", "\\*"), bold, True)
            continue
        m = PLACEHOLDER.fullmatch(chunk)
        if m:
            kind, body = m.groups()
            key, _, loc = body.partition(",")
            key, loc = key.strip(), loc.strip()
            if kind == "ref":
                runs = _field(p, f"REF HB_{key} \\h", _target_text(doc, "HB_" + key))
            elif loc:  # \* Arabic: chỉ số, vì \r lấy cả ngoặc của danh mục "[%1]"
                runs = [p.add_run("[")] + _field(p, f"REF TLTK_{key} \\r \\* Arabic \\h",
                                                 _target_text(doc, "TLTK_" + key).strip("[]"))
                runs.append(p.add_run(f", {loc}]".replace(" ", " ")))
            else:
                runs = _field(p, f"REF TLTK_{key} \\r \\h", _target_text(doc, "TLTK_" + key))
        else:
            runs = [p.add_run(chunk.replace("\x00", "*"))]
        for r in runs:
            if bold:
                r.bold = True
            if italic:
                r.italic = True
    return p


def _field(p, instr, result):
    """Trường Word: chữ result hiện tới lần Update Field đầu tiên, sau đó Word tính lại từ instr. Trả về các run."""
    runs = []
    for kind in ("begin", "instr", "separate", "result", "end"):
        r = p.add_run()
        if kind == "instr":
            r._r.append(parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {instr} </w:instrText>'))
        elif kind == "result":
            r.text = result
        else:
            r._r.append(parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="{kind}"/>'))
        runs.append(r)
    return runs


def _bookmark(doc, p, name, first, last):
    """Dấu trang bao các run từ first tới last: đích bấm tới của trích dẫn và tham chiếu chéo. first=None: dấu trang
    rỗng ngay sau last, để chữ gõ thêm ở đầu đoạn (chèn một mục lên trước) không bị kéo vào dấu trang."""
    ids = [int(b.get(qn("w:id"))) for b in doc.element.body.iter(qn("w:bookmarkStart"))]
    i = max(ids + [0]) + 1
    end = parse_xml(f'<w:bookmarkEnd {nsdecls("w")} w:id="{i}"/>')
    last._r.addnext(end)
    (first._r if first is not None else end).addprevious(parse_xml(f'<w:bookmarkStart {nsdecls("w")} w:id="{i}" w:name="{name}"/>'))


def _ref_results(doc, name):
    """(phần tử w:t giữ chữ hiện, mã trường) của các trường REF trỏ tới dấu trang name."""
    import re
    out = []
    for it in doc.element.body.iter(qn("w:instrText")):
        if re.match(rf"\s*REF\s+{name}\b", it.text or ""):
            r = it.getparent().getnext()
            while r is not None and r.find(qn("w:t")) is None:  # bỏ qua run separate
                r = r.getnext()
            if r is not None:
                out.append((r.find(qn("w:t")), it.text))
    return out


def _target_text(doc, name):
    """Chữ hiện của trích dẫn hay tham chiếu tới dấu trang name, nếu dấu trang đã có; chưa có thì "?"."""
    start = next((b for b in doc.element.body.iter(qn("w:bookmarkStart")) if b.get(qn("w:name")) == name), None)
    if start is None:
        return "?"
    if name.startswith("TLTK_"):  # mục thứ k của danh mục đánh số tự động
        refs = [b.get(qn("w:name")) for b in doc.element.body.iter(qn("w:bookmarkStart")) if b.get(qn("w:name")).startswith("TLTK_")]
        return f"[{refs.index(name) + 1}]"
    out, el = [], start.getnext()
    while el is not None and not (el.tag == qn("w:bookmarkEnd") and el.get(qn("w:id")) == start.get(qn("w:id"))):
        out += [t.text or "" for t in el.iter(qn("w:t"))]
        el = el.getnext()
    return "".join(out)


def _caption(doc, caption, style, label=None):
    """Chú thích "Bảng 1.1. Tên": số chương là trường STYLEREF, số thứ tự là trường SEQ đánh lại theo chương, nên chèn
    hay xóa một bảng rồi Update Field thì số tự đổi. label: tên để tham chiếu chéo bằng "Bảng {ref:label}" (ws.paragraph).
    Dấu trang chỉ bao phần số "1.1": chữ gõ thêm ở đầu đoạn chú thích không bị kéo vào chỗ tham chiếu."""
    p = doc.add_paragraph(style=style)
    m = CAPTION_PARTS.match(caption)
    if not m:
        p.add_run(caption)
        return p
    kind, chapter, n, rest = m.groups()
    p.add_run(kind + " ")
    _number(doc, p, kind, chapter, n, label)
    _check_keys(rest)
    _rich(doc, p, rest)
    return p


def _number(doc, p, kind, chapter, n, label=None):
    """Số "1.1" của chú thích hay công thức: STYLEREF cho số chương, SEQ kind cho số thứ tự. chapter=None: chỉ số thứ tự.
    label: đặt dấu trang quanh số, sửa chữ hiện của các tham chiếu đã viết trước đó."""
    if chapter == "PL":  # phụ lục: "Bảng PL.1"; PHỤ LỤC không phải Heading 1 có số nên chú thích đầu đặt lại số bằng \\r
        import re
        first = p.add_run("PL.")
        restarted = any(re.match(rf"\s*SEQ {kind} \\r", t.text or "") for t in doc.element.body.iter(qn("w:instrText")))
        # các chú thích sau chỉ tăng tiếp: chèn một bảng phụ lục rồi Update Field thì số sau tự đổi
        last = _field(p, f"SEQ {kind} \\* ARABIC" if restarted else f"SEQ {kind} \\r 1 \\* ARABIC", n)[-1]
    elif chapter is None:
        runs = _field(p, f"SEQ {kind} \\* ARABIC", n)
        first, last = runs[0], runs[-1]
    else:
        first = _field(p, "STYLEREF 1 \\s", chapter)[0]
        p.add_run(".")
        last = _field(p, f"SEQ {kind} \\* ARABIC \\s 1", n)[-1]
    if label:
        name = "HB_" + label
        _bookmark(doc, p, name, first, last)
        for t, _ in _ref_results(doc, name):
            t.text = f"{chapter}.{n}" if chapter else n


def paragraph(doc, text, style=None):
    """Đoạn văn có trích dẫn {cite:khoa} và tham chiếu {ref:nhan} bấm được: "Theo {cite:nguyen2014}, ... (Bảng {ref:kq})".
    Trích dẫn ra "[1]", trỏ tới mục của ws.references; tham chiếu ra số "1.2" của bảng, hình có label=, còn chữ "Bảng",
    "Hình" người viết gõ. Số do Word tính lại khi Update Field. Có chỉ trang: {cite:khoa, tr. 5}. *nghiêng*, **đậm**
    như Markdown; "\\*" là dấu sao thường. Cùng cách viết dùng được trong ô bảng, chú thích, danh sách, tài liệu."""
    _check_keys(text)
    return _rich(doc, doc.add_paragraph(style=style), text)


def toc(doc, after=None, levels="1-3"):
    """Trường mục lục chính lấy theo Heading 1–3 (và style có mức đề cương), có liên kết bấm được. after: đoạn để chèn
    ngay sau, ví dụ tiêu đề “MỤC LỤC” mẫu trường có sẵn mà chưa có trường; không có thì thêm ở cuối. Mục lục hiện ra khi
    cập nhật trường trong Word."""
    p = doc.add_paragraph()
    if after is not None:
        after._p.addnext(p._p)
    _field(p, f'TOC \\o "{levels}" \\h \\z \\u', "")
    return p


def caption_list(doc, kind, after=None):
    """Danh mục bảng (kind="Bảng") hay hình ("Hình"): trường TOC lấy các chú thích của ws.table, ws.picture, có liên kết
    bấm được, hiện ra khi cập nhật trường. after như ws.toc."""
    p = doc.add_paragraph()
    if after is not None:
        after._p.addnext(p._p)
    _field(p, f'TOC \\h \\z \\c "{kind}"', "")
    return p


def signature(doc, lines, left_cm=8, gap=3):
    """Khối ký ở nửa phải trang: mỗi phần tử của lines một dòng căn giữa trong khối, viết như ws.paragraph (*nghiêng*
    cho địa danh, ngày và lời dặn ký; **đậm** cho chức danh, họ tên). Phần tử "" là chỗ để ký: gap dòng trống."""
    out = []
    for k, line in enumerate(lines):
        for _ in range(gap if line == "" else 1):
            q = _rich(doc, doc.add_paragraph(), line)
            pf = q.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER
            pf.left_indent, pf.first_line_indent = Cm(left_cm), Cm(0)
            pf.space_before = Pt(12) if k == 0 else Pt(0)
            out.append(q)
    return out


def comment_page(doc, title, signer, lines, line_pt=None, blank=2):
    """Trang nhận xét của giảng viên: tiêu đề ngoài mục lục, blank dòng trống, lines dòng chấm (một tab có dấu chấm dẫn
    tới lề phải, không gõ dấu chấm), một dòng trống, rồi người ký in đậm và "(Ký và ghi rõ họ tên)" căn phải. Số dòng
    và line_pt (cao mỗi dòng, pt) lấy theo mẫu của trường; không truyền line_pt thì giãn dòng đơn."""
    from docx.enum.text import WD_TAB_ALIGNMENT, WD_TAB_LEADER
    doc.add_paragraph(title, style=TITLE_NOTOC)
    width = Emu(doc.sections[-1].page_width - doc.sections[-1].left_margin - doc.sections[-1].right_margin)
    def plain(q, align):
        pf = q.paragraph_format
        pf.alignment, pf.first_line_indent = align, Cm(0)
        pf.space_before = pf.space_after = Pt(0)
        pf.line_spacing = Pt(line_pt) if line_pt else 1.0
        return q
    for n in range(blank + lines + 1):
        q = plain(doc.add_paragraph(), WD_ALIGN_PARAGRAPH.LEFT)
        if blank <= n < blank + lines:
            q.paragraph_format.tab_stops.add_tab_stop(width, WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
            q.add_run("\t")
    plain(doc.add_paragraph(), WD_ALIGN_PARAGRAPH.RIGHT).add_run(signer).bold = True
    plain(doc.add_paragraph(), WD_ALIGN_PARAGRAPH.RIGHT).add_run("(Ký và ghi rõ họ tên)")


def references(doc, entries):
    """Danh mục tài liệu tham khảo đánh số tự động "[1]", "[2]", ... theo thứ tự của entries [(khoa, nội dung)]; nội dung
    viết như ws.paragraph (*nhan đề nghiêng*). Mỗi mục
    có dấu trang TLTK_khoa: trích dẫn {cite:khoa} bấm tới đó, và đổi số khi thêm, bớt, đổi thứ tự mục rồi Update Field.
    Sắp entries theo quy định của nơi nhận (IEEE: thứ tự trích lần đầu; có trường yêu cầu thứ tự từ điển)."""
    keys = [k for k, _ in entries]
    bad = [k for k in keys if not KEY.fullmatch(k)] + sorted({k for k in keys if keys.count(k) > 1})
    if bad:  # kiểm trước khi chèn: khóa trùng sinh hai dấu trang cùng tên, trích dẫn trỏ nhầm nguồn
        raise ValueError(f"Khóa tài liệu không hợp lệ hoặc trùng: {bad} (chỉ chữ không dấu, số, _; mỗi nguồn một khóa)")
    out = _list(doc, [text for _, text in entries], REFS_ID, [("decimal", "[%1]")], False, 0, hang=851)
    for k, ((key, _), p) in enumerate(zip(entries, out), 1):
        name = "TLTK_" + key
        # dấu trang ở cuối mục: gõ một mục mới ở đầu đoạn rồi Enter thì dấu trang ở đầu bị kéo sang mục mới (thử trên
        # Word, 22/12/2026); mục không vắt sang trang sau, để chỗ bấm tới nằm cùng trang với số [n]
        _bookmark(doc, p, name, None, p.runs[-1])
        p.paragraph_format.keep_together = True
        p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT  # căn đều kéo giãn chữ trước địa chỉ web dài
        for t, instr in _ref_results(doc, name):
            t.text = str(k) if "Arabic" in instr else f"[{k}]"
    return out


def _cell_text(text, width_cm, pt, bold):
    """Đường dẫn trong ô: gạch nối không ngắt (Word không tách "/exam-" | "papers"); khúc dài hơn ô thì cho xuống dòng
    sau "/" bằng dấu cách độ rộng 0, không sau "/" đầu."""
    import re
    room = width_cm - 0.38
    def one(m):
        w = m.group(0)
        if not _is_path(w.rstrip(",;.")) or PLACEHOLDER.search(w):  # "{id}" trong đường dẫn vẫn là đường dẫn
            return w
        w = w.replace("-", "\u2011")
        return w[0] + w[1:].replace("/", "/\u200b") if _cm(w, pt, bold) > room else w
    return re.sub(r"\S+", one, text)


def table(doc, rows, caption=None, widths_cm=None, pt=13, label=None, fit=False):
    """Bảng không màu (Table Grid), hàng đầu là tiêu đề: đậm, căn giữa, lặp khi sang trang. Ô viết như ws.paragraph:
    *nghiêng*, {cite:khoa}, {cite:khoa, tr. 5}, {ref:nhan}. widths_cm: bề rộng cột tác giả chọn (tổng lớn hơn khổ chữ
    thì thu theo tỷ lệ; cột hẹp hơn từ dài nhất được nới ra); fit=True để máy chỉnh tiếp cho bớt ô lẻ một chữ. Không
    truyền thì máy tự chia."""
    for r in rows:
        for v in r:
            _check_keys(v)
    shown = [[_display(v) for v in r] for r in rows]  # chữ in ra, để đo bề rộng
    total = text_width_cm(doc.sections[-1])
    cols = max(len(r) for r in rows)
    if widths_cm:
        widths = [w * min(1, total / sum(widths_cm)) for w in widths_cm]
        widths = _respect(fit_widths(shown, widths, pt) if fit else widths, _hard(shown, pt, cols))
    else:
        widths = fit_widths(shown, column_widths(shown, total, pt), pt)
    if caption:
        _caption(doc, caption, TABLE_CAPTION, label)
    t = doc.add_table(rows=len(rows), cols=cols)
    t.style = doc.styles["Table Grid"]
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = False  # python-docx ghi w:tblLayout fixed đúng chỗ: độ rộng cột được giữ
    numeric = [all(NUMERIC.match(r[c]) for r in shown[1:] if c < len(r) and r[c]) for c in range(len(widths))]
    for r, values in enumerate(rows):
        row = t.rows[r]
        if r == 0:
            row._tr.get_or_add_trPr().append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
        for c, cell in enumerate(row.cells):
            cell.width = Cm(widths[c])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            p = cell.paragraphs[0]
            _rich(doc, p, _cell_text(values[c], widths[c], pt, r == 0) if c < len(values) else "", bold=r == 0)
            pf = p.paragraph_format
            pf.alignment = WD_ALIGN_PARAGRAPH.CENTER if r == 0 or numeric[c] else WD_ALIGN_PARAGRAPH.LEFT
            pf.line_spacing, pf.space_before, pf.space_after = 1.0, Pt(3), Pt(3)
            pf.first_line_indent = Cm(0)
    for c, w in enumerate(widths):
        t.columns[c].width = Cm(w)
    page = doc.sections[-1]
    room = (page.page_height - page.top_margin - page.bottom_margin) / 12700
    filled = [r + [""] * (cols - len(r)) for r in shown]
    whole = _score(filled, widths, pt)[1] * pt * 1.15 + 6 * len(rows) <= room * KEEP_PART  # 6 pt: khoảng trên, dưới mỗi ô
    for r, row in enumerate(t.rows):
        row._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))  # một hàng không vắt sang hai trang
        # bảng thấp nằm trọn một trang; bảng cao được tách, nhưng hàng đầu đi cùng tiêu đề, hàng cuối không đứng một mình
        if r < len(rows) - 1 and (whole or r in (0, len(rows) - 2)):
            for cell in row.cells:
                for para in cell.paragraphs:
                    para.paragraph_format.keep_with_next = True
    # Đoạn đệm cao đúng 6 pt: Word không có khoảng cách sau bảng, đoạn kế tiếp sẽ dính sát đường viền dưới.
    spacer = doc.add_paragraph()
    spacer.paragraph_format.line_spacing_rule, spacer.paragraph_format.line_spacing = WD_LINE_SPACING.EXACTLY, Pt(6)
    spacer.paragraph_format.space_before = spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.first_line_indent = Cm(0)
    return t


def code(doc, lines):
    """Khối mã: font đơn cách trên nền xám nhạt, ngoại lệ duy nhất của quy tắc không tô nền."""
    for line in lines:
        doc.add_paragraph(line, style="Code")


MIN_TEXT_PT = 8  # chữ trong hình in ra nhỏ hơn chừng này thì khó đọc


def picture(doc, path, caption, text_px=None, dpi_scale=1, label=None, width_cm=None):
    """Ảnh trên trang dọc, rộng tối đa bằng khổ chữ, ảnh và chú thích gọn trong một trang. Không bao giờ quay trang.

    text_px: cỡ chữ nhỏ nhất trong sơ đồ (px của công cụ vẽ, draw.io mặc định 12); dpi_scale: hệ số khi xuất ảnh
    (draw.io -s 2 thì 2). Có hai số này thì in cảnh báo khi chữ in ra nhỏ hơn MIN_TEXT_PT: khi đó vẽ lại sơ đồ theo
    chiều dọc hoặc tách thành nhiều hình, đừng thu nhỏ hay quay ngang. width_cm: bề rộng tác giả chọn (ảnh chụp màn
    hình nhỏ), vẫn không vượt khổ chữ hay chiều cao trang."""
    img = Image.from_file(path)
    ratio = img.px_width / img.px_height
    section = doc.sections[-1]
    usable_w = section.page_width - section.left_margin - section.right_margin
    usable_h = section.page_height - section.top_margin - section.bottom_margin - Cm(2.5)  # chỗ cho chú thích
    native_w = Emu(int(img.px_width / 96 * 914400))  # không phóng quá cỡ gốc ở 96 dpi
    w = min(usable_w, Cm(width_cm) if width_cm else native_w, Emu(int(usable_h * ratio)))
    if text_px:
        printed = text_px * 0.75 * (Emu(w).inches * 96) / (img.px_width / dpi_scale)
        if printed < MIN_TEXT_PT:
            import sys
            msg = f"Cảnh báo: chữ trong {path} in ra chỉ {printed:.1f} pt (< {MIN_TEXT_PT} pt): vẽ lại theo chiều dọc hoặc tách hình"
            try:
                print(msg, file=sys.stderr)
            except UnicodeEncodeError:  # cửa sổ lệnh cp1252 của Windows
                print(msg.encode("ascii", "backslashreplace").decode(), file=sys.stderr)
    p = doc.add_paragraph()
    p.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.line_spacing = 1.0
    p.paragraph_format.first_line_indent = 0
    p.add_run().add_picture(path, width=w)
    _caption(doc, caption, "Caption", label)
    return p


# Công thức: dựng bằng đối tượng công thức của Word (OMML). Mỗi hàm dưới đây ra đúng một cấu trúc, tham số là chuỗi, phần tử
# do các hàm này trả về, hoặc list trộn cả hai; không có bộ đọc LaTeX. Cấu trúc khác (tổng, tích phân) thì truyền thẳng
# phần tử OMML dựng bằng parse_xml.
RELATION = __import__("re").compile(r"[=≈≠≤≥<>]")


def _parts(parts):
    return list(parts) if isinstance(parts, (list, tuple)) else [parts]


def _omml(tag, *slots):
    """Phần tử m:tag; slots: [(tên phần con, nội dung)]. Nội dung được chép lại nên một phần dùng được nhiều lần."""
    import copy
    import re
    el = parse_xml(f'<m:{tag} {nsdecls("m", "w")}/>')
    for name, content in slots:
        slot = el if name is None else el.makeelement(qn(f"m:{name}"), {})
        for part in _parts(content):
            if not isinstance(part, str):
                slot.append(copy.deepcopy(part))
                continue
            if re.search(r"\\[A-Za-z]|\^", part):
                raise ValueError(f"{part!r}: không nhận LaTeX; dùng ws.frac, ws.sub, ws.sup, ws.root")
            run = parse_xml(f'<m:r {nsdecls("m")}><m:t xml:space="preserve"/></m:r>')
            # dấu trừ toán học; bỏ dấu cách quanh phép tính vì Word tự chừa khoảng, để cả hai thì công thức quá thưa
            part = re.sub(r"\s*([=≈≠≤≥<>+\u2212×·÷*/(),&])\s*", r"\1", part.replace("-", "\u2212"))
            run[0].text = re.sub(r"^(&[+\u2212×·÷])", r"\1 ", part)  # dấu mở đầu dòng tiếp theo: Word không tự chừa khoảng
            slot.append(run)
        if name is not None:
            el.append(slot)
    return el


def frac(num, den):
    """Phân số: frac(["a + b"], "c") là (a + b)/c."""
    return _omml("f", ("num", num), ("den", den))


def sub(base, index):
    """Chỉ số dưới: sub("s", "1"). Chỉ dùng khi chữ số thật sự là chỉ số; SHA256, A2, x1 trong mã giữ nguyên là chữ."""
    return _omml("sSub", ("e", base), ("sub", index))


def sup(base, exponent):
    return _omml("sSup", ("e", base), ("sup", exponent))


def root(content, degree=None):
    el = _omml("rad", ("deg", degree or []), ("e", content))
    if degree is None:
        el.insert(0, parse_xml(f'<m:radPr {nsdecls("m")}><m:degHide m:val="1"/></m:radPr>'))
    return el


def paren(content):
    """Ngoặc tròn cao theo nội dung (quanh phân số). Ngoặc quanh biểu thức một dòng thì viết thẳng trong chuỗi."""
    return _omml("d", ("e", content))


def words(text):
    """Chữ thường trong công thức: tên đại lượng ("Số ngày trễ"), đơn vị, hàm. Đứng thẳng, font chữ của bài, giữ gạch nối."""
    run = parse_xml(f'<m:r {nsdecls("m", "w")}><m:rPr><m:nor/></m:rPr><w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}" '
                    f'w:cs="{FONT}"/></w:rPr><m:t xml:space="preserve"/></m:r>')
    run[-1].text = text
    return run


def math(p, *parts):
    """Thêm công thức trong dòng vào cuối đoạn p: p = ws.paragraph(doc, "Với "); ws.math(p, ws.sub("r", "1"), " < 5");
    p.add_run(" thì ...")."""
    p._p.append(_omml("oMath", (None, parts)))
    return p


def _aligned(line):
    """Dòng của công thức nhiều dòng: đặt mốc thẳng hàng "&" trước dấu quan hệ đầu tiên, không có thì ở đầu dòng."""
    out, line = [], _parts(line)
    if any("&" in part for part in line if isinstance(part, str)):
        raise ValueError("Công thức nhiều dòng không nhận '&' trong chữ: Word dùng nó làm mốc thẳng hàng")
    for k, part in enumerate(line):
        m = RELATION.search(part) if isinstance(part, str) else None
        if m:
            return out + [part[:m.start()] + "&" + part[m.start():]] + line[k + 1:]
        out.append(part)
    return ["&" + line[0]] + line[1:] if isinstance(line[0], str) else ["&"] + line


def equation(doc, *lines, number=None, label=None, box=False, align="center", after=None):
    """Công thức trên dòng riêng, căn giữa khổ chữ, không thụt, không khung, không số.

        ws.equation(doc, ["s = ", ws.sub("s", "1"), " + ", ws.frac(["a - b"], "c")])

    Mỗi tham số trong lines là một dòng của cùng một công thức: công thức dài thì tự chia ở dấu phép tính, dòng sau mở đầu
    bằng dấu đó; các dòng thẳng nhau ở dấu "=". number="2.1" (hoặc "3" khi tài liệu không đánh theo chương): số trong
    ngoặc ở lề phải, là trường của Word; nhắc tới bằng "công thức ({ref:label})". box=True, align="left" chỉ dùng khi nơi
    nhận hay người dùng yêu cầu. after: câu dẫn trong thân bài để chèn ngay sau, khi thêm vào giữa tài liệu; không có thì
    thêm ở cuối. Đừng dựng ở cuối rồi dời đi: đoạn cuối tài liệu đã bị coi là câu dẫn. Ngoài câu dẫn (giữ cùng trang với công
    thức), không đoạn nào khác bị sửa. Trả về đoạn chứa công thức."""
    import re
    m = re.fullmatch(r"(?:(\d+|PL)\.)?(\d+)", number) if number else None
    if number and not m:
        raise ValueError(f"Số công thức {number!r}: viết như '2.1', 'PL.1' hoặc '3'")
    if label:
        _check_keys(f"{{ref:{label}}}")
    if len(lines) == 1:
        body = _parts(lines[0])
    else:
        rows = _omml("eqArr", *[("e", _aligned(line)) for line in lines])
        tall = rows.find(".//" + qn("m:f")) is not None or rows.find(".//" + qn("m:rad")) is not None
        # dòng cách dòng 1,5; có phân số, căn thì 2, nếu không tử số chạm dòng trên (xem trên Word 16)
        rows.insert(0, parse_xml(f'<m:eqArrPr {nsdecls("m")}><m:rSpRule m:val="{2 if tall else 1}"/></m:eqArrPr>'))
        body = [rows]
    omath = _omml("oMath", (None, [_omml("borderBox", ("e", body))] if box else body))
    para = parse_xml(f'<m:oMathPara {nsdecls("m")}><m:oMathParaPr><m:jc m:val="{align}"/></m:oMathParaPr></m:oMathPara>')
    para.append(omath)
    lead = after._p if after is not None else next((e for e in reversed(doc.element.body) if e.tag != qn("w:sectPr")), None)
    while after is not None and lead.getparent() is not doc.element.body:
        lead = lead.getparent()  # đoạn trong ô bảng, như công thức có số: chèn sau cả bảng
    if lead is not None and lead.tag == qn("w:p") and (lead.find(".//" + qn("m:oMath")) is None or any(t.text for t in lead.iter(qn("w:t")))):
        lead.get_or_add_pPr().get_or_add_keepNext()  # câu dẫn không ở lại cuối trang trước; công thức đứng trước thì không phải câu dẫn
    if m:
        # Bảng không viền: cột trống bên trái rộng bằng cột số nên công thức vẫn ở giữa khổ chữ. Đã thử cách số trong mảng
        # công thức "#(2.1)" của Word: lưu lại thì mã trường thành chữ m:t, công cụ khác không đọc được số tự động nữa.
        section = -1 if after is None else int(lead.xpath("count(preceding::w:pPr/w:sectPr | w:pPr/w:sectPr)"))  # phần chứa công thức
        total, side = text_width_cm(doc.sections[section]), 1.75
        widths = ([side] if align == "center" else []) + [total - side * (2 if align == "center" else 1), side]
        t = doc.add_table(rows=1, cols=len(widths))
        t.autofit = False
        t._tbl.tblPr.append(parse_xml(f'<w:tblBorders {nsdecls("w")}>' + "".join(
            f'<w:{b} w:val="nil"/>' for b in ("top", "left", "bottom", "right", "insideH", "insideV")) + '</w:tblBorders>'))
        layout = t._tbl.tblPr.find(qn("w:tblLayout"))
        if layout is not None:
            t._tbl.tblPr.append(layout)  # thứ tự của đặc tả: tblBorders, tblLayout, tblCellMar, tblLook
        t._tbl.tblPr.append(parse_xml(f'<w:tblCellMar {nsdecls("w")}><w:left w:w="0" w:type="dxa"/><w:right w:w="0" '
                                      f'w:type="dxa"/></w:tblCellMar>'))
        look = t._tbl.tblPr.find(qn("w:tblLook"))
        if look is not None:
            t._tbl.tblPr.append(look)
        t.rows[0]._tr.get_or_add_trPr().append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        for c, w in enumerate(widths):
            t.columns[c].width = t.rows[0].cells[c].width = Cm(w)
            t.rows[0].cells[c].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        paragraphs = [c.paragraphs[0] for c in t.rows[0].cells]
        p, num = paragraphs[-2:]
        num.add_run("(")
        _number(doc, num, "Công_thức", *m.groups(), label)
        num.add_run(")")
    else:
        p = num = doc.add_paragraph()
        paragraphs = [p]
    for q in paragraphs:
        f = q.paragraph_format
        f.first_line_indent = f.left_indent = f.right_indent = 0
        f.keep_together = True  # không giữ với đoạn sau: nhiều công thức liên tiếp sẽ dồn cả chuỗi sang trang mới
        q.alignment = WD_ALIGN_PARAGRAPH.CENTER if align == "center" else WD_ALIGN_PARAGRAPH.LEFT
        if isinstance(_inherited(q.style, "line_spacing"), int):  # mẫu giãn dòng cố định (pt): che mất phân số
            f.line_spacing = 1.0
    if m:
        num.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    p._p.append(para)
    if after is not None:
        lead.addnext(t._tbl if m else p._p)
    return p


BULLET_ID = 9018
STEPS_ID = 9019
REFS_ID = 9020


def _flat(items, depth=0):
    """[(cấp, chữ)]: phần tử là list hay tuple là các ý con của ý đứng ngay trước nó. Không có ý cha thì báo lỗi, không
    đoán: lùi cấp âm thầm làm hai bước đầu “1. 2.” thành “a) b)”."""
    out, parent = [], False
    for item in items:
        nested = isinstance(item, (list, tuple))
        if nested and not parent:
            raise ValueError(f"Danh sách con {str(item)[:80]} không có ý cha đứng ngay trước. Viết ý cha là chữ, rồi tới list các ý con; "
                             'không bọc ý cha và ý con vào chung một list: ["Bước một", ["ý con"], "Bước hai"]')
        out += _flat(item, depth + 1) if nested else [(depth, item)]
        parent = not nested
    return out


def _abstract(numbering, wanted_id, levels):
    """abstractNumId của định nghĩa danh sách có đúng các mức levels [(kiểu số, chữ, thụt trái, thụt treo)]: dùng lại cái
    đã có, chưa có thì tạo. Hai danh sách khác ký hiệu hay khác thụt là hai định nghĩa."""
    root = lambda a: int(a.get(qn("w:abstractNumId")))
    val = lambda lvl, tag: lvl.find(qn(tag)).get(qn("w:val"))
    ids = []
    for a in numbering.findall(qn("w:abstractNum")):
        ids.append(root(a))
        if root(a) >= BULLET_ID and [
                (val(l, "w:numFmt"), val(l, "w:lvlText"), int(l.find(".//" + qn("w:ind")).get(qn("w:left"))),
                 int(l.find(".//" + qn("w:ind")).get(qn("w:hanging")))) for l in a.findall(qn("w:lvl"))
                if l.find(".//" + qn("w:ind")) is not None and l.find(".//" + qn("w:ind")).get(qn("w:hanging"))] == levels:
            return root(a)
    new_id = wanted_id if wanted_id not in ids else max(ids + [REFS_ID]) + 1
    abstract = parse_xml(
        f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{new_id}">'
        f'<w:multiLevelType w:val="{"singleLevel" if len(levels) == 1 else "multilevel"}"/>' + "".join(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="{fmt}"/><w:lvlText w:val="{text}"/>'
            f'<w:lvlJc w:val="left"/><w:pPr><w:ind w:left="{left}" w:hanging="{hang}"/></w:pPr>'
            f'<w:rPr><w:rFonts w:ascii="{FONT}" w:hAnsi="{FONT}"/></w:rPr></w:lvl>'
            for i, (fmt, text, left, hang) in enumerate(levels)) + '</w:abstractNum>')
    first_num = numbering.find(qn("w:num"))
    if first_num is not None:
        first_num.addprevious(abstract)  # mọi abstractNum phải đứng trước các num
    else:
        numbering.append(abstract)
    return new_id


def _list(doc, items, abstract_id, markers, restart, dash, hang=357):
    """Danh sách của Word (numbering), không gõ tay ký tự đầu dòng. markers: [(kiểu số, chữ)] từng cấp, cấp sâu hơn dùng
    lại cặp cuối. Ký hiệu cấp đầu ở dash (twip), ký hiệu cấp dưới ở chỗ chữ của cấp trên. Chữ cách ký hiệu hang; danh
    sách đánh số từ 10 ý trở lên cộng thêm bề rộng của từng chữ số, để khoảng hở sau số không hẹp lại. Thụt đặt cả trên
    từng đoạn để không phụ thuộc thứ tự ưu tiên giữa style và numbering."""
    flat = _flat(items)  # kiểm hết trước khi đụng tới tài liệu: bị từ chối thì tài liệu không đổi
    for _, item in flat:
        _check_keys(item)
    numbering = doc.part.numbering_part.element
    size = doc.styles["Normal"].font.size
    digit = round((size.pt if size else 12) * 10)  # chữ số Times New Roman rộng 0,5 em
    levels, left, count, longest = [], dash, {}, {}
    for depth, _ in flat:
        count = {k: v for k, v in count.items() if k <= depth}  # sang ý cấp trên thì cấp dưới đánh lại từ đầu
        count[depth] = count.get(depth, 0) + 1
        longest[depth] = max(longest.get(depth, 0), count[depth])
    for depth in range(max(longest, default=0) + 1):
        fmt, text = markers[min(depth, len(markers) - 1)]
        text = text.replace("%1", f"%{depth + 1}")
        wide = hang + (len(str(longest.get(depth, 1))) - 1) * digit if fmt == "decimal" and hang == 357 else hang
        left += wide
        levels.append((fmt, text, left, wide))
    abstract_id = _abstract(numbering, abstract_id, levels)
    nums = numbering.findall(qn("w:num"))
    num_id = None if restart else next(  # không đánh lại: dùng tiếp num đã trỏ tới định nghĩa này
        (int(n.get(qn("w:numId"))) for n in nums if n.find(qn("w:abstractNumId")).get(qn("w:val")) == str(abstract_id)
         and n.find(qn("w:lvlOverride")) is None), None)
    if num_id is None:
        num_id = max([int(n.get(qn("w:numId"))) for n in nums] + [REFS_ID]) + 1
        override = '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' if restart else ""
        numbering.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{num_id}"><w:abstractNumId w:val="{abstract_id}"/>{override}</w:num>'))
    out = []
    for depth, item in flat:
        p = _rich(doc, doc.add_paragraph(), item)
        numpr = p._p.get_or_add_pPr().get_or_add_numPr()
        numpr.get_or_add_ilvl().val = depth
        numpr.get_or_add_numId().val = num_id
        _, _, left, wide = levels[depth]
        p.paragraph_format.left_indent = Emu(left * 635)
        p.paragraph_format.first_line_indent = Emu(-wide * 635)
        out.append(p)
    return out


def _dash(doc, level):
    """Chỗ đặt ký hiệu của cấp đầu (twip): chỗ chữ của tiêu đề cấp level, không có level thì chỗ chữ đầu đoạn thân bài."""
    if level:
        return _heading_text_left(doc, level)
    normal = doc.styles["Normal"]
    return max(0, round(sum(_inherited(normal, a) or 0 for a in ("left_indent", "first_line_indent")) / 635))


def _heading_text_left(doc, level):
    """Vị trí (twip) chữ của tiêu đề cấp level: thụt trái của style, không có thì của mức đánh số gắn với style (mẫu)."""
    style = doc.styles[f"Heading {level}"]
    left = _inherited(style, "left_indent")
    if left is None:
        left = (_numbering_ind(doc, style) or (Emu(0), None))[0]
    return round(left / 635)


def bullets(doc, items, char="-", level=None):
    """Gạch đầu dòng ngắn "-" (hoặc "•"), không dùng "–", "—": gạch dài trông dài hơn hẳn gạch đầu dòng thường.
    level=2 hoặc 3: danh sách nằm dưới mục, tiểu mục đó; gạch đặt ở chỗ chữ của tiêu đề cấp đó, dòng sau thẳng chữ đầu
    của ý. Không có level thì gạch thẳng thụt đầu dòng của đoạn văn. Ý con: đặt một list ngay sau ý cha,
    ["Ý cha", ["ý con", "ý con"]]; cấp hai đổi sang ký hiệu còn lại."""
    other = "•" if char == "-" else "-"
    return _list(doc, items, BULLET_ID, [("bullet", char), ("bullet", other), ("bullet", char)], False, _dash(doc, level))


def steps(doc, items, level=None):
    """Danh sách đánh số 1., 2., ... cho các bước (cài đặt, chạy thử, kịch bản kiểm thử). Mỗi lần gọi đánh lại từ 1.
    level và ý con như bullets; cấp hai là a), b), cấp ba là "-"."""
    return _list(doc, items, STEPS_ID, [("decimal", "%1."), ("lowerLetter", "%1)"), ("bullet", "-")], True, _dash(doc, level))


def metadata(doc, author, title=""):
    """Thuộc tính tệp (File > Info): python-docx mặc định ghi tác giả "python-docx" và chú thích "generated by
    python-docx", ai mở Properties cũng thấy tệp do máy sinh ra."""
    import datetime
    cp = doc.core_properties
    cp.author = cp.last_modified_by = author
    cp.title = title
    cp.comments = cp.subject = cp.keywords = cp.category = ""
    now = datetime.datetime.now(datetime.timezone.utc).replace(tzinfo=None, microsecond=0)
    if not cp.created or cp.created.year < 2020:
        cp.created = now
    cp.modified = now
    cp.revision = max(cp.revision or 1, 1)


def smart_quotes(text):
    """Ngoặc kép thẳng thành ngoặc cong như Word tự đổi khi gõ (AutoFormat). Dùng cho chữ đưa vào .docx, không cho mã."""
    import re
    text = re.sub(r'(^|[\s(\[{“‘—–-])"', r"\1“", text)
    text = text.replace('"', "”")
    text = re.sub(r"(^|[\s(\[{“])'", r"\1‘", text)
    return text.replace("'", "’")
