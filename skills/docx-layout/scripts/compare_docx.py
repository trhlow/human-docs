"""So hai tệp Word, chỉ đọc. Bản chính luôn đứng trước (mã thoát: 0 MATCH, 1 DIFFERENT, 2 UNKNOWN):
    python compare_docx.py --dung-thu ban-chinh.docx ban-dung-thu.docx   (bản dựng từ script của dự án)
    python compare_docx.py --da-sua ban-chinh.docx ban-da-sua.docx       (bản sao của bản chính sau khi sửa)

So chữ từng đoạn và từng ô bảng, font, cỡ, màu, đậm, nghiêng, định dạng đoạn, khổ giấy, lề, section, đầu trang, chân trang,
ảnh và kích thước ảnh. Định dạng là giá trị sau khi kế thừa từ style, nên đổi style mà không đụng tới đoạn vẫn bị thấy.
MATCH chỉ có nghĩa là khớp trong phạm vi đã so. Số trang, chỗ xuống dòng và số thứ tự Word tự đánh phải mở Word mới thấy.
Dấu trang chỉ so khi có tham chiếu hay liên kết trỏ tới nó: đích phải nằm ở cùng một đoạn; dấu trang mục lục thì không so.
Không so: ngôn ngữ soát chính tả, định dạng cho chữ phức hợp (Ả Rập, Do Thái), style không được dùng.
"""
import difflib
import hashlib
import io
import os
import re
import sys

import docx
from lxml import etree

from check_docx import W, style_chain, style_name

R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
WP = "{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
TEXT, TABLE, CHAR, PARA, PAGE, HEAD, PIC, FILE = COMPONENTS = (
    "Nội dung đoạn", "Bảng", "Định dạng chữ", "Định dạng đoạn", "Khổ giấy, lề, section", "Đầu trang, chân trang", "Hình", "Thuộc tính tệp")
OTHER = "Phần khác"
OBJ = "\ufffc"  # chỗ của ảnh, trường, công thức trong chuỗi chữ
TOGGLES = {"b", "i", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss", "imprint", "vanish"}
SKIP_PROPS = {"lang", "noProof", "bCs", "iCs", "szCs", "rtl", "cs", "rStyle", "pStyle", "rPr", "sectPr", "numPr", "rPrChange",
              "pPrChange", "sectPrChange", "tblPrChange", "trPrChange", "tcPrChange", "ins", "del", "cnfStyle", "headerReference",
              "footerReference", "printerSettings", "divId"}
SILENT = {"pPr", "rPr", "proofErr", "bookmarkStart", "bookmarkEnd", "permStart", "permEnd", "lastRenderedPageBreak", "fldChar",
          "separator", "continuationSeparator", "footnoteRef", "endnoteRef", "sdtPr", "sdtEndPr", "tblPr", "tblGrid", "trPr", "tcPr",
          "tblPrEx", "smartTagPr", "customXmlPr", "sectPr"}
SETTINGS_NOISE = {"rsids", "zoom", "proofState", "docId", "themeFontLang", "activeWritingStyle", "decimalSymbol", "listSeparator",
                  "shapeDefaults", "hdrShapeDefaults", "attachedTemplate", "defaultTabStop"}
NAMES = {"rFonts.ascii": "font", "rFonts.hAnsi": "font (chữ có dấu)", "rFonts.eastAsia": "font Đông Á", "sz": "cỡ chữ", "color": "màu chữ",
         "b": "in đậm", "i": "in nghiêng", "u": "gạch chân", "highlight": "tô nền chữ", "shd": "nền", "jc": "căn lề đoạn",
         "spacing.before": "cách trên", "spacing.after": "cách dưới", "spacing.line": "giãn dòng", "ind.left": "thụt trái",
         "ind.right": "thụt phải", "ind.firstLine": "thụt đầu dòng", "ind.hanging": "treo đầu dòng", "pageBreakBefore": "sang trang mới trước đoạn",
         "pgMar.top": "lề trên", "pgMar.bottom": "lề dưới", "pgMar.left": "lề trái", "pgMar.right": "lề phải", "pgSz.w": "rộng giấy",
         "pgSz.h": "cao giấy", "pgSz.orient": "chiều giấy", "titlePg": "trang đầu riêng"}
CM = {"ind.left", "ind.right", "ind.firstLine", "ind.hanging"}


def local(el):
    return etree.QName(el).localname if isinstance(el.tag, str) else ""


def flat(el, drop=()):
    """XML rút gọn để so nguyên khối: bỏ mã phiên lưu của Word."""
    if not isinstance(el.tag, str) or local(el) in drop:
        return ""
    att = sorted((etree.QName(k).localname, v) for k, v in el.attrib.items())
    att = [f"{k}={v}" for k, v in att if not k.startswith("rsid") and k not in ("paraId", "textId", "nsid", "tplc", "editId", "anchorId", "embed")]
    return f"{local(el)}({','.join(att)}){(el.text or '').strip()}[{''.join(flat(c, drop) for c in el)}]"


def on(value):
    return "0" if value in ("0", "false", "off") else "1"


def over(dst, src):
    """Lớp định dạng gần hơn thắng. Thụt đầu dòng và treo đầu dòng loại trừ nhau."""
    if {"ind.firstLine", "ind.hanging"} & src.keys():
        dst.pop("ind.firstLine", None)
        dst.pop("ind.hanging", None)
    dst.update(src)
    return dst


def clean(d):
    """Bỏ giá trị mặc định ghi thừa, để “cách trên 0” bằng với không ghi."""
    zero = {k for k, v in d.items() if v in ("0", "none", "nil", "auto", "clear") and k != "widowControl"}
    return {k: v for k, v in d.items() if k not in zero and (k, v) not in (("jc", "left"), ("widowControl", "1"))}


class Side:
    """Một tệp: bytes đọc một lần, nên mã băm và nội dung so là của cùng một bản."""

    def __init__(self, path):
        data = open(path, "rb").read()
        self.sha = hashlib.sha256(data).hexdigest()
        self.doc = docx.Document(io.BytesIO(data))
        self.part = self.doc.part
        self.unknown = set()
        self.parts = {str(p.partname): p for p in self.part.package.iter_parts()}
        styles = self.doc.styles.element
        self.default = {s.get(f"{W}type"): s.get(f"{W}styleId") for s in styles.findall(f"{W}style") if on(s.get(f"{W}default", "0")) == "1"}
        self.theme = {}
        for name, p in self.parts.items():
            if "/theme/" in name and name.endswith(".xml"):
                t = etree.fromstring(p.blob)
                for kind in ("major", "minor"):
                    for script, tag in (("Latin", "latin"), ("EastAsia", "ea"), ("Bidi", "cs")):
                        f = t.find(f".//{A}{kind}Font/{A}{tag}")
                        self.theme[kind + script] = f.get("typeface") if f is not None else ""
        self.numbering = root(self.parts["/word/numbering.xml"]) if "/word/numbering.xml" in self.parts else None
        base = styles.find(f"{W}docDefaults")
        find = lambda path: base.find(path) if base is not None else None
        self.base_r = self.props(find(f"{W}rPrDefault/{W}rPr"))
        self.base_p = self.props(find(f"{W}pPrDefault/{W}pPr"))
        self.cache = {}

    def props(self, el):
        out = {}
        for c in el if el is not None else ():
            n = local(c)
            if n.endswith("Change") or n in ("ins", "del"):
                self.unknown.add((OTHER, "thay đổi được theo dõi (Track Changes)"))
            if n == "numPr":
                for k in ("numId", "ilvl"):
                    x = c.find(W + k)
                    if x is not None:
                        out["numPr." + k] = x.get(f"{W}val")
            if not n or n in SKIP_PROPS:
                continue
            a = {etree.QName(k).localname: v for k, v in c.attrib.items() if "rsid" not in k}
            if n == "rFonts":
                for k in ("ascii", "hAnsi", "eastAsia"):
                    th = a.get(k + "Theme")
                    if th:
                        out["rFonts." + k] = self.theme.get(th.replace("HAnsi", "Latin").replace("Ascii", "Latin"), th)
                    elif k in a:
                        out["rFonts." + k] = a[k]
            elif len(c):
                out[n] = flat(c)
            elif n in ("spacing", "ind", "pgMar", "pgSz", "pgNumType", "cols") and "val" not in a:
                a = {{"start": "left", "end": "right"}.get(k, k): v for k, v in a.items()}
                out.update({f"{n}.{k}": v for k, v in a.items()})
            elif n in TOGGLES or not a or a.get("val") in ("true", "false", "on", "off"):
                out[n] = on(a.get("val"))
            else:
                out[n] = a["val"] if set(a) == {"val"} else flat(c)
        return out

    def chain(self, sid, kind):
        out = {}
        for st in reversed(style_chain(self.doc, sid or "")):
            over(out, self.props(st.find(W + kind)))
        return out

    def sid(self, p):
        s = p.find(f"{W}pPr/{W}pStyle")
        return s.get(f"{W}val") if s is not None else self.default.get("paragraph", "")

    def char(self, p, rpr):
        """Định dạng chữ sau kế thừa: mặc định, style đoạn, style chữ, rồi đặt trực tiếp."""
        rs = rpr.find(f"{W}rStyle") if rpr is not None else None
        key = self.sid(p), rs.get(f"{W}val") if rs is not None else ""
        if key not in self.cache:
            para, run = self.chain(key[0], "rPr"), self.chain(key[1], "rPr")
            d = over(over(dict(self.base_r), para), run)
            for t in TOGGLES:  # hai style cùng in đậm thì Word tắt đậm
                d[t] = "1" if (para.get(t) == "1") != (run.get(t) == "1") or self.base_r.get(t) == "1" else "0"
            self.cache[key] = d
        return clean(over(dict(self.cache[key]), self.props(rpr)))

    def table_style(self, tbl):
        """Định dạng của style bảng sau kế thừa, bỏ phần Word tự ghi thêm như thứ tự hiện trong danh sách style."""
        ts = tbl.find(f"{W}tblPr/{W}tblStyle")
        sid = ts.get(f"{W}val") if ts is not None else self.default.get("table", "")
        return ([clean(self.chain(sid, k)) for k in ("rPr", "pPr", "tblPr", "trPr", "tcPr")],
                [flat(x) for st in style_chain(self.doc, sid) for x in st.findall(f"{W}tblStylePr")])

    def para(self, p):
        sid = self.sid(p)
        d = over(over(dict(self.base_p), self.chain(sid, "pPr")), self.props(p.find(f"{W}pPr")))
        num, lvl = d.pop("numPr.numId", "0"), d.pop("numPr.ilvl", None)
        d = clean(d)
        d["style"] = style_name(self.doc, sid) if sid else ""
        if num != "0" and self.numbering is not None:
            d["mã danh sách"] = num
            d["kiểu đánh số"] = self.level(num, lvl, sid)
        return d

    def level(self, num, lvl, sid):
        n = self.numbering.find(f'{W}num[@{W}numId="{num}"]')
        if n is None:
            return "không có"
        aid = n.find(f"{W}abstractNumId").get(f"{W}val")
        ab = self.numbering.find(f'{W}abstractNum[@{W}abstractNumId="{aid}"]')
        levels = ab.findall(f"{W}lvl") if ab is not None else []
        if lvl is None:
            lvl = next((x.get(f"{W}ilvl") for x in levels if x.find(f"{W}pStyle") is not None and x.find(f"{W}pStyle").get(f"{W}val") == sid), "0")
        one = next((x for x in levels if x.get(f"{W}ilvl") == lvl), ab)
        return (flat(one) if one is not None else "không có") + "".join(flat(x) for x in n.findall(f"{W}lvlOverride") if x.get(f"{W}ilvl") == lvl)

    def picture(self, el, part):
        data = el.find(f".//{A}graphicData")
        blips = list(el.iter(f"{A}blip"))
        if data is None or not data.get("uri", "").endswith("/picture") or len(blips) != 1 or not blips[0].get(f"{R}embed"):
            self.unknown.add((PIC, "hình vẽ, biểu đồ, sơ đồ hoặc ảnh liên kết ngoài (không phải ảnh nhúng thường)"))
            return {"vật thể": "hình khác"}
        size = el.find(f".//{WP}extent")
        return {"tệp ảnh": hashlib.sha256(part.related_parts[blips[0].get(f"{R}embed")].blob).hexdigest()[:12],
                "kích thước ảnh": " × ".join(f"{int(size.get(k)) / 360000:.2f}" for k in ("cx", "cy")) + " cm",
                "vị trí, cắt ảnh": flat(el, ("extent", "effectExtent", "ext", "docPr", "cNvPr", "extLst", "sizeRelH", "sizeRelV"))}

    def tokens(self, p, part):
        """[(ký tự, định dạng)]; ảnh, trường, công thức là một ký tự OBJ mang thuộc tính riêng. Cuối cùng là dấu đoạn."""
        out = []

        def run(r, extra):
            f = {**self.char(p, r.find(f"{W}rPr")), **extra}
            for c in r:
                n = local(c)
                if n == "t":
                    out.extend((ch, f) for ch in c.text or "")
                elif n in ("tab", "cr", "noBreakHyphen", "softHyphen"):
                    out.append(({"tab": "\t", "cr": "\n", "noBreakHyphen": "\u2011", "softHyphen": "\u00ad"}[n], f))
                elif n == "br":
                    out.append(({"page": "\f", "column": "\v"}.get(c.get(f"{W}type"), "\n"), f))
                elif n == "drawing":
                    out.append((OBJ, self.picture(c, part)))
                elif n == "instrText":
                    out.append((OBJ, {"trường": toc(" ".join((c.text or "").split()))}))
                elif n in ("footnoteReference", "endnoteReference"):
                    out.append((OBJ, {"chú thích cuối trang": "có"}))
                elif n == "sym":
                    out.append((OBJ, {**f, "ký hiệu": flat(c)}))
                elif n and n not in SILENT:
                    kind = {"pict": PIC, "object": PIC, "AlternateContent": PIC}.get(n, OTHER)
                    what = {"pict": "hình VML", "object": "đối tượng nhúng (OLE)", "AlternateContent": "hộp chữ hoặc hình vẽ (vị trí, khung)",
                            "commentReference": "bình luận", "delText": "thay đổi được theo dõi (Track Changes)"}.get(n, f"phần tử {n}")
                    self.unknown.add((kind, what))
                    out.append((OBJ, {"vật thể": what}))

        def walk(el, extra):
            for c in el:
                n = local(c)
                if n == "r":
                    run(c, extra)
                elif n == "hyperlink":
                    rid = c.get(f"{R}id")
                    walk(c, {**extra, "liên kết": part.rels[rid].target_ref if rid in part.rels else toc(c.get(f"{W}anchor") or "")})
                elif n == "fldSimple":
                    out.append((OBJ, {"trường": " ".join(c.get(f"{W}instr", "").split())}))
                    walk(c, extra)
                elif n in ("sdt", "sdtContent", "smartTag", "customXml", "ins", "moveTo", "dir", "bdo"):
                    if n in ("ins", "moveTo"):
                        self.unknown.add((OTHER, "thay đổi được theo dõi (Track Changes)"))
                    walk(c, extra)
                elif n in ("del", "moveFrom"):
                    self.unknown.add((OTHER, "thay đổi được theo dõi (Track Changes)"))
                elif n in ("oMath", "oMathPara"):
                    out.append((OBJ, {"công thức": flat(c)}))
                elif n.startswith("comment"):
                    self.unknown.add((OTHER, "bình luận"))
                elif n and n not in SILENT and not n.startswith("move"):
                    self.unknown.add((OTHER, f"phần tử {n}"))

        walk(p, {})
        return out + [("¶", self.char(p, p.find(f"{W}pPr/{W}rPr")))]

    def blocks(self, box, part):
        """Đoạn và bảng theo thứ tự; chữ trong hộp chữ đứng ngay sau đoạn chứa hộp."""
        out = []
        for c in box:
            n = local(c)
            if n == "p":
                tok = self.tokens(c, part)
                out.append(("p", "".join(t for t, _ in tok[:-1]), c, tok))
                for x in c.iter(f"{W}txbxContent"):
                    if not any(local(a) in ("Fallback", "txbxContent") for a in x.iterancestors()):
                        out += self.blocks(x, part)
            elif n == "tbl":
                rows = [[(t, self.blocks(t, part)) for t in kids(r, "tc")] for r in kids(c, "tr")]
                out.append(("tbl", "\n".join(row_text(r) for r in rows), c, rows))
            elif n in ("sdt", "sdtContent", "customXml"):
                out += self.blocks(c, part)
            elif n and n not in SILENT:
                self.unknown.add((OTHER, "thay đổi được theo dõi (Track Changes)" if n in ("ins", "del") else f"phần tử {n}"))
        return out


def toc(s):
    """Word đặt lại tên dấu trang _Toc mỗi lần cập nhật mục lục."""
    return re.sub(r"_Toc\d+", "_Toc", s)


def targets(doc):
    """{tên dấu trang có tham chiếu trỏ tới: (đoạn chứa nó, đoạn có tham chiếu đầu tiên)}; không thấy dấu trang thì đoạn là None."""
    body, first, at = doc.element.body, {}, {}
    for p in body.iter(f"{W}p"):
        code = "".join(x.text or "" for x in p.iter(f"{W}instrText")) + " ".join([""] + [x.get(f"{W}instr", "") for x in p.iter(f"{W}fldSimple")])
        names = re.findall(r'REF\s+"?([^\s"\\]+)', code) + re.findall(r'\\l\s+"([^"]+)"', code) + [x.get(f"{W}anchor") for x in p.iter(f"{W}hyperlink")]
        for n in names:
            if n and not n.startswith("_Toc"):
                first.setdefault(n, p)
    for b in body.iter(f"{W}bookmarkStart"):
        own = next(b.iterancestors(f"{W}p"), None)
        at.setdefault(b.get(f"{W}name"), own if own is not None else next(b.itersiblings(f"{W}p"), None))
    return {n: (at.get(n), p) for n, p in first.items()}


def root(part):
    el = getattr(part, "element", None)
    return el if el is not None else etree.fromstring(part.blob)


def kids(el, name):
    out = []
    for c in el:
        if local(c) == name:
            out.append(c)
        elif local(c) in ("sdt", "sdtContent", "customXml"):
            out += kids(c, name)
    return out


def row_text(row):
    return " | ".join(" ".join(b[1] for b in blocks) for _, blocks in row)


def quote(s, n=45):
    s = s.replace(OBJ, "[hình, trường]").replace("\f", "[ngắt trang]").replace("\n", " ").strip()
    return "“" + (s if len(s) <= n else s[:n].rstrip() + "…") + "”" if s else "đoạn trống"


def align(a, b):
    """Ghép (i, j), (i, None) khi bị xóa, (None, j) khi được thêm. a, b là danh sách khóa (loại, chữ)."""
    for tag, i1, i2, j1, j2 in difflib.SequenceMatcher(None, a, b, autojunk=False).get_opcodes():
        if tag == "equal":
            yield from zip(range(i1, i2), range(j1, j2))
            continue
        i, j = i1, j1
        # shortcut: khối đổi quá lớn thì chỉ báo xóa và thêm, không dò đoạn giống nhau; nâng lên nếu gặp tệp viết lại nhiều
        small = (i2 - i1) * (j2 - j1) <= 2500
        while i < i2 and j < j2 and small:
            best = max(((x, y) for x in range(i, i2) for y in range(j, j2) if a[x][0] == b[y][0]),
                       key=lambda q: (round(like(a[q[0]][1], b[q[1]][1]), 1), -q[0] - q[1]), default=None)
            if best is None or like(a[best[0]][1], b[best[1]][1]) < 0.5:
                break
            # Cặp giống nhất trong phần còn lại; phần trước nó xử lý tiếp bằng đệ quy.
            yield from ((None if x is None else x + i, None if y is None else y + j) for x, y in align(a[i:best[0]], b[j:best[1]]))
            yield best
            i, j = best[0] + 1, best[1] + 1
        if small and [k for k, _ in a[i:i2]] == [k for k, _ in b[j:j2]]:  # ô “3” thành “5”: không giống chữ nhưng cùng chỗ
            yield from zip(range(i, i2), range(j, j2))
            continue
        yield from ((x, None) for x in range(i, i2))
        yield from ((None, y) for y in range(j, j2))


def like(s, t):
    m = difflib.SequenceMatcher(None, s, t, autojunk=False)
    return m.ratio() if m.real_quick_ratio() >= 0.5 and m.quick_ratio() >= 0.5 else 0


def show(key, v):
    if v is None:
        return "không đặt"
    if v.lstrip("-").isdigit():
        if key == "sz":
            return f"{int(v) / 2:g} pt"
        if key in ("spacing.before", "spacing.after"):
            return f"{int(v) / 20:g} pt"
        if key in CM or key.startswith(("pgMar", "pgSz.")):
            return f"{int(v) / 567:.2f} cm"
        if key in TOGGLES or key in ("pageBreakBefore", "titlePg", "keepNext", "keepLines"):
            return "có"
    return v if len(v) <= 40 else "có thiết lập riêng"


class Compare:
    def __init__(self, a, b, other):
        self.a, self.b, self.other, self.found = a, b, other, {}
        self.unknown = set()
        self.pair = {}  # đoạn ở bản chính -> đoạn tương ứng ở bản kia

    def add(self, comp, what, where, main=None, other=None):
        """main là giá trị ở bản chính, other ở bản đem so; khác biệt giống hệt nhau thì gom các chỗ lại."""
        places = self.found.setdefault((comp, what, main, other), [])
        if places[-1:] != [where]:  # nhiều đoạn chữ trong cùng một chỗ thì ghi một lần
            places.append(where)

    def props(self, comp, x, y, where):
        for k in sorted(x.keys() | y.keys()):
            if x.get(k) == y.get(k):
                continue
            if k == "mã danh sách":
                if x.get("kiểu đánh số") == y.get("kiểu đánh số"):
                    self.unknown.add((PARA, "số thứ tự của danh sách (hai tệp gán danh sách khác nhau)"))
                continue
            c = PIC if comp != HEAD and "ảnh" in k else comp
            p, q = show(k, x.get(k)), show(k, y.get(k))
            self.add(c, NAMES.get(k, k), where, *((p, q) if p != q else ()))

    def paragraph(self, p, q, comp, where):
        (_, s, pe, x), (_, t, qe, y) = p, q
        self.pair[pe] = qe
        if s != t:
            m, n = (re.fullmatch(r"(.*?)(\d+|[ivxlc]+)", v, re.S) for v in (s, t))
            if m and n and m[1] == n[1] and self.a.para(pe)["style"].startswith(("toc", "table of figures")):
                self.add(comp or TEXT, "số trang ghi trong mục lục, danh mục", f"{where} (bản chính {m[2]}, {self.other.lower()} {n[2]})")
            else:
                self.add(comp or TEXT, "chữ khác nhau", where, *self.change(s, t))
        pairs = zip(x, y) if s == t else ((x[i + k], y[j + k]) for i, j, n in
                                         difflib.SequenceMatcher(None, s + "¶", t + "¶", autojunk=False).get_matching_blocks() for k in range(n))
        seen = set()
        for (_, f), (_, g) in pairs:
            if f != g and (id(f), id(g)) not in seen:
                seen.add((id(f), id(g)))
                self.props(comp if comp == HEAD else CHAR, f, g, where)
        self.props(comp if comp == HEAD else PARA, self.a.para(pe), self.b.para(qe), where)

    @staticmethod
    def change(s, t):
        x, y = (v.replace("\f", " [ngắt trang] ").replace(OBJ, " [hình, trường] ").split() for v in (s, t))
        ops = [o for o in difflib.SequenceMatcher(None, x, y, autojunk=False).get_opcodes() if o[0] != "equal"]
        if not ops:
            return "khoảng trắng khác nhau", "khoảng trắng khác nhau"
        side = lambda v, k: "; ".join(quote(" ".join(v[o[k]:o[k + 1]]), 90) if o[k + 1] > o[k] else "không có" for o in ops[:4]) + ("; …" if ops[4:] else "")
        return side(x, 1), side(y, 3)

    @staticmethod
    def only(s, in_main):
        return (quote(s, 120), "không có") if in_main else ("không có", quote(s, 120))

    def blocks(self, x, y, comp=None, where="", cover=False):
        """where là chỗ chứa (ô bảng, chân trang); để trống là thân bài."""
        heads = [next((n for n, b in enumerate(bl) if b[0] == "p" and s.para(b[2])["style"].startswith("heading")), 0) if cover else 0
                 for bl, s in ((x, self.a), (y, self.b))]
        n_tables = 0
        for i, j in align([b[:2] for b in x], [b[:2] for b in y]):
            one = x[i] if i is not None else y[j]
            place = where or ("trang bìa, phần đầu: " if (i is not None and i < heads[0]) or (i is None and j < heads[1]) else "")
            label = (where if len(x) == len(y) == 1 else f"{where}, {quote(one[1])}") if where else place + quote(one[1])
            if one[0] == "tbl":
                n_tables += i is not None
                label = f"{place} bảng {n_tables}".strip() if i is not None else "bảng không có trong bản chính"
            if i is None or j is None:
                kind = "đoạn" if one[0] == "p" else "bảng"
                self.add(comp or (TABLE if where or kind == "bảng" else TEXT), f"{kind} chỉ có ở một bản", where or place.rstrip(": ") or "thân bài",
                         *self.only(one[1], i is not None))
                for ch, f in one[3] if kind == "đoạn" else ():
                    if ch == OBJ and "tệp ảnh" in f:
                        self.add(comp or PIC, "ảnh chỉ có ở một bản", label, *(("có", "không có") if j is None else ("không có", "có")))
            elif one[0] == "p":
                self.paragraph(x[i], y[j], comp, label)
            else:
                self.table(x[i], y[j], comp, label)

    def table(self, p, q, comp, where):
        comp = comp or TABLE
        if self.a.table_style(p[2]) != self.b.table_style(q[2]):
            self.add(comp, "style của bảng", where)
        get = lambda s, el, name: clean(s.props(el.find(W + name)))
        drop = lambda d: {k: v for k, v in d.items() if k != "tblStyle"}
        self.props(comp, drop(get(self.a, p[2], "tblPr")), drop(get(self.b, q[2], "tblPr")), where)
        grid = [[g.get(f"{W}w") for g in el.findall(f"{W}tblGrid/{W}gridCol")] for el in (p[2], q[2])]
        if grid[0] != grid[1]:
            self.add(comp, "số cột hoặc bề rộng cột", where)
        trs = kids(p[2], "tr"), kids(q[2], "tr")
        rows = [[("r", row_text(r)) for r in t[3]] for t in (p, q)]
        same = len(rows[0]) == len(rows[1])  # cùng số hàng thì so từng ô theo vị trí
        for i, j in (zip(range(len(rows[0])), range(len(rows[1]))) if same else align(*rows)):
            if i is None or j is None:
                self.add(comp, "hàng chỉ có ở một bản", where, *self.only(rows[i is None][j if i is None else i][1], i is not None))
                continue
            at = f"{where}, hàng {i + 1}"
            self.props(comp, get(self.a, trs[0][i], "trPr"), get(self.b, trs[1][j], "trPr"), at)
            if len(p[3][i]) != len(q[3][j]):
                self.add(comp, "số ô", at, str(len(p[3][i])), str(len(q[3][j])))
            for k, ((te, u), (se, v)) in enumerate(zip(p[3][i], q[3][j]), 1):
                self.props(comp, get(self.a, te, "tcPr"), get(self.b, se, "tcPr"), f"{at}, cột {k}")
                self.blocks(u, v, comp, f"{at}, cột {k}")

    def sections(self):
        secs = [list(s.doc.element.body.iter(f"{W}sectPr")) for s in (self.a, self.b)]
        if len(secs[0]) != len(secs[1]):
            self.add(PAGE, "số section", "cả tài liệu", *(str(len(v)) for v in secs))
        parts = [{}, {}]
        for n, pair in enumerate(zip(*secs), 1):
            self.props(PAGE, *(clean(s.props(e)) for s, e in zip((self.a, self.b), pair)), f"section {n}")
            for s, e, cur in zip((self.a, self.b), pair, parts):  # section không khai báo thì dùng lại của section trước
                for ref in e:
                    if local(ref) in ("headerReference", "footerReference"):
                        cur[local(ref)[:6], ref.get(f"{W}type", "default")] = s.part.related_parts[ref.get(f"{R}id")]
            for key in sorted(parts[0].keys() | parts[1].keys()):
                x, y = (s.blocks(root(cur[key]), cur[key]) if key in cur else [] for s, cur in zip((self.a, self.b), parts))
                name = {"header": "đầu trang", "footer": "chân trang"}[key[0]] + {"first": " của trang đầu", "even": " trang chẵn"}.get(key[1], "")
                self.blocks(x, y, HEAD, f"section {n}, {name}")

    def references(self):
        """Tham chiếu còn nguyên chữ và tên dấu trang vẫn có thể bấm tới chỗ khác, vì dấu trang đã sang đoạn khác."""
        say = lambda p: quote("".join(t.text or "" for t in p.iter(f"{W}t")), 90) if p is not None else "không có"
        x, y = targets(self.a.doc), targets(self.b.doc)
        for n in sorted(x.keys() & y.keys()):  # tên chỉ có ở một bản thì mã trường đã khác, phần so chữ báo rồi
            (p, at), (q, _) = x[n], y[n]
            if (self.pair.get(p) if p is not None else None) is not q:
                self.add(TEXT, f"đích của tham chiếu (dấu trang {n})", say(at), say(p), say(q))

    def rest(self):
        for k, name in (("author", "tác giả"), ("title", "tiêu đề tệp")):
            x, y = (getattr(s.doc.core_properties, k) for s in (self.a, self.b))
            if x != y:
                self.add(FILE, name, "thuộc tính tệp", *(quote(v) if v else "trống" for v in (x, y)))
        for kind in ("footnote", "endnote"):
            got = []
            for s in (self.a, self.b):
                p = s.parts.get(f"/word/{kind}s.xml")
                got.append([b for n in (root(p) if p is not None else ()) for b in s.blocks(n, p)])
            self.blocks(*got, where="cước chú" if kind == "footnote" else "chú thích cuối bài")
        done = ("/word/document", "/word/styles", "/word/numbering", "/word/header", "/word/footer", "/word/footnotes", "/word/endnotes",
                "/word/media/", "/word/fontTable", "/word/webSettings", "/docProps/")
        names = {n for s in (self.a, self.b) for n in s.parts if not n.startswith(done)}
        for n in sorted(names):
            x, y = (s.parts.get(n) for s in (self.a, self.b))
            if x is None or y is None or (x.blob != y.blob and not (n.endswith(".xml") and
                    flat(etree.fromstring(x.blob), SETTINGS_NOISE) == flat(etree.fromstring(y.blob), SETTINGS_NOISE))):
                self.unknown.add((OTHER, f"phần {n} trong tệp Word khác nhau, chưa đọc được ý nghĩa"))

    def run(self):
        x, y = (s.blocks(s.doc.element.body, s.part) for s in (self.a, self.b))
        self.blocks(x, y, cover=True)
        self.references()
        self.sections()
        self.rest()
        self.unknown |= self.a.unknown | self.b.unknown
        return self


ROLES = {"--dung-thu": "Bản dựng thử", "--da-sua": "Bản đã sửa"}
REBUILD = "Không chạy script để ghi đè bản chính."
NOTE = "Kết quả này chỉ cho biết hai tệp khác nhau ở đâu, không phải là lời cho phép thay tệp nào."


def compare(path_a, path_b, other="Bản đem so"):
    """(kết quả, {(phần, điểm khác, ở bản chính, ở bản kia): [chỗ]}, {(phần, chưa so)}, (mã băm 1, mã băm 2))"""
    c = Compare(Side(path_a), Side(path_b), other).run()
    return "DIFFERENT" if c.found else "UNKNOWN" if c.unknown else "MATCH", c.found, c.unknown, (c.a.sha, c.b.sha)


def advice(role, verdict, unknown):
    """Lời nhắc theo vai trò của tệp thứ hai và kết quả. Khớp hết thì không cảnh báo."""
    out = []
    if role == "--dung-thu" and verdict != "MATCH":
        head = "Nguồn dựng và bản Word còn khác nhau. " if verdict == "DIFFERENT" else "Chưa xác minh được nguồn dựng khớp với bản Word. "
        out.append(head + REBUILD)
    if verdict != "MATCH":
        out.append(NOTE)
    if unknown:
        out.append("Còn phần chưa so được: " + "; ".join(m for _, m in sorted(unknown)) + ". Nói rõ giới hạn này, không coi là đã khớp.")
    return out


def report(a, b, role=None):
    other = ROLES.get(role, f"Bản đem so ({os.path.basename(b)})")
    try:
        if os.path.samefile(a, b):
            raise ValueError("hai đường dẫn là cùng một tệp")
        verdict, found, unknown, shas = compare(a, b, other)
    except Exception as e:  # tệp hỏng kiểu nào cũng không được thành MATCH
        print(f"UNKNOWN: không so được, không kết luận gì về hai tệp. Lý do: {type(e).__name__}: {e}")
        print("Giữ nguyên cả hai tệp. " + NOTE)
        return 2
    print(f"Bản chính: {a}  SHA-256 {shas[0]}\n{other}: {b}  SHA-256 {shas[1]}\n")
    for (comp, what, x, y), where in sorted(found.items(), key=lambda kv: COMPONENTS.index(kv[0][0])):
        print(f"[DIFFERENT] {comp}, {what}. Ở: {'; '.join(where[:3])}" + (f"; và {len(where) - 3} chỗ nữa" if len(where) > 3 else ""))
        if x is not None:
            print(f"  Bản chính: {x}\n  {other}: {y}")
    for comp, msg in sorted(unknown):
        print(f"[UNKNOWN] {comp}: {msg}")
    same = [c for c in COMPONENTS if not any(k[0] == c for k in [*found, *unknown])]
    if same:
        print("[MATCH] " + "; ".join(same))
    print(f"\nKết quả: {verdict}" + (" trong phạm vi đã kiểm tra, không có nghĩa là hai tệp giống hoàn toàn." if verdict == "MATCH" else
                                    f", {len(found)} loại khác biệt." if found else "."))
    print("Script không kiểm tra số trang, chỗ xuống dòng và số thứ tự khi mở trong Word.")
    for line in advice(role, verdict, unknown):
        print("\n" + line)
    return {"MATCH": 0, "DIFFERENT": 1, "UNKNOWN": 2}[verdict]


def selftest():
    import contextlib
    import tempfile
    from docx.enum.text import WD_BREAK
    from docx.oxml import OxmlElement, parse_xml
    from docx.shared import Cm, Pt, RGBColor
    from check_docx import _png
    tmp = tempfile.mkdtemp()
    at = lambda n: os.path.join(tmp, n)
    _png(at("a.png"), 300, 100)
    _png(at("b.png"), 320, 100)

    def make(name, edit=None, picture="a.png", width=5):
        d = docx.Document()
        d.add_paragraph("QUẢN LÝ THƯ VIỆN")
        d.add_paragraph("Tổng quan", style="Heading 1")
        d.add_paragraph("Thư viện có 1250 đầu sách.")
        d.add_paragraph("Bạn đọc gia hạn trên trang web.")
        t = d.add_table(2, 2, style="Table Grid")
        for c, s in zip((c for r in t.rows for c in r.cells), ("Loại", "Số ngày", "Truyện", "3")):
            c.text = s
        d.add_picture(at(picture), Cm(width))
        d.sections[0].footer.paragraphs[0].text = "Trang"
        if edit:
            edit(d)
        d.save(at(name))
        return at(name)

    base = make("goc.docx")
    out = compare(base, make("giong.docx"))
    assert out[0] == "MATCH" and not out[1], out

    def style(d):
        d.styles["Normal"].font.size = Pt(15)

    def split(d):  # tách run, ghi thừa giá trị mặc định: nhìn vẫn thế
        p = d.paragraphs[2]
        p.text = ""
        p.add_run("Thư viện có ").font.bold = False
        p.add_run("1250 đầu sách.")
        p.paragraph_format.space_before = Pt(0)

    def both_bold(d):  # style đoạn và style chữ cùng đậm: Word hiện chữ thường
        d.styles["Normal"].font.bold = True
        r = d.paragraphs[2].runs[0]
        r.style = d.styles["Strong"]

    assert compare(base, make("tach.docx", split))[0] == "MATCH"
    line = lambda k: "|".join(str(v) for v in k[1:])
    changes = {
        "cỡ chữ bìa": (lambda d: setattr(d.paragraphs[0].runs[0].font, "size", Pt(20)), CHAR, "cỡ chữ"),
        "màu": (lambda d: setattr(d.paragraphs[2].runs[0].font.color, "rgb", RGBColor(255, 0, 0)), CHAR, "màu chữ"),
        "nghiêng": (lambda d: setattr(d.paragraphs[2].runs[0], "italic", True), CHAR, "in nghiêng"),
        "font": (lambda d: setattr(d.paragraphs[2].runs[0].font, "name", "Arial"), CHAR, "font"),
        "chữ": (lambda d: setattr(d.paragraphs[2].runs[0], "text", "Thư viện có 1274 đầu sách."), TEXT, "“1250”|“1274”"),
        "đoạn thêm": (lambda d: d.paragraphs[3].insert_paragraph_before("Phiếu in kèm hai chữ ký."), TEXT, "không có|“Phiếu in kèm hai chữ ký.”"),
        "đoạn xóa": (lambda d: d.element.body.remove(d.paragraphs[3]._p), TEXT, "“Bạn đọc gia hạn trên trang web.”|không có"),
        "ô bảng": (lambda d: setattr(d.tables[0].cell(1, 1).paragraphs[0].runs[0], "text", "5"), TABLE, "“3”|“5”"),
        "thêm hàng": (lambda d: d.tables[0].add_row(), TABLE, "hàng chỉ có ở một bản|không có"),
        "lề": (lambda d: setattr(d.sections[0], "left_margin", Cm(2)), PAGE, "lề trái|3.17 cm|2.00 cm"),
        "khổ giấy": (lambda d: setattr(d.sections[0], "page_width", Cm(18)), PAGE, "rộng giấy"),
        "section": (lambda d: d.add_section(), PAGE, "số section|1|2"),
        "chân trang": (lambda d: setattr(d.sections[0].footer.paragraphs[0], "text", "Trang số"), HEAD, "chữ khác nhau|không có|“số”"),
        "giãn dòng": (lambda d: setattr(d.paragraphs[2].paragraph_format, "line_spacing", 2.0), PARA, "giãn dòng"),
        "cách đoạn": (lambda d: setattr(d.paragraphs[2].paragraph_format, "space_after", Pt(30)), PARA, "cách dưới"),
        "ngắt trang": (lambda d: d.paragraphs[2].add_run().add_break(WD_BREAK.PAGE), TEXT, "ngắt trang"),
        "tác giả": (lambda d: setattr(d.core_properties, "author", "Người khác"), FILE, "tác giả"),
        "style kế thừa": (style, CHAR, "cỡ chữ"),
        "style bảng": (lambda d: setattr(d.styles["Table Grid"].font, "size", Pt(9)), TABLE, "style của bảng"),
    }
    for name, (edit, comp, word) in changes.items():
        got = compare(base, make("doi.docx", edit))
        assert got[0] == "DIFFERENT" and any(k[0] == comp and word in line(k) for k in got[1]), (name, got)
    bold = compare(make("dam.docx", lambda d: setattr(d.styles["Normal"].font, "bold", True)), make("dam2.docx", both_bold))
    assert any(k[1:] == ("in đậm", "có", "không đặt") for k in bold[1]), bold
    assert "trang bìa" in next(iter(compare(base, make("doi.docx", changes["cỡ chữ bìa"][0]))[1].values()))[0]
    for kw, word in (({"picture": "b.png"}, "tệp ảnh"), ({"width": 7}, "kích thước ảnh")):
        got = compare(base, make("anh.docx", **kw))
        assert any(k[0] == PIC and word in k[1] for k in got[1]), got

    # Style đổi mà XML của đoạn giữ nguyên: phải thấy ở mọi đoạn dùng style đó.
    doi = make("doi.docx", style)
    assert docx.Document(base).paragraphs[2]._p.xml == docx.Document(doi).paragraphs[2]._p.xml

    def vml(d):
        d.paragraphs[2].runs[0]._r.append(OxmlElement("w:pict"))

    def tracked(d):
        d.paragraphs[2]._p.append(parse_xml(f'<w:ins xmlns:w="{W[1:-1]}" w:id="1" w:author="A"><w:r><w:t> Thêm.</w:t></w:r></w:ins>'))

    for edit in (vml, tracked):  # hai tệp cùng có thứ chưa đọc được: không được nói là khớp
        got = compare(make("la.docx", edit), make("la2.docx", edit))
        assert got[0] == "UNKNOWN" and got[2] and not got[1], got

    # Tham chiếu chéo: cùng tên dấu trang, cùng chữ hiện, nhưng dấu trang nằm ở chú thích của bảng bên cạnh.
    def refs(dich, chu=("Bảng 1.1. Số ngày mượn", "Bảng 1.2. Số sách mượn"), ten="_Ref9", them=False):
        def edit(d):
            if them:
                d.add_paragraph("Bảng mượn theo tháng nằm trước hai bảng cũ.")
            for k, c in enumerate(chu):
                p = d.add_paragraph()
                if k == dich:
                    p._p.append(parse_xml(f'<w:bookmarkStart xmlns:w="{W[1:-1]}" w:id="9" w:name="{ten}"/>'))
                p.add_run(c)
                if k == dich:
                    p._p.append(parse_xml(f'<w:bookmarkEnd xmlns:w="{W[1:-1]}" w:id="9"/>'))
            p = d.add_paragraph("Thời hạn ghi ở ")
            p._p.append(parse_xml(f'<w:fldSimple xmlns:w="{W[1:-1]}" w:instr=" REF {ten} \\h "><w:r><w:t>Bảng 1.1</w:t></w:r></w:fldSimple>'))
        return edit

    dung_dich = make("dich.docx", refs(0))
    assert compare(dung_dich, make("dich2.docx", refs(0)))[0] == "MATCH"
    for ten, khac in (("sang bảng bên cạnh", refs(1)), ("mất dấu trang", refs(None))):
        got = compare(dung_dich, make("dich3.docx", khac))
        assert any("đích của tham chiếu" in k[1] and "Số ngày mượn" in k[2] for k in got[1]), (ten, got)
    for ten, khac in (("sửa chữ trong chính chú thích đó", refs(0, ("Bảng 1.1. Số ngày được mượn", "Bảng 1.2. Số sách mượn"))), ("chèn đoạn phía trước", refs(0, them=True))):
        got = compare(dung_dich, make("dich4.docx", khac))
        assert got[1] and not any("đích của tham chiếu" in k[1] for k in got[1]), (ten, got)

    with open(at("hong.docx"), "wb") as f:
        f.write(open(base, "rb").read()[:900])
    before = open(base, "rb").read()

    def printed(a, b, role=None):
        buf = io.StringIO()
        with contextlib.redirect_stdout(buf):
            code = report(a, b, role)
        return code, buf.getvalue()

    for bad in (at("hong.docx"), at("khong-co.docx"), base):
        code, out = printed(base, bad, "--dung-thu")
        assert code == 2 and out.startswith("UNKNOWN: không so được") and "MATCH" not in out and NOTE in out, out

    # Agent từng báo ngược ô bảng: mỗi giá trị phải đi kèm tên của đúng bản chứa nó, đổi thứ tự hai tệp thì đổi theo.
    o_bang = make("o.docx", changes["ô bảng"][0])
    for a, b, role, want in ((base, o_bang, "--dung-thu", "  Bản chính: “3”\n  Bản dựng thử: “5”\n"), (o_bang, base, "--dung-thu", "  Bản chính: “5”\n  Bản dựng thử: “3”\n"),
                             (base, o_bang, "--da-sua", "  Bản chính: “3”\n  Bản đã sửa: “5”\n"), (base, o_bang, None, "  Bản chính: “3”\n  Bản đem so (o.docx): “5”\n")):
        code, out = printed(a, b, role)
        assert code == 1 and "bảng 1, hàng 2, cột 2\n" + want in out and "→" not in out, out
        assert (REBUILD in out) == (role == "--dung-thu") and NOTE in out, out  # thấy khác biệt không có nghĩa là được thay tệp
    code, out = printed(base, at("giong.docx"), "--dung-thu")
    assert code == 0 and REBUILD not in out and NOTE not in out and "không có nghĩa là hai tệp giống hoàn toàn" in out, out
    code, out = printed(at("la.docx"), at("la2.docx"), "--dung-thu")
    assert code == 2 and "Chưa xác minh được nguồn dựng" in out and "Còn phần chưa so được: thay đổi được theo dõi" in out, out
    assert open(base, "rb").read() == before
    print("selftest ok")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if sys.argv[1:] == ["--selftest"]:
        selftest()
    else:
        args = [a for a in sys.argv[1:] if a not in ROLES]
        roles = [a for a in sys.argv[1:] if a in ROLES]
        if len(args) != 2 or len(roles) > 1:
            sys.exit(__doc__)
        sys.exit(report(*args, *roles))
