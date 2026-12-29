"""So bản gốc với bản sửa của một báo cáo, nêu những chỗ ý nghĩa có thể đã đổi hoặc mất.

    python compare_text.py BAN_GOC BAN_SUA [--so-lieu TEP_HOAC_THU_MUC]

Đọc .docx, Markdown và văn bản thuần (UTF-8), in ra màn hình câu trước, câu sau và lý do cần xem. Chỉ đọc: không sửa tệp,
không kết luận đạt hay sai, không xếp mức lỗi. Người đọc mở nguồn, xem từng cặp câu rồi tự quyết. Mã thoát 0 khi đã đối
chiếu, dù có điểm cần đọc; 2 khi chưa thể đối chiếu. Định dạng của tệp Word thì dùng compare_docx.py của skill docx-layout.
"""
import argparse
import difflib
import math
import os
import re
import sys
import unicodedata
import zipfile
from collections import Counter, namedtuple
from xml.etree import ElementTree

import check  # danh sách câu sáo rỗng của skill, chỉ đọc

Cau = namedtuple("Cau", "chu muc stt dong")  # stt: thứ tự câu trong mục
VanBan = namedtuple("VanBan", "cau bang chu_thich tai_lieu ma")
CanhBao = namedtuple("CanhBao", "muc loai gia_tri goc sua ly_do")  # goc, sua: Cau hoặc None
KetQua = namedtuple("KetQua", "canh_bao bo_khong_hoi co_can_cu khong_dau_hieu khong_kiem")

# ---------- Đọc văn bản ----------
CHU_THICH = re.compile(r"\W*(?:Bảng|Hình|Biểu đồ|Sơ đồ) \d+(?:\.\d+)*(?!\.?\d)[*_ ]*[.:]")  # “Bảng 2.1. Tên”; “Bảng 2.1 cho thấy” là câu
VIET_TAT = re.compile(r"(?<!\w)(?:tr|TP|ThS|TS|PGS|GS|KS|CN|vd|Vd|St|Mr|Dr)\.$")


def tach_cau(doan):
    """[(vị trí, câu)]. Chỉ cắt khi sau dấu câu là chữ hoa hay chữ số."""
    ra, dau = [], 0
    for m in re.finditer(r"[.!?…]+[”\"’')\]*_]*\s+", doan):
        sau = doan[m.end():].lstrip("“\"‘'([*_")[:1]
        if (sau.isupper() or sau.isdigit()) and not VIET_TAT.search(doan[:m.start() + 1]):
            ra.append((dau, doan[dau:m.end()].strip()))
            dau = m.end()
    return ra + [(dau, doan[dau:].strip())] if doan[dau:].strip() else ra


def doc(text):
    text = unicodedata.normalize("NFC", text).replace("\u00a0", " ").replace("\ufeff", "")
    cau, bang, chu_thich, tai_lieu, ma = [], [], [], [], 0
    muc, stt, doan, trong_ma, trong_bang = "Đầu tài liệu", 0, [], False, False

    def het_doan():
        nonlocal stt
        if not doan:
            return
        chu, moc = "", []
        for so, dong in doan:
            moc.append((len(chu), so))
            chu += dong + " "
        for vi_tri, c in tach_cau(chu):
            stt += 1
            cau.append(Cau(c, muc, stt, [so for p, so in moc if p <= vi_tri][-1]))
        doan.clear()

    for so, dong in enumerate(text.splitlines(), 1):
        d = dong.strip()
        if d.startswith(("```", "~~~")):
            het_doan()
            trong_ma, ma = not trong_ma, ma + (not trong_ma)
            continue
        if trong_ma:
            continue
        la_bang = d.startswith("|")
        if la_bang:
            het_doan()
            o = [x.strip(" *_") for x in d.strip("|").split("|")]
            if not all(re.fullmatch(r":?-+:?", x) for x in o):
                if not trong_bang:
                    bang.append([])
                bang[-1].append(o)
        elif not d or re.fullmatch(r"[-*_ ]{3,}", d):
            het_doan()
        elif d.startswith("#"):
            het_doan()
            muc, stt = d.lstrip("# ").strip(), 0
        elif CHU_THICH.match(d) or d.startswith("!["):
            het_doan()
            chu_thich.append(d)
        elif re.match(r"\[\d+\]\s", d):
            het_doan()
            tai_lieu.append(d)
        else:
            y = re.match(r"(?:[-*+•]|\d+[.)])\s+(?=\S)", d)
            if y:
                het_doan()
            doan.append((so, d[y.end():] if y else d.lstrip("> ")))
        trong_bang = la_bang
    het_doan()
    return VanBan(cau, bang, chu_thich, tai_lieu, ma)


# ---------- Ghép câu ----------
CHU_NHE = set("""là và của thì một các những được có cho ở trong này đó với khi mà đã đang sẽ rồi cũng như về từ tới đến ra vào lên
xuống theo tại bằng do vì nên để nếu trừ hay hoặc nhưng còn mỗi lại chỉ mới rất cả đều""".split())


def tu(chu):
    return re.findall(r"\d+(?:[.,]\d+)*|[^\W\d_]+", chu.lower())


class Ghep:
    """Câu gốc nào ứng với câu sửa nào. Một câu có thể ứng với nhiều câu (tách, gộp) và ở bất kỳ vị trí nào (đảo)."""
    NGUONG, NGUONG_KE = 0.42, 0.25

    def __init__(self, goc, sua):
        self.goc, self.sua = goc, sua
        dem = Counter(t for c in goc + sua for t in set(tu(c.chu)))
        n = len(goc) + len(sua)
        self.nang = {t: (0.2 if t in CHU_NHE else 1) * math.log(1 + n / k) for t, k in dem.items()}
        self.cua_goc, self.cua_sua = {i: [] for i in range(len(goc))}, {j: [] for j in range(len(sua))}
        self.ghep_yeu = set()  # cặp chỉ dựa vào vị trí là chính
        self.nguyen = {}  # câu gốc còn nguyên chữ → câu sửa
        cho = {}
        for j, c in enumerate(sua):
            cho.setdefault(tuple(tu(c.chu)), []).append(j)
        for i, c in enumerate(goc):
            if cho.get(tuple(tu(c.chu))):
                self.nguyen[i] = cho[tuple(tu(c.chu))].pop(0)
        con_goc = [i for i in range(len(goc)) if i not in self.nguyen]
        con_sua = [j for j in range(len(sua)) if j not in self.nguyen.values()]
        noi = set()
        diem = {(i, j): self.diem(goc[i].chu, sua[j].chu) for i in con_goc for j in con_sua}
        for i in con_goc:
            noi |= {(i, j) for j in sorted(con_sua, key=lambda j: -diem[i, j])[:1] if diem[i, j] >= self.NGUONG}
        for j in con_sua:
            noi |= {(i, j) for i in sorted(con_goc, key=lambda i: -diem[i, j])[:1] if diem[i, j] >= self.NGUONG}
        # câu gốc bỏ đi vì ý đã nằm ở một câu còn nguyên
        for i in con_goc:
            if not any(a == i for a, _ in noi):
                j = max(self.nguyen.values(), key=lambda j: self.phu(goc[i].chu, sua[j].chu), default=None)
                if j is not None and self.phu(goc[i].chu, sua[j].chu) >= 0.6:
                    noi.add((i, j))
        # câu viết lại gần hết chữ: nằm giữa hai câu đã ghép được và còn chung ít nhất một phần nhỏ nội dung
        moc = {**{i: (j, j) for i, j in self.nguyen.items()},
               **{i: (min(j for a, j in noi if a == i), max(j for a, j in noi if a == i)) for i in {a for a, _ in noi}}}
        for i in con_goc:
            if i not in moc:
                truoc = max((moc[k][1] for k in moc if k < i and goc[k].muc == goc[i].muc), default=-1)
                sau = min((moc[k][0] for k in moc if k > i and goc[k].muc == goc[i].muc), default=len(sua))
                trong = [j for j in con_sua if truoc < j < sau and not any(b == j for _, b in noi)]
                j = max(trong, key=lambda j: diem[i, j], default=None)
                if j is not None and diem[i, j] >= self.NGUONG_KE:
                    noi.add((i, j))
                    self.ghep_yeu.add((i, j))
        for i, j in sorted(noi):
            self.cua_goc[i].append(j)
            self.cua_sua[j].append(i)

    def phu(self, a, b):
        """Phần nội dung của a có mặt trong b, từ 0 đến 1. Từ hiếm trong hai bài nặng hơn từ gặp khắp nơi."""
        x, y = set(tu(a)), set(tu(b))
        tong = sum(self.nang.get(t, 1) for t in x)
        return sum(self.nang.get(t, 1) for t in x & y) / tong if tong else 0

    def diem(self, a, b):
        return (self.phu(a, b) + self.phu(b, a)) / 2


# ---------- Mức 1: sự kiện chắc chắn ----------
DON_VI = """°C °F % ‰ µg/m³ mg/l km/h m/s m² m³ ms µs giây phút giờ ngày tuần tháng năm km cm mm nm m kg mg µg g tấn tạ lít ml l
kB KB MB GB TB kHz MHz GHz Hz kW kWh W mA V A px dpi đồng nghìn triệu tỷ tỉ điểm lần lượt""".split()
SO = re.compile(r"(?P<gio>\d{1,2} giờ \d{1,2}(?! *(?:giây|phút))(?!\w))|(?P<ngay>(?<![\w.,/])(?:(?:0?[1-9]|[12]\d|3[01])/)?(?:0?[1-9]|1[0-2])/\d{4}|(?<![\w.,/])(?:0?[1-9]|[12]\d|3[01])/(?:0?[1-9]|1[0-2])(?![\w/]))|"
                r"(?P<so>(?<![\w.,])\d{1,3}(?:[. ]\d{3})+(?![\d])|(?<![\w.,])\d+(?:[.,]\d+)*(?![^\W\d_]+\d))")
DON_VI_SAU = re.compile(r"\s*(" + "|".join(map(re.escape, sorted(DON_VI, key=len, reverse=True))) + r")(?![\w/²³])")
NOI_SO = re.compile(r"\s*(?:,|và|đến|tới|hoặc|hay|–|-)\s*(?=\d)")
CHU_SO = dict(zip("1 2 3 4 5 6 7 8 9 10".split(), "một hai ba bốn năm sáu bảy tám chín mười".split()))
NHAC = re.compile(r"((?:bảng|hình|mục) \d+(?:\.\d+)*)|\[(\d+(?:\s*[,;–-]\s*\d+)*)(?:,[^\]]*)?\]", re.I)


def nhac(chu):
    """Bảng, hình, mục và số trích nguồn mà câu nhắc tới."""
    ra = set()
    for m in NHAC.finditer(chu):
        ra |= {m[1][0].upper() + m[1][1:].lower()} if m[1] else {f"[{n}]" for n in re.findall(r"\d+", m[2])}
    return ra


def so_don_vi(chu):
    """[(số, đơn vị)]. “75, 80 và 95 giây” là ba số cùng đơn vị; “lượt” và “lần” là một; không có đơn vị thì để trống."""
    chu, ra, cho = NHAC.sub(" ", chu), [], []
    for m in SO.finditer(chu):
        if not m["so"]:
            ra.append((m[0], ""))
            continue
        so = re.sub(r"[. ]", "", m["so"]) if re.fullmatch(r"[1-9]\d{0,2}([. ]\d{3})+", m["so"]) else m["so"].replace(".", ",")
        cho.append(so)
        dv = DON_VI_SAU.match(chu, m.end())
        if dv or not NOI_SO.match(chu, m.end()):
            ra += [(s, dv[1].replace("lượt", "lần") if dv else "") for s in cho]
            cho = []
    return ra + [(s, "") for s in cho]


def so_lech(cau_a, cau_b):
    """[(cụm số, câu)] có ở a mà không có ở b. b viết số bằng chữ (“ba lượt”) thì vẫn là có."""
    co = {x for c in cau_b for x in so_don_vi(c.chu)}
    chi_so = {s for s, _ in co}
    van = " ".join(c.chu.lower() for c in cau_b).replace("lượt", "lần")
    ra = {}
    for c in cau_a:
        for s, dv in so_don_vi(c.chu):
            bang_chu = s in CHU_SO and re.search(rf"(?<!\w){CHU_SO[s]} {re.escape(dv)}(?!\w)", van)
            if (s, dv) not in co and not (not dv and s in chi_so) and not bang_chu:
                ra.setdefault(f"{s} {dv}".strip(), c)
    return list(ra.items())


def bang_lech(a, b):
    """[(giá trị)] cho từng ô đổi, từng hàng, từng cột mất hay thêm. Bảng, hàng, cột chỉ chuyển chỗ thì không tính."""
    con, ra = [t for t in b if t not in a], []
    for t in (t for t in a if t not in b):
        u = max(con, key=lambda u: difflib.SequenceMatcher(None, sum(t, []), sum(u, [])).ratio(), default=None)
        if u is None:
            ra.append(f"mất bảng {' | '.join(t[0])}")
            continue
        con.remove(u)
        hang, du = [(t[0], u[0])], u[1:]
        for h in t[1:]:
            k = max(du, key=lambda k: len(set(h) & set(k)) + (h[0] == k[0]), default=None)
            if k is None or not set(h) & set(k):
                ra.append(f"mất hàng {' | '.join(h)}")
            else:
                hang.append((h, k))
                du.remove(k)
        ra += [f"thêm hàng {' | '.join(h)}" for h in du]
        # cột nào ứng với cột nào: theo số ô giống nhau, tên cột chỉ thêm đơn vị vẫn là cột cũ
        giong = {(i, j): sum(i < len(h) and j < len(k) and h[i] == k[j] for h, k in hang) + (t[0][i] in u[0][j])
                 for i in range(len(t[0])) for j in range(len(u[0]))}
        cot = {}
        for i, j in sorted(giong, key=lambda x: (-giong[x], abs(x[0] - x[1]))):
            if i not in cot and j not in cot.values() and (giong[i, j] or len(t[0]) == len(u[0])):
                cot[i] = j
        ra += [f"{h[i]} -> {k[j]}" for h, k in hang for i, j in sorted(cot.items()) if i < len(h) and j < len(k) and h[i] != k[j]]
        ra += [f"mất cột {o}" for i, o in enumerate(t[0]) if i not in cot] + [f"thêm cột {o}" for j, o in enumerate(u[0]) if j not in cot.values()]
    return ra + [f"thêm bảng {' | '.join(t[0])}" for t in con]


def su_kien(g, s, ghep, so_lieu):
    ra = []
    ben_sua = lambda c: next((s.cau[j] for j in ghep.cua_goc[g.cau.index(c)]), None)
    ben_goc = lambda c: next((g.cau[i] for i in ghep.cua_sua[s.cau.index(c)]), None)
    trong_so_lieu = {n for n, _ in so_don_vi(so_lieu)}
    trong_bang, bang_sua = ({n for t in v.bang for h in t for o in h for n, _ in so_don_vi(o)} for v in (g, s))
    for cum, c in so_lech(g.cau, s.cau):
        con = "; bảng của bản sửa còn số này, xem tác giả có dùng nó để phân tích không" if cum.split(" ")[0] in bang_sua else ""
        ra.append(CanhBao(1, "so-mat", cum, c, ben_sua(c), f"“{cum}” không còn ở câu nào của bản sửa{con}."))
    for cum, c in so_lech(s.cau, g.cau):
        co = "có trong bảng của bản gốc, cần xem có gắn đúng hàng, cột không" if cum.split(" ")[0] in trong_bang else "có trong tệp số liệu, cần xem có gắn đúng nhóm không" if cum.split(" ")[0] in trong_so_lieu else (
            "không có trong tệp số liệu, cần tính lại" if so_lieu else "chưa có tệp số liệu để đối chiếu")
        ra.append(CanhBao(1, "so-moi", cum, ben_goc(c), c, f"“{cum}” không có trong câu nào của bản gốc; {co}."))
    con = {n for c in s.cau for n in nhac(c.chu)}
    da_neu = set()
    for c in g.cau:
        for n in sorted(nhac(c.chu) - con - da_neu):
            da_neu.add(n)
            cho = next((x for x in s.chu_thich + [o for t in s.bang for h in t for o in h] if n in nhac(x)), "")
            ra.append(CanhBao(1, "dan-chieu-mat", n, c, ben_sua(c), f"Không còn câu nào nhắc tới {n}" + (
                f"; nay ở “{cho}”, xem người đọc còn biết nó chứng minh cho câu nào không." if cho else ".")))
    gon = lambda x: " ".join(re.sub(r"[*_]", "", x).split())
    van_sua = gon(" ".join(c.chu for c in s.cau))
    for c in g.cau:
        for q in re.findall(r"“([^”]+)”", c.chu):
            if gon(q) not in van_sua:
                ra.append(CanhBao(1, "trich-doi", q, c, ben_sua(c), "Lời trong ngoặc kép bị đổi chữ hoặc mất."))
    return ra + [CanhBao(1, "o-bang", x, None, None, f"Bảng số liệu đổi: {x}.") for x in bang_lech(g.bang, s.bang)]


# ---------- Mức 2: dấu hiệu cần người xác nhận ----------
def cum(*tu_ngu):
    """Biểu thức khớp nguyên từ, cụm dài trước. Phần tử có thể là biểu thức."""
    return re.compile(r"(?<!\w)(?:" + "|".join(sorted(tu_ngu, key=len, reverse=True)) + r")(?!\w)", re.I)


CHAC_CHAN = {  # mất cả nhóm từ mới báo, thay bằng từ cùng nhóm thì không
    "khả năng": cum("có thể", "có khả năng", "có lẽ", "có nguy cơ", "dường như", "có vẻ", "chưa chắc", "không chắc", "hình như", "có khi", "dễ bị"),
    "mức thường gặp": cum("(?<!thông )(?<!bình )thường", "đôi khi", "đôi lúc", "thỉnh thoảng", "phần lớn", "hầu hết", "đa số", "nhìn chung", "hay bị"),
    "ước lượng": cum(r"khoảng(?= (?:\d|một|hai|ba|vài))", "xấp xỉ", "ước chừng", r"gần(?= \d)", "chừng"),
}
VE_DIEU_KIEN = re.compile(r"(?<!\w)(nếu|trừ khi|ngoại trừ|trừ|miễn là|với điều kiện|chỉ khi|cho tới khi|cho đến khi|tới khi|đến khi|trong trường hợp|khi)"
                          r" (.+?)(?=[,.;:()]| thì |$)", re.I)
DIEU_KIEN_CHAT = {"nếu", "trừ khi", "miễn là", "với điều kiện", "chỉ khi"}
CON_DIEU_KIEN = cum("nếu", "khi", "thì", "trừ", "ngoại trừ", "riêng", "miễn là", "với điều kiện", "trường hợp", "muốn", "phải", "chỉ", "lúc", "mà không")
Y_DINH = cum("muốn", "mục tiêu", "dự định", "dự kiến", "kế hoạch", "nhắm tới", "nhắm đến", "hướng tới", "hướng đến")
CON_Y_DINH = cum("muốn", "mục tiêu", "mục đích", "dự định", "dự kiến", "kế hoạch", "nhắm tới", "nhắm đến", "nhắm vào", "hướng tới", "hướng đến",
                 "định", "sẽ", "tập trung", "ưu tiên", "mong", "cần")
NHAN_TRUOC = cum("vì", "(?<!lý )(?<!lí )(?<!tự )do", "bởi", "bởi vì", "nhờ")  # nguyên nhân đứng sau từ nối
QUA_SAU = cum("(?<!trở )(?<!làm )(?<!không )(?<!chỉ )nên", "vì thế", "vì vậy", "do đó", "do vậy", "bởi vậy", "bởi thế", "nhờ đó", "từ đó", "dẫn đến",
              "dẫn tới", "khiến", "khiến cho", "làm cho", "gây ra", "gây", "kéo theo")  # nguyên nhân đứng trước từ nối
MUC_DICH = cum(r"(?<!đủ )để(?! (?:ở|trên|dưới|trong|ngoài|cạnh|lại|ý|quá|nguyên|trống|yên|chung|riêng))", "nhằm", "với mục đích", "giúp")
THONG_KE = {  # (từ phải tìm ở câu gốc, cách nói tương đương ở câu sửa)
    "lớn nhất": (cum("(?:lớn|cao|nhiều|dài|lâu|chậm) nhất", "tối đa", "cực đại"),
                 cum("(?:lớn|cao|nhiều|dài|lâu|chậm) nhất", "tối đa", "cực đại", "không (?:vượt|quá|hơn)", "trở xuống", "đều dưới")),
    "nhỏ nhất": (cum("(?:nhỏ|thấp|ít|ngắn|nhanh) nhất", "tối thiểu", "cực tiểu"),
                 cum("(?:nhỏ|thấp|ít|ngắn|nhanh) nhất", "tối thiểu", "cực tiểu", "trở lên", "không dưới", "đều trên")),
    "trung vị": (cum("trung vị"), cum("trung vị", "p50", "(?:đứng|ở) giữa")),
    "trung bình": (cum("trung bình", "bình quân"), cum("trung bình", "bình quân")),
    "phân vị": (cum(r"p\d\d", "phân vị"), cum(r"p\d\d", "phân vị")),
}
RAO = cum("chưa (?:thể )?(?:xác định|rõ|đo|biết|đủ|kiểm|thử|chắc|khẳng định|kết luận|có số|đánh giá)", "có lẽ", "có thể", "có khả năng", "dường như",
          "có vẻ", "không loại trừ", "cần thêm", "không chắc", "không rõ")
DA_RAO = cum("chưa", "không rõ", "không biết", "không chắc", "không chứng minh", "không thể khẳng định", "có lẽ", "có thể", "có khả năng", "dường như",
             "có vẻ", "không loại trừ", "cần thêm")
GAN_CHUA_LAM = cum(r"(?:nhóm|tác giả|chúng em|chúng tôi|em|tôi) (?:(?:cũng|vẫn|còn|hiện) )?(?:chưa|không)")
BAC_BO = re.compile(r"(?:không phải|không hẳn|chưa chắc|chưa rõ)(?: là)?\s*$", re.I)
TU_DAN = set("""bảng hình mục dưới đây trên sau trình bày cho thấy thể hiện liệt kê mô tả nêu tổng hợp minh họa kết quả đo số liệu chi tiết người đọc
dễ hình dung phần giới thiệu thêm xem gồm""".split())

CAU_HOI = {
    "cau-mat": "Câu này bỏ có chủ ý không? Nếu là nhận định của tác giả thì có mất ý không?",
    "mat-chac-chan": "Câu sửa có khẳng định mạnh hơn, hay nói sang chuyện khác so với câu gốc không?",
    "mat-dieu-kien": "Điều kiện hay ngoại lệ này còn được nói ở đâu không?",
    "mat-y-dinh": "Đây còn là ý định, hay đã thành việc đã làm?",
    "them-nhan-qua": "Bài gốc có nói quan hệ này không, ở đâu?",
    "them-muc-dich": "Tác giả có nói mục đích này không?",
    "mat-thong-ke": "Con số còn được gọi đúng là giá trị gì không?",
    "doi-nguon": "Nguồn còn đi với đúng nhận định mà nó chứng minh không?",
    "gan-chua-lam": "Có căn cứ rằng họ chưa làm không, hay chỉ là hồ sơ chưa thấy?",
    "them-rao-don": "Lời dè dặt này là của tác giả hay của người sửa?",
}


def dem(mau, cac_cau):
    return sum(len(mau.findall(c.chu)) for c in cac_cau)


def nhan_qua(chu):
    """[(từ nối, vế nguyên nhân, phần còn lại, vị trí)]."""
    ra = []
    for m in NHAN_TRUOC.finditer(chu):
        if not QUA_SAU.match(chu, m.start()):
            het = re.compile(r"[,.;]| nên ").search(chu, m.end())
            het = het.start() if het else len(chu)
            ra.append((m[0], chu[m.end():het], chu[:m.start()] + chu[het:], m.start()))
    return ra + [(m[0], chu[:m.start()], chu[m.end():], m.start()) for m in QUA_SAU.finditer(chu)]


def can_cu(cau_sua, g, ghep, da_co):
    """Câu gốc đã nói đúng quan hệ nhân quả mà câu sửa vừa thêm, hoặc None."""
    nang = lambda chu: {t for t in tu(chu) if t not in CHU_NHE}
    for tu_noi, nhan, qua, _ in nhan_qua(cau_sua.chu):
        for c in g.cau:
            for _, nhan_g, qua_g, vi_tri in nhan_qua(c.chu) if c not in da_co else ():
                if (nang(nhan) and len(nang(nhan) & nang(nhan_g)) >= 0.7 * len(nang(nhan)) and len(nang(qua) & nang(qua_g)) >= 2
                        and not BAC_BO.search(c.chu[:vi_tri])):
                    return c
    return None


def bo_duoc(c, g):
    """Câu bỏ đi mà không cần hỏi: câu sáo rỗng theo check.py, hoặc câu chỉ dẫn tới bảng, hình."""
    if re.search(r"\d", NHAC.sub("", c.chu)) or re.search(r"\[\d", c.chu):
        return ""
    if any(ma[0] == "A" for _, ma, _ in check.scan([c.chu])):
        return "câu sáo rỗng theo check.py"
    con = {t for t in tu(NHAC.sub("", c.chu)) if t not in CHU_NHE | TU_DAN}
    ten = set(tu(" ".join(g.chu_thich) + " " + " ".join(o for b in g.bang for o in b[0])))
    if (nhac(c.chu) or re.search(r"(?:phần|mục|chương) này", c.chu, re.I)) and len(con - ten) <= 0.4 * len(con):
        return "câu chỉ dẫn tới bảng, hình hay mục"
    return ""


def dau_hieu(g, s, ghep, so_lieu):
    canh_bao, bo, co_can_cu = [], [], []
    ghi_chu, cau_so_lieu = {}, doc(so_lieu).cau
    nho_goc, nho_sua = [{n for n in nhac(c.chu) if n[0] == "["} for c in g.cau], [{n for n in nhac(c.chu) if n[0] == "["} for c in s.cau]

    def neu(loai, cau_goc, cau_sua, ly_do):
        canh_bao.append(CanhBao(2, loai, "", cau_goc, cau_sua, ly_do))

    for i, c in enumerate(g.cau):  # phần bị mất: từ câu gốc sang các câu sửa ứng với nó
        if i in ghep.nguyen:
            continue
        doi = [s.cau[j] for j in ghep.cua_goc[i]]
        if not doi:
            vi_sao = bo_duoc(c, g) or next((f"gần giống câu còn giữ: “{x.chu}”" for k, x in enumerate(g.cau)
                                            if k != i and (k in ghep.nguyen or ghep.cua_goc[k]) and ghep.diem(c.chu, x.chu) >= ghep.NGUONG), "")
            if vi_sao:
                bo.append((c, vi_sao))
            else:
                neu("cau-mat", c, None, "Không thấy câu nào trong bản sửa mang nội dung này.")
            continue
        gan = max(doi, key=lambda x: ghep.diem(c.chu, x.chu))
        van = " ".join(x.chu for x in doi)
        for ten, mau in CHAC_CHAN.items():
            m = mau.search(c.chu)
            if m and not mau.search(van):
                neu("mat-chac-chan", c, gan, f"Mất từ chỉ {ten}: “{m[0]}”.")
        for m in VE_DIEU_KIEN.finditer(c.chu):
            if ghep.phu(m[2], van) < 0.6 or (m[1].lower() in DIEU_KIEN_CHAT and not CON_DIEU_KIEN.search(van)):
                neu("mat-dieu-kien", c, gan, f"Vế “{m[0].strip()}” không còn đủ trong câu sửa.")
        m = Y_DINH.search(c.chu)
        if m and not CON_Y_DINH.search(van):
            neu("mat-y-dinh", c, gan, f"Mất từ chỉ ý định: “{m[0]}”.")
        for ten, (tim, thay) in THONG_KE.items():
            m = tim.search(c.chu)
            if m and not thay.search(van):
                neu("mat-thong-ke", c, gan, f"Mất từ thống kê: “{m[0]}”.")
        for n in sorted(nho_goc[i] - set().union(*(nho_sua[j] for j in ghep.cua_goc[i]))):
            moi = next((x for j, x in enumerate(s.cau) if n in nho_sua[j]), None)
            if moi:
                neu("doi-nguon", c, moi, f"Nguồn {n} không còn đi với câu này, nay nằm ở câu khác.")

    for j, c in enumerate(s.cau):  # phần thêm vào: từ câu sửa ngược về các câu gốc ứng với nó
        if j in ghep.nguyen.values():
            continue
        cu = [g.cau[i] for i in ghep.cua_sua[j]]
        gan = max(cu, key=lambda x: ghep.diem(x.chu, c.chu), default=None)
        dem_nq = lambda cac_cau: sum(len(nhan_qua(x.chu)) for x in cac_cau)
        if dem_nq([c]) > dem_nq(cu):
            nguon = can_cu(c, g, ghep, cu)
            tu_noi = ", ".join(f"“{x[0]}”" for x in nhan_qua(c.chu))
            if nguon:
                co_can_cu.append(CanhBao(2, "them-nhan-qua", "", nguon, c, f"Câu sửa có {tu_noi}. Bản gốc đã nêu quan hệ này."))
            else:
                neu("them-nhan-qua", gan, c, f"Câu sửa có {tu_noi}, câu gốc tương ứng không nêu quan hệ này.")
        if dem(MUC_DICH, [c]) > dem(MUC_DICH, cu):
            neu("them-muc-dich", gan, c, f"Câu sửa có thêm “{MUC_DICH.search(c.chu)[0]}”.")
        m = GAN_CHUA_LAM.search(c.chu)
        if m and cu and not dem(GAN_CHUA_LAM, cu):
            neu("gan-chua-lam", gan, c, f"Câu sửa nói “{m[0]}”, câu gốc không gán việc này cho ai.")
        m = RAO.search(c.chu)
        if m and any(DA_RAO.search(x.chu) and ghep.phu(re.split(r"[,.;(]", c.chu[m.start():])[0], x.chu) >= 0.7 for x in cau_so_lieu):
            ghi_chu[c] = f"“{m[0]}” có trong tệp số liệu."
        elif m and not dem(DA_RAO, [g.cau[i] for i in ghep.cua_sua[j] if (i, j) not in ghep.ghep_yeu]):
            neu("them-rao-don", gan, c, f"Câu sửa có thêm “{m[0]}”.")
    return canh_bao, bo, co_can_cu, ghi_chu


# ---------- Đối chiếu ----------
def khac(a, b):
    return "".join(f" {ten}: {' / '.join(x)}" for ten, x in (("Gốc", [x for x in a if x not in b]), ("Sửa", [x for x in b if x not in a])) if x)


def doi_chieu(goc, sua, so_lieu=""):
    g, s = doc(goc), doc(sua)
    ghep = Ghep(g.cau, s.cau)
    muc_2, bo, co_can_cu, ghi_chu = dau_hieu(g, s, ghep, so_lieu)
    canh_bao = su_kien(g, s, ghep, so_lieu) + muc_2
    da_neu = {c for x in canh_bao for c in (x.goc, x.sua) if c}
    bo = [(c, vi_sao) for c, vi_sao in bo if c not in da_neu]  # có số hay nguồn bị mất thì đã nằm ở phần cần đọc
    # câu đã đổi mà không có dấu hiệu nào: vẫn liệt kê để người đọc biết phần máy không nói gì
    con_lai = [CanhBao(3, "", "", max(cu, key=lambda x: ghep.diem(x.chu, c.chu), default=None), c, ghi_chu.get(c, ""))
               for j, c in enumerate(s.cau) if j not in ghep.nguyen.values() and c not in da_neu
               for cu in [[g.cau[i] for i in ghep.cua_sua[j]]]]
    khong_kiem = [ly_do for co, ly_do in (
        (g.ma or s.ma, f"Khối mã: {g.ma} ở bản gốc, {s.ma} ở bản sửa. Không đối chiếu."),
        (g.tai_lieu != s.tai_lieu, "Danh mục tài liệu tham khảo đổi, cần tự xem." + khac(g.tai_lieu, s.tai_lieu)),
        (g.chu_thich != s.chu_thich, "Tên hình, bảng đổi, cần tự xem." + khac(g.chu_thich, s.chu_thich)),
        (not so_lieu, "Không có tệp số liệu, nên số mới chưa được đối chiếu với nguồn."),
    ) if co]
    return KetQua(canh_bao, bo, co_can_cu, con_lai, khong_kiem)


# ---------- Báo cáo ----------
def bao_cao(kq, co_dong=True):
    """co_dong: False với tệp Word, vì Word không có số dòng để tra."""
    cho_nao = lambda c: f"{c.muc}, câu {c.stt}" + f" (dòng {c.dong})" * co_dong
    ra, diem = ["# Đối chiếu bản gốc và bản sửa", ""], {}
    for c in kq.canh_bao:  # nhiều lý do tại cùng một cặp câu thì đọc một lần
        diem.setdefault((c.goc, c.sua), []).append(c)
    ra += ["Mỗi điểm dưới đây là một câu hỏi, chưa phải lỗi. Mở nguồn, đọc cả hai câu rồi tự quyết. Nghĩa không đổi thì giữ bản sửa; không cần đưa danh sách này về 0.", "",
           f"## Cần đọc: {len(diem)} điểm, {len(kq.canh_bao)} lý do", ""]
    for so, ((goc, sua), cac) in enumerate(diem.items(), 1):
        ra.append(f"### {so}. {cho_nao(goc) if goc else 'Câu mới ở ' + cho_nao(sua) if sua else 'Bảng số liệu'}")
        ra += [f"- Gốc: {goc.chu}"] if goc else []
        ra += [f"- Sửa ({f'dòng {sua.dong}' if co_dong else cho_nao(sua)}): {sua.chu}"] if sua else ["- Sửa: không tìm thấy câu tương ứng."] if goc else []
        ra += [f"- Vì sao nêu: {c.ly_do}" for c in cac]
        ra += [f"- Câu hỏi: {h}" for h in dict.fromkeys(CAU_HOI[c.loai] for c in cac if c.loai in CAU_HOI)]
        ra += ["- Kết luận: [ ] nghĩa không đổi, giữ bản sửa  [ ] bổ sung phần bị mất  [ ] hỏi tác giả", ""]
    for ten, dong in (
        ("Câu đã bỏ, ý có thể còn ở chỗ khác, xem lại", [f"- {cho_nao(c)}: {c.chu} Lý do: {vi}." for c, vi in kq.bo_khong_hoi]),
        ("Quan hệ nhân quả mới nhưng bản gốc đã nêu ở chỗ khác", [f"- {cho_nao(c.sua)}: {c.sua.chu} Căn cứ: “{c.goc.chu}”" for c in kq.co_can_cu]),
        ("Đã đổi mà máy không thấy dấu hiệu, vẫn phải đọc", [f"- {'Gốc: ' + c.goc.chu if c.goc else 'Câu mới.'} → {cho_nao(c.sua)}: {c.sua.chu} {c.ly_do}".rstrip()
                                                    for c in kq.khong_dau_hieu]),
    ):
        ra += [f"## {ten}: {len(dong)}", ""] + dong + [""] * bool(dong)
    return "\n".join(ra + ["## Không kiểm được", "",
                           "- Số gắn sai nhóm, phạm vi rộng hay hẹp hơn, điều kiện chỉ có trong tệp số liệu, quan hệ không có từ nối, nhịp đo bị mất.",
                           "- Số viết bằng chữ, trừ khi so với cùng số viết bằng chữ số từ 1 đến 10."]
                     + [f"- {x}" for x in kq.khong_kiem]
                     + ["", "Máy không thấy dấu hiệu không có nghĩa là ý nghĩa còn nguyên."])


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
BO_QUA = {W + "txbxContent", W + "del", W + "moveFrom", "{http://schemas.openxmlformats.org/markup-compatibility/2006}Fallback",
          "{http://schemas.openxmlformats.org/officeDocument/2006/math}oMath"}
CHUA_DOC = (("txbxContent", "hộp văn bản"), ("oMath", "công thức"), ("ins", "chỗ sửa có theo dõi, đọc như đã chấp nhận"),
            ("del", "chỗ xóa có theo dõi, coi như đã bỏ"), ("commentReference", "nhận xét"))


def doc_docx(duong_dan):
    """(chữ dạng Markdown, [phần chưa đọc]). Mỗi đoạn, mỗi bảng cách nhau một dòng trống để doc() đọc như tệp .md."""
    with zipfile.ZipFile(duong_dan) as z:
        phan = {x: ElementTree.fromstring(z.read(f"word/{x}.xml")) for x in ("document", "styles", "footnotes", "endnotes")
                if f"word/{x}.xml" in z.namelist()}
    kieu = {k.get(W + "styleId"): k for k in phan["styles"].iter(W + "style")} if "styles" in phan else {}

    def gia_tri(cha, duong):
        x = cha.find("/".join(W + d for d in duong.split("/"))) if cha is not None else None
        return x.get(W + "val") if x is not None else None

    def cap(p):
        muc, ma, da_qua = gia_tri(p, "pPr/outlineLvl"), gia_tri(p, "pPr/pStyle"), set()
        while muc is None and ma in kieu and ma not in da_qua:
            da_qua.add(ma)
            muc, ma = gia_tri(kieu[ma], "pPr/outlineLvl"), gia_tri(kieu[ma], "basedOn")
        return int(muc or 9)

    def chu(nut):
        if nut.tag in BO_QUA:
            return ""
        if nut.tag == W + "t":
            return nut.text or ""
        if nut.tag in (W + "tab", W + "br", W + "cr"):
            return " "
        return "-" if nut.tag == W + "noBreakHyphen" else "".join(map(chu, nut))

    def khoi(cha):
        for x in cha:
            if x.tag == W + "p":
                c = " ".join(chu(x).split())
                if (gia_tri(kieu.get(gia_tri(x, "pPr/pStyle")), "name") or "").lower().startswith(("toc ", "table of figures")) or not c:
                    continue  # mục lục chép lại tiêu đề
                yield "# " + c if cap(x) < 9 else "> " + c if c[0] in "#|`~!" else c
            elif x.tag == W + "tbl":
                yield "\n".join("| " + " | ".join(" ".join(" ".join(map(chu, o.findall(W + "p"))).replace("|", "/").split()) for o in h.iter(W + "tc")) + " |"
                                for h in x.iter(W + "tr"))
            elif x.tag in (W + "sdt", W + "sdtContent"):
                yield from khoi(x)

    ra = list(khoi(phan["document"].find(W + "body")))
    for x, ten in (("footnotes", "Chú thích cuối trang"), ("endnotes", "Chú thích cuối bài")):
        rieng = [c for n in phan.get(x, ()) if not n.get(W + "type") for c in khoi(n)]
        ra += ["# " + ten] * bool(rieng) + rieng
    dem_nut = Counter(x.tag.rsplit("}", 1)[-1] for x in phan["document"].iter())
    ghi = ["đầu trang, chân trang, ảnh và số do Word tự đánh (số chương, số ở danh mục tài liệu)"]
    return "\n\n".join(ra), ghi + [f"{dem_nut[the]} {ten}" for the, ten in CHUA_DOC if dem_nut[the]]


def doc_tep(duong_dan):
    """(chữ, [phần chưa đọc])"""
    duoi = os.path.splitext(duong_dan)[1].lower()
    if duoi == ".docx":
        try:
            return doc_docx(duong_dan)
        except (zipfile.BadZipFile, KeyError, ElementTree.ParseError):
            raise ValueError(f"{duong_dan}: không mở được như một tệp Word") from None
    if duoi not in (".md", ".markdown", ".txt", ".csv", ""):
        raise ValueError(f"{duong_dan}: chỉ đọc được .docx, Markdown và văn bản thuần")
    with open(duong_dan, encoding="utf-8-sig") as f:
        return f.read(), []


def main(argv):
    if argv == ["--selftest"]:
        return selftest()
    p = argparse.ArgumentParser(description="So bản gốc với bản sửa, nêu những chỗ ý nghĩa có thể đã đổi. Chỉ đọc.")
    p.add_argument("goc")
    p.add_argument("sua")
    p.add_argument("--so-lieu", help="tệp hoặc thư mục số liệu gốc (.md, .txt, .csv)")
    a = p.parse_args(argv)
    bo_qua = []
    try:
        if os.path.realpath(a.goc) == os.path.realpath(a.sua):
            raise ValueError("bản gốc và bản sửa là cùng một tệp")
        (goc, ghi_goc), (sua, ghi_sua), so_lieu = doc_tep(a.goc), doc_tep(a.sua), ""
        if not goc.strip() or not sua.strip():
            raise ValueError("một trong hai bản không có chữ nào")
        if a.so_lieu and os.path.isdir(a.so_lieu):
            for ten in sorted(os.listdir(a.so_lieu)):
                if ten.lower().endswith((".md", ".txt", ".csv")):
                    so_lieu += doc_tep(os.path.join(a.so_lieu, ten))[0] + "\n"
                else:
                    bo_qua.append(ten)
        elif a.so_lieu:
            so_lieu = doc_tep(a.so_lieu)[0]
    except UnicodeDecodeError:
        print("Chưa thể đối chiếu: có tệp không phải văn bản UTF-8.", file=sys.stderr)
        return 2
    except (OSError, ValueError) as e:
        print(f"Chưa thể đối chiếu: {e}.", file=sys.stderr)
        return 2
    if goc == sua:
        print("Hai bản giống hệt nhau ở phần chữ đọc được. Nếu tài liệu đã được sửa thì đây không phải bản gốc.")
        return 0
    kq = doi_chieu(goc, sua, so_lieu)
    kq.khong_kiem.extend(f"Tệp số liệu không đọc được: {ten}." for ten in bo_qua)
    kq.khong_kiem.extend(f"Chưa đọc trong {ten}: {'; '.join(ghi)}." for ten, ghi in (("bản gốc", ghi_goc), ("bản sửa", ghi_sua)) if ghi)
    print(bao_cao(kq, not (ghi_goc or ghi_sua)))
    return 0


# ---------- Tự kiểm ----------
def selftest():
    import contextlib
    import io
    import tempfile
    bang = "**Bảng 2.1. Mực nước theo ngày**\n\n| Ngày | Mực nước (cm) |\n|---|---|\n| 0 | 42 |\n| 5 | 37 |\n| 10 | 31 |\n\n"
    dau = "# 2.1. Mực nước\n\n" + bang
    loai = lambda kq: sorted({c.loai for c in kq.canh_bao})
    # số đo tác giả dùng để phân tích bị bỏ khỏi lời văn, dù bảng còn: phải nêu, và không xếp vào nhóm câu bỏ được
    goc = dau + "Sau 5 ngày, mực nước còn 37 cm. Sau 10 ngày, mực nước còn 31 cm. Bể vẫn cấp đủ nước cho vườn."
    kq = doi_chieu(goc, dau + "Sau 10 ngày, mực nước còn 31 cm. Bể vẫn cấp đủ nước cho vườn.")
    assert any(c.gia_tri == "37 cm" and "bảng của bản sửa còn" in c.ly_do for c in kq.canh_bao), kq
    assert not kq.bo_khong_hoi, kq.bo_khong_hoi
    # gộp số lặp mà vẫn đủ nghĩa: không nêu
    kq = doi_chieu("Nhóm đo ở hai bể trong 14 ngày. Đợt đo ở hai bể kéo dài 14 ngày. Bể Đông cạn 3 lần.",
                   "Nhóm đo ở hai bể trong 14 ngày. Bể Đông cạn 3 lần.")
    assert not kq.canh_bao and len(kq.bo_khong_hoi) == 1, kq
    # dời nguồn sang câu khác làm đứt liên hệ: nêu cả câu cũ và câu mới
    kq = doi_chieu("Cảm biến sai số 2 cm khi nước lặng [3]. Nhóm gắn cảm biến ở thành bể.",
                   "Cảm biến sai số 2 cm khi nước lặng. Nhóm gắn cảm biến ở thành bể [3].")
    assert loai(kq) == ["doi-nguon"] and "sai số" in kq.canh_bao[0].goc.chu and "thành bể" in kq.canh_bao[0].sua.chu, kq
    # chuyển nguồn vào tên bảng: nói nguồn đang ở đâu, không nói là mất
    kq = doi_chieu(dau + "Mực nước lấy từ sổ trực [4].", dau.replace("theo ngày**", "theo ngày [4]**") + "Mực nước lấy từ sổ trực.")
    assert [c.loai for c in kq.canh_bao] == ["dan-chieu-mat"] and "nay ở “**Bảng 2.1." in kq.canh_bao[0].ly_do, kq
    assert "Mực nước theo ngày [4]" in " ".join(kq.khong_kiem), kq.khong_kiem
    # gán việc cho nhóm khi bản gốc chỉ nói chưa thấy
    kq = doi_chieu("Mục tiêu 2 chưa được đánh giá vì chưa có lần đo lưu lượng nào.", "Mục tiêu 2 chưa được đánh giá vì nhóm chưa đo lưu lượng.")
    assert loai(kq) == ["gan-chua-lam"], kq
    # đọc tệp Word: tiêu đề, bảng, tham chiếu là trường, chữ sửa theo dõi, chú thích cuối trang, hộp văn bản
    w = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
    p = lambda chu, kieu="": f'<w:p>{f"<w:pPr><w:pStyle w:val=\"{kieu}\"/></w:pPr>" if kieu else ""}<w:r><w:t xml:space="preserve">{chu}</w:t></w:r></w:p>'
    than = (p("Mục lục 1", "TOC1") + p("Mực nước", "DeMuc") + '<w:p><w:r><w:t xml:space="preserve">Xem </w:t></w:r><w:r><w:instrText>REF b \\h</w:instrText></w:r>'
            '<w:r><w:t>Bảng 1</w:t></w:r><w:ins><w:r><w:t>, mực</w:t></w:r></w:ins><w:del><w:r><w:delText> cũ</w:delText></w:r></w:del>'
            '<w:r><w:tab/><w:t>nước {}</w:t></w:r><w:r><w:txbxContent>' + p("chữ trong hộp") + '</w:txbxContent></w:r></w:p>'
            '<w:tbl><w:tr><w:tc>' + p("Ngày") + '</w:tc><w:tc>' + p("Mực") + '</w:tc></w:tr><w:tr><w:tc>' + p("5") + '</w:tc><w:tc>' + p("37") + '</w:tc></w:tr></w:tbl>'
            + p("# không phải tiêu đề."))
    kieu = (f'<w:styles {w}><w:style w:type="paragraph" w:styleId="Goc"><w:name w:val="heading 1"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr></w:style>'
            '<w:style w:type="paragraph" w:styleId="DeMuc"><w:name w:val="De muc"/><w:basedOn w:val="Goc"/></w:style>'
            '<w:style w:type="paragraph" w:styleId="TOC1"><w:name w:val="toc 1"/></w:style></w:styles>')
    with tempfile.TemporaryDirectory() as t:
        tep = [os.path.join(t, x) for x in ("a.docx", "b.docx")]
        for duong_dan, so in zip(tep, ("còn 37 cm.", "đã giảm.")):
            with zipfile.ZipFile(duong_dan, "w") as z:
                z.writestr("word/document.xml", f"<w:document {w}><w:body>{than.format(so)}</w:body></w:document>")
                z.writestr("word/styles.xml", kieu)
                z.writestr("word/footnotes.xml", f'<w:footnotes {w}><w:footnote w:type="separator">{p("bỏ")}</w:footnote><w:footnote>{p("Theo sổ trực [4].")}</w:footnote></w:footnotes>')
        chu, ghi = doc_tep(tep[0])
        v = doc(chu)
        assert [(c.muc, c.chu) for c in v.cau] == [("Mực nước", "Xem Bảng 1, mực nước còn 37 cm."), ("Mực nước", "# không phải tiêu đề."),
                                                  ("Chú thích cuối trang", "Theo sổ trực [4].")], v.cau
        assert v.bang == [[["Ngày", "Mực"], ["5", "37"]]], v.bang
        assert any("hộp văn bản" in x for x in ghi) and any("sửa có theo dõi" in x for x in ghi), ghi
        kq = doi_chieu(chu, doc_tep(tep[1])[0])
        assert [c.gia_tri for c in kq.canh_bao] == ["37 cm"], kq
        truoc = [open(x, "rb").read() for x in tep]
        with contextlib.redirect_stdout(io.StringIO()) as man_hinh, contextlib.redirect_stderr(io.StringIO()):
            assert main(tep) == 0 and main([tep[0], tep[0]]) == 2 and main([tep[0], os.path.join(t, "khong-co.docx")]) == 2
        assert "dòng" not in man_hinh.getvalue().split("## Không kiểm được")[0], man_hinh.getvalue()  # Word không có số dòng để tra
        assert truoc == [open(x, "rb").read() for x in tep]  # chỉ đọc
    print("selftest ok")
    return 0


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    sys.exit(main(sys.argv[1:]))
