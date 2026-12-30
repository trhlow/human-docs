"""Quét văn bản tìm dấu hiệu văn AI theo SKILL.md. Dùng: python check.py [file...] (không có file thì đọc stdin).

Mỗi dòng của tệp là một đoạn. Ngoài các mẫu từ ngữ, máy quét còn đo nhịp câu (B6), tìm đoạn trùng nguyên văn (A7),
khoảng trắng sai (C9) và hai dạng tính sai phần trăm (E4).
"""
import re
import statistics
import sys

# (mã quy tắc, mẫu regex). Chỉ những gì bắt được bằng từ; lỗi nội dung phải đọc tay.
RULES = [
    ("A1", r"đóng vai trò (?:quan trọng|then chốt|cốt lõi|chủ chốt)|là minh chứng|bước ngoặt|mở ra (?:một )?kỷ nguyên|để lại dấu ấn|phản ánh xu hướng|góp phần (?:vào|quan trọng)|tạo tiền đề|khẳng định vị thế|ngày càng phát triển"),
    ("A1", r"đóng góp không nhỏ|mang lại giá trị (?:to lớn|đáng kể|thiết thực)|trong (?:thời đại|xu thế|kỷ nguyên) (?:số|công nghệ|hiện nay|ngày nay)"),
    ("A2", r", (?:qua đó cho thấy|từ đó góp phần|nhằm nâng cao|giúp tăng cường|thể hiện sự|mang lại giá trị)"),
    ("A3", r"các chuyên gia (?:cho rằng|nhận định)|nhiều nghiên cứu (?:chỉ ra|cho thấy)|được đánh giá cao|giới quan sát"),
    ("A4", r"gắn liền với"),
    ("A6", r"mặc dù còn (?:một số|nhiều) (?:thách thức|hạn chế)|bất chấp những khó khăn"),
    ("A7", r"(?:^|\. )(?:Tóm lại|Nhìn chung|Có thể nói|Như vậy có thể thấy|Có thể thấy rằng|Kết luận lại|Nói tóm lại|Suy cho cùng)\b"),
    # Đoạn kể trước phần sắp viết ngay dưới tiêu đề, tiểu kết mở bằng “Chương N đã trình bày”, câu giới thiệu chương sau.
    ("A7", r"^(?:Chương|Phần|Mục) này (?:sẽ )?(?:trình bày|giới thiệu|tóm tắt|mô tả|đặc tả|phân tích|tập trung|đi qua)\b"),
    # “Nội dung chương này gồm ba phần.”, câu dẫn ngược “Như đã mô tả ở trên”
    ("A7", r"^Nội dung (?:của )?(?:chương|phần|mục) này (?:gồm|bao gồm|được chia|chia thành)\b"),
    ("A7", r"(?:^|[.!?]\s)Như (?:đã|vừa) (?:mô tả|trình bày|nêu|đề cập|phân tích|giới thiệu) (?:ở|tại|trong) "
           r"(?:trên|phần trước|phần trên|chương trước|mục trước)\b"),
    # “Trong chương này, tác giả sẽ trình bày …”
    ("A7", r"^(?:Trong|Ở|Tại) (?:chương|phần|mục) này,? (?:(?:tác giả|em|nhóm|chúng tôi|báo cáo|đồ án) )?(?:sẽ )?"
           r"(?:trình bày|giới thiệu|tóm tắt|mô tả|đặc tả|phân tích|tập trung|đi qua)\b"),
    ("A7", r"^Chương \d+ đã (?:trình bày|xác định|giới thiệu|phân tích|mô tả)\b"),
    ("A7", r"(?:^|[.!?] )Chương \d+ (?:sẽ )?(?:trình bày|tóm tắt|giới thiệu|vận dụng|đi vào|mô tả)[^.!?]*\.\s*$"),
    ("A9", r"đáp ứng (?:được )?(?:các |mọi )?nhu cầu (?:thực tế|ngày càng)|giao diện thân thiện|thân thiện,? dễ sử dụng|nâng cao hiệu quả (?:quản lý|công việc|làm việc|hoạt động)|tiết kiệm (?:thời gian|chi phí) và (?:công sức|chi phí|thời gian)"),
    ("A8", r"nổi bật|vượt trội|hàng đầu|đột phá|toàn diện|liền mạch|mạnh mẽ|sôi động|tuyệt vời|nằm giữa lòng|cam kết mang đến"),
    ("B1", r"(?:^|\. )(?:Bên cạnh đó|Ngoài ra|Đặc biệt|Hơn nữa|Thêm vào đó|Mặt khác),|đáng chú ý|làm nổi bật|bức tranh|hành trình|hành trang|không ngừng|đa chiều|nâng tầm|trao quyền|khai phá"),
    ("B2", r"đóng vai trò (?:là|như)|được xem như|tự hào (?:có|sở hữu)"),
    ("B3", r"không chỉ\b.{1,80}?\bmà còn|không phải (?:là )?.{1,60}?\bmà là"),
    ("B3", r"\bKhông [^.!?]{1,30}\. Không [^.!?]{1,30}\. Chỉ\b|\bbớt [^,.]{1,25}, thêm "),
    ("B8", r"(?:^|[.!?] )(?:Vấn đề là|Điều đáng nói là|Điều thú vị là|Hãy cùng (?:tìm hiểu|khám phá)|Và đó (?:chính )?là điều|Đó mới là điều|Điểm mấu chốt là|Câu trả lời rất đơn giản)|(?:^|[.!?] )(?:Kết quả|Lý do|Điều tuyệt vời nhất|Bí quyết)\? |\bDù bạn là [^.]{1,40} hay\b"),
    ("B9", r"một cách (?:hiệu quả|toàn diện|tối ưu|linh hoạt|nhanh chóng|chính xác|dễ dàng|mạnh mẽ|bền vững|liền mạch|tối đa)|tối ưu ho[áa]|nâng cao trải nghiệm|giá trị tinh thần|bài học quý báu"),
    ("B10", r"(?<!giờ )\b\d+\s*(?:–|-|đến|tới)\s*\d+\s*(?:phút|giờ|ngày|tuần|tháng)\b"),
    ("C1", r"—"),
    ("C5", r"^\s*[-*•]\s*\*\*[^*]{1,40}\*\*"),
    ("C6", r"^\s*(?:#+\s*|[-*]\s*)[\U0001F300-\U0001FAFF☀-➿]"),
    ("C8", r"[\u200b\u200c\u200d\ufeff\u00ad\u2060]"),
    ("C9", r"(?<=\w) +[,;:!?](?=\s|$)"),
    ("D1", r"chắc chắn rồi|dưới đây là|hy vọng (?:điều này|thông tin này)|bạn có muốn|hãy cho tôi biết|bạn hoàn toàn đúng|nếu bạn (?:muốn|cần),? (?:tôi|mình) có thể|đây là phiên bản (?:đã )?(?:sửa|chỉnh)"),
    ("D2", r"thông tin (?:cụ thể )?còn hạn chế|chưa được công bố rộng rãi|dựa trên thông tin hiện có|cần lưu ý rằng|điều quan trọng là|không nên nhầm lẫn|nên được (?:hiểu|xem|coi|trình bày) (?:là|như) [^.]{1,60} thay vì|không đủ để (?:khẳng định|kết luận)"),
    ("D3", r"<(?:Họ|Tên|Mã|Lớp|Ngày|Nhập|Điền|Ghi)[^<>]{0,40}>|\[(?:Điền|Insert|Describe|Company Name)[^\]]*\]|\(nếu có\)|\b20\d\d-XX-XX\b|INSERT_\w+|example\.com/\w|\{first_name\}|[Cc]hờ tác giả (?:bổ sung|xác nhận|cung cấp|trả lời)|\{(?:cite|ref):[^{}]*\}"),
    ("D4", r"mô hình ngôn ngữ|với tư cách (?:là )?một (?:mô hình|trợ lý) AI"),
    ("D5", r"tinh chỉnh (?:để|nhằm)|đảm bảo tính (?:mạch lạc|nhất quán|rõ ràng)"),
    ("E1", r"utm_source=|contentReference\[oaicite|\[cite: ?\d+\]"),
    # R7: dẫn mục, hình, bảng trong ngoặc chen vào câu (kể cả ngoặc hỗn hợp "(tính lũy đẳng, mục 2.2.1)"); tên bảng, hình
    # mang ngày tháng (thời điểm đo thuộc đoạn mô tả); mục kể lại bố cục các chương.
    ("R7", r"\((?:[^()]{0,60}?[,;]\s*)?(?:xem(?:\s+thêm)?\s+|tham khảo\s+|(?:như\s+)?(?:được\s+)?(?:minh họa|thể hiện|trình bày|mô tả|nêu|liệt kê)"
           r"\s+(?:ở|tại|trong)\s+)?(?:mục|hình|bảng|chương|phụ lục)\s+(?:PL\.)?(?:\d+(?:\.\d+)*|[A-Z]\b)[^()]{0,30}\)"),
    # Ngày: có năm, có chữ “ngày” đứng trước, hay viết bằng chữ “8 tháng 12”. “17/17 tình huống”, “6/6” là phép đếm;
    # “phiên bản 2.9.10” là số phiên bản: ngày viết bằng dấu chấm phải có năm 4 chữ số và không đứng sau “phiên bản”, “v”.
    ("R7", r"^(?:Bảng|Hình)\s+(?:PL\.)?\d+(?:\.\d+)*[.:]\s.*?(?:\bngày\s+\d{1,2}[/.-]\d{1,2}\b"
           r"|(?<!bản )(?<!version )(?<![vV])\b\d{1,2}(?:[/-]\d{1,2}[/-](?:\d{4}|\d{2})|\.\d{1,2}\.\d{4})\b"
           r"|\b\d{1,2}\s+tháng\s+\d{1,2}\b|\btháng\s+\d{1,2}[/.-]\d{4}\b)"),
    # Ngày không năm ở cuối tên bảng (“Kết quả kiểm thử 08/12”): ngày, tháng hợp lệ có số 0 đứng đầu hay
    # ngày từ 10, không phải phép đếm (“17/17”, “6/6”, “10/10 màn hình”). Câu mở đầu bằng ngày (“Ngày 08/12, ...”) kể
    # theo nhật ký: đánh dấu để người biên tập xem, không tự xóa.
    ("R7", r"^(?:Bảng|Hình)\s+(?:PL\.)?\d+(?:\.\d+)*[.:]\s.*?(?<![\d/.])(?:0[1-9]|[12]\d|3[01])/(?:0[1-9]|1[0-2])(?![\d/])"
           r"(?!\s+(?:tình huống|câu|bước|máy|thí sinh|màn hình|lần|người|phần|ca|kiểm thử)\b)"),
    ("R7", r"(?:^|[.!?]\s)(?:Ngày|Sáng|Chiều|Tối) \d{1,2}[/.-]\d{1,2}(?:[/.-]\d{2,4})?,"),
    # Nhiều mốc ngày trong một câu (“tính đến 08/12, sau ngày 25/11 và ngày 07/11”) là kể theo nhật ký.
    # Khoảng “22/10–27/10”, “từ 22/10 đến 27/10” tính một mốc; phép đếm “17/17”, “6/6”, “10/10 màn hình” không là ngày.
    ("R7", MANY_DATES := r"[^.!?|]*" + (DATE := r"(?<![\d/–-])" + "".join(f"(?<!\\d {w} )(?<!\\d {w} ngày )" for w in ("đến", "tới", "–", "-"))
                                  # hai chữ số, hoặc một chữ số khi có chữ “ngày” đứng trước (“6/6” là phép đếm); năm có thể có
                                  + r"(?:(?:0[1-9]|[12]\d|3[01])/(?:0[1-9]|1[0-2])|(?<=[Nn]gày )(?:0?[1-9]|[12]\d|3[01])/(?:0?[1-9]|1[0-2]))"
                                  r"(?:/\d{4})?(?![\d/])"
                                  r"(?!\s+(?:tình huống|câu|bước|máy|thí sinh|màn hình|lần|người|phần|ca|kiểm thử)\b)")
           + r"[^.!?|]*?" + DATE),  # không vượt qua ô bảng
    ("R7", r"^\s*(?:\d+\.\s*)?Bố cục (?:của )?(?:báo cáo|đồ án|khóa luận|luận văn)\b"),
    ("E3", r"truy cập (?:ngày |lúc )?\d{1,2}[/.-]\d{1,2}[/.-]\d{4}|ngày truy cập|\bAccessed:? \w+\.? \d|\bRetrieved \w+ \d{1,2}, \d{4}"),
]
PATTERNS = [(code, re.compile(rx, re.IGNORECASE)) for code, rx in RULES]
# Ngoặc chỉ chứa dẫn chiếu (“(Bảng 4.1)”, “(xem mục 4.3)”, “(Bảng 4.1 và Hình 4.2)”) là hợp lệ. Từ MANY_REFS ngoặc như vậy
# trong một đoạn mới báo để đọc lại: ngưỡng do Human Docs chọn, không phải quy định học thuật hay kết quả thực nghiệm.
_REF = r"(?:mục|hình|bảng|chương|phụ lục)\s+(?:PL\.)?(?:\d+(?:\.\d+)*|[A-Z])"
PURE_REF = re.compile(r"\((?:(?:xem(?:\s+thêm)?|tham khảo|(?:như\s+)?(?:được\s+)?(?:minh họa|thể hiện|trình bày|mô tả|nêu|liệt kê)"
                      r"\s+(?:ở|tại|trong))\s+)?" + _REF + r"(?:\s*(?:,|và)\s*" + _REF + r")*\)", re.IGNORECASE)
MANY_REFS = 3
# Câu kế hoạch được giữ nhiều mốc ngày. “nếu” chỉ tính khi đi với hạn “trước ngày ...”.
PLAN = re.compile(r"dự kiến|kế hoạch|thời hạn|hạn chót|chậm nhất|muộn nhất|(?:\bnếu\b|với điều kiện).*\btrước (?:ngày )?(?=\d)", re.IGNORECASE)
UPPER = "A-ZĐÀÁÂÃÈÉÊÌÍÒÓÔÕÙÚĂƠƯẠ-Ỹ"


def _allowed_r7(line, rx, m):
    if PURE_REF.fullmatch(m.group(0)):
        return len(PURE_REF.findall(line)) < MANY_REFS
    if rx.pattern != MANY_DATES:
        return False
    start = max(line.rfind(c, 0, m.start()) for c in ".!?|") + 1
    return bool(PLAN.search(re.match(r"[^.!?|]*", line[start:]).group(0)))


def scan(lines):
    """Trả về [(số dòng, mã quy tắc, đoạn khớp)]."""
    hits = []
    for no, line in enumerate(lines, 1):
        for code, rx in PATTERNS:
            for m in rx.finditer(line):
                if code != "R7" or not _allowed_r7(line, rx, m):
                    hits.append((no, code, m.group(0)))
    return hits


def repeats(lines, cells=None):
    """A7: đoạn từ 40 ký tự lặp nguyên văn, hoặc câu ngắn từ 4 từ lặp ở đoạn ngay sau (thường là dán trùng); C9: hai dấu
    cách liền nhau giữa chữ, trừ khối mã. cells: {số dòng: mã ô bảng}; chỉ so đoạn cùng chỗ (văn xuôi với văn xuôi, cùng
    một ô), vì hai ô khác nhau cùng chữ (hai ca kiểm thử cùng kết quả) không phải dán trùng."""
    cells = cells or {}
    out, seen, fence, prev = [], {}, False, ("", 0, None)
    for no, par in enumerate(lines, 1):
        if par.lstrip().startswith("```"):
            fence = not fence
            continue
        key = " ".join(par.split())
        if key.startswith(("<", "|", "#")):  # dòng HTML, hàng bảng, tiêu đề Markdown hay lặp có chủ ý
            continue
        box = cells.get(no)
        if len(key) >= 40 and (box, key) in seen:
            out.append(("A7", f"dòng {no} trùng nguyên văn dòng {seen[box, key]}: {key[:50]!r}"))
        elif key and (key, box) == (prev[0], prev[2]) and len(key.split()) >= 4 and key[-1] in ".!?":
            out.append(("A7", f"dòng {no} lặp nguyên văn đoạn ngay trước (dòng {prev[1]}): {key[:50]!r}"))
        if len(key) >= 40:
            seen.setdefault((box, key), no)
        if key:
            prev = (key, no, box)
        if not fence and "`" not in par and re.search(r"\S  +\S", par.strip()):
            out.append(("C9", f"dòng {no}: hai dấu cách liền nhau: {par.strip()[:50]!r}"))
    return out


def variants(lines):
    """B5: cùng một thuật ngữ viết hoa kiểu khác nhau trong một bài (PostgreSQL và PostgreSQl). Chỉ xét chữ có chữ hoa
    ở giữa (tên công nghệ); bỏ qua khác biệt ở chữ đầu (đầu câu), chữ in hoa toàn bộ và chữ viết thường toàn bộ."""
    forms = {}
    for no, par in enumerate(lines, 1):
        for w in re.findall(r"(?<![\w.])[A-Za-z][A-Za-z0-9]{3,}(?!\w|\.\w)", par):  # MySql.Data là tên gói, không phải tên sản phẩm
            if not w.isupper() and not w.islower():  # in hoa toàn bộ là tiêu đề; viết thường là đường dẫn, lệnh, mã
                forms.setdefault(w.lower(), {}).setdefault(w[0].upper() + w[1:], no)
    out = []
    for group in forms.values():
        if len(group) > 1 and any(any(ch.isupper() for ch in w[1:]) for w in group):
            out.append(("B5", "cùng một thuật ngữ viết nhiều cách: " + ", ".join(f"{w!r} (dòng {n})" for w, n in group.items())))
    return out


def extras(lines, cells=None):
    """Mọi phép kiểm theo đoạn ngoài scan(); check_docx gọi hàm này để không sót phép nào. cells: xem repeats()."""
    return rhythm(lines) + numbers(lines) + repeats(lines, cells) + variants(lines)


def sentences(par):
    return [s for s in re.split(rf"(?<=[.!?])\s+(?=[{UPPER}\"“(])", par.strip()) if len(s.split()) >= 3]


def rhythm(lines):
    """B6: đoạn từ 5 câu mà câu dài đều nhau (độ lệch chuẩn dưới 25 % độ dài trung bình), hoặc 3 câu liền nhau mở
    cùng một từ. Ngưỡng 25 % là mặc định của skill; chưa đo tỷ lệ báo nhầm trên văn người viết."""
    out = []
    for no, par in enumerate(lines, 1):
        ss = sentences(par)
        if len(ss) >= 5:
            n = [len(s.split()) for s in ss]
            if statistics.pstdev(n) < 0.25 * statistics.mean(n):
                out.append(("B6", f"dòng {no}: {len(ss)} câu dài đều nhau ({min(n)}–{max(n)} từ): {par[:50]!r}"))
        first = [s.split()[0].strip("“\"(").lower() for s in ss]
        for k in range(len(first) - 2):
            if first[k] == first[k + 1] == first[k + 2] and len(first[k]) > 1:
                out.append(("B6", f"dòng {no}: 3 câu liền nhau cùng mở bằng {first[k]!r}: {par[:50]!r}"))
                break
    return out


NUM = r"(\d+(?:,\d+)?)"
ANCHOR = re.compile(rf"\btừ {NUM} ?% (?:xuống(?: còn)?|lên|thành) {NUM} ?%", re.IGNORECASE)
CLAIM = re.compile(rf"{NUM} ?(%|điểm phần trăm)", re.IGNORECASE)
# Phần câu sau "từ X% xuống Y%" dừng ở hết câu hoặc ở chỗ chuyển sang chỉ số khác.
REST_END = re.compile(r"[.!?;|](?!\d)|\b(?:trong khi|còn|nhưng)\b", re.IGNORECASE)  # "|": hết ô bảng Markdown
DOWN = r"giảm|hạ"
UP = r"tăng"
BEFORE = re.compile(rf"\b({DOWN}|{UP})\b\W*(?:\w+\W+){{0,2}}$", re.IGNORECASE)
AFTER = re.compile(rf"^\W*(?:so với|({DOWN}|{UP})\b)", re.IGNORECASE)
# "10 trong 20 sinh viên ..., đạt 80%", "3/4 ca (75%)": tỷ lệ phải bằng X chia Y. "đạt" chỉ tính khi đứng ngay sau dấu
# phẩy, vì "độ phủ mã đạt 80%" là chỉ số khác.
FRACTION = re.compile(r"(?<![\d/])(\d+) ?(?:trong|trên) (?:tổng số |số )?(\d+)\b|(?<![\d/])(\d+)/(\d+)\b(?!/)", re.IGNORECASE)
SHARE = re.compile(r"(?:\(|\btức(?: là)?|\btương đương(?: với)?|\bt[ỷỉ] lệ(?: là)?|\bchiếm|, ?đạt)\s*$", re.IGNORECASE)


def numbers(lines):
    """E4: sau "từ X% xuống Y%", mỗi số được câu gọi là mức thay đổi (có "giảm", "tăng" ngay trước, hoặc "so với" ngay
    sau) phải đúng chiều và đúng đơn vị: Z điểm phần trăm bằng hiệu số, Z% bằng hiệu số chia X. Số không có dấu hiệu đó
    có thể là chỉ số khác nên bỏ qua; việc đối chiếu chúng thuộc R2.
    shortcut: chỉ bắt đúng dạng câu này, mọi phép tính khác vẫn phải tính lại tay."""
    out = []
    for no, par in enumerate(lines, 1):
        for m in ANCHOR.finditer(par):
            x, y = (float(g.replace(",", ".")) for g in m.groups())
            diff, rel = abs(x - y), (abs(x - y) / x * 100 if x else None)
            rest = par[m.end():]
            stop = REST_END.search(rest)
            rest = rest[:stop.start()] if stop else rest
            prev = 0
            for c in CLAIM.finditer(rest):
                before, after = BEFORE.search(rest[prev:c.start()]), AFTER.search(rest[c.end():])
                prev = c.end()
                if not (before or after):
                    continue
                z, unit = float(c.group(1).replace(",", ".")), c.group(2)
                word = (before and before.group(1)) or (after and after.group(1))
                where = f"dòng {no}: {m.group(0) + rest[:c.end()]!r}"
                if word and x != y and bool(re.fullmatch(DOWN, word, re.IGNORECASE)) != (y < x):
                    out.append(("E4", f"{where}: từ {x:g} % đến {y:g} % là {'giảm' if y < x else 'tăng'}, câu ghi {word!r}"))
                elif unit != "%":
                    if abs(z - diff) > 0.05:
                        out.append(("E4", f"{where}: là {diff:g} điểm phần trăm, không phải {z:g}"))
                elif rel is None:
                    out.append(("E4", f"{where}: từ 0 % không tính được tỷ lệ, ghi {diff:g} điểm phần trăm"))
                elif abs(z - rel) > 0.5:
                    out.append(("E4", f"{where}: là {rel:.3g} % so với ban đầu ({diff:g} điểm phần trăm), không phải {z:g} %"))
        for m in FRACTION.finditer(par):
            x, y = (int(g) for g in (m.group(1, 2) if m.group(1) else m.group(3, 4)))
            if not 0 < x <= y:
                continue  # ngày tháng như 21/12
            rest = par[m.end():]
            stop = REST_END.search(rest)
            rest = rest[:stop.start()] if stop else rest
            c = next((c for c in CLAIM.finditer(rest) if c.group(2) == "%" and SHARE.search(rest[:c.start()])), None)
            if c and abs(float(c.group(1).replace(",", ".")) - x / y * 100) > 0.5:
                out.append(("E4", f"dòng {no}: {x} trên {y} là {x / y * 100:.3g} %, không phải {c.group(1)} %: {(m.group(0) + rest[:c.end()])!r}"))
    return out


def selftest():
    assert scan(["Hệ thống đóng vai trò quan trọng."])[0][1] == "A1"
    assert scan(["Nó không chỉ nhanh mà còn rẻ."])[0][1] == "B3"
    assert scan(["Ngày thi — hôm qua."])[0][1] == "C1"
    assert scan(["tr. 3–4, đối tượng – quan hệ"]) == []  # gạch nối ngắn hợp lệ
    assert scan(["Hệ thống là máy chủ ASP.NET Core."]) == []
    assert scan(["Kết quả? Nhanh hơn hẳn."])[0][1] == "B8"
    assert scan(["Xử lý dữ liệu một cách hiệu quả."])[0][1] == "B9"
    assert scan(["Mất khoảng 5–10 phút."])[0][1] == "B10"
    assert scan(["a\u200bb"])[0][1] == "C8"
    assert scan(["V\u1edbi t\u01b0 c\u00e1ch l\u00e0 m\u1ed9t m\u00f4 h\u00ecnh AI, t\u00f4i kh\u00f4ng bi\u1ebft."])[0][1] == "D4"
    assert scan(["[3] Vercel, skills. github.com/vercel-labs/skills, truy c\u1eadp 26/11/2026."])[0][1] == "E3"
    assert scan(["[4] A. Author, Title. Accessed: Nov. 26, 2026."])[0][1] == "E3"
    assert scan(["[5] Ch\u00ednh ph\u1ee7, Ngh\u1ecb \u0111\u1ecbnh 30/2020/N\u0110-CP, ng\u00e0y 05/3/2020."]) == []
    even = " ".join(["Máy chủ ghi lại câu trả lời của thí sinh sau mỗi lần gõ phím."] * 5)
    assert [c for c, _ in rhythm([even])] == ["B6", "B6"]
    varied = ("Máy chủ ghi câu trả lời. Khi thí sinh tải lại trang, trình duyệt đọc lại bài đã lưu và mở đúng phần đang làm. "
              "Thí sinh không thấy gì khác. Giám thị thì thấy trạng thái trực tuyến đổi trong vài giây trên trang theo dõi phòng thi. "
              "Hết giờ, bài được nộp.")
    assert rhythm([varied]) == [], rhythm([varied])
    assert [c for c, _ in numbers(["Tỷ lệ lỗi giảm từ 10% xuống 8%, tương đương mức giảm 50%."])] == ["E4"]
    assert numbers(["Tỷ lệ lỗi giảm từ 10% xuống 8%, tức giảm 2 điểm phần trăm (20% so với ban đầu)."]) == []
    five = {"giảm 50%.": 1, "giảm 2%.": 1, "giảm 20 điểm phần trăm.": 1, "giảm 20%.": 0, "giảm 2 điểm phần trăm.": 0}
    five.update({"tăng 20%.": 1, "giảm 2 điểm phần trăm (50% so với ban đầu).": 1,
                 "trong khi tỷ lệ bỏ cuộc là 3%.": 0, "trong khi tỷ lệ bỏ cuộc giảm 3%.": 0,
                 "tức giảm 2 điểm phần trăm (20% so với ban đầu).": 0})
    assert len(numbers(["Từ 0% lên 5%, tăng 5%."])) == 1  # từ 0 % không có tỷ lệ
    assert numbers(["Từ 0% lên 5%, tăng 5 điểm phần trăm."]) == []
    for tail, want in five.items():
        assert len(numbers([f"Từ 10% xuống 8%, {tail}"])) == want, tail
    assert numbers(["Độ phủ tăng từ 62,5 % lên 75 %, tăng 20 % so với trước."]) == []
    # Tỷ lệ từ phép đếm.
    assert len(numbers(["10 trong 20 sinh viên hoàn thành, đạt 80%."])) == 1
    assert len(numbers(["3/4 ca kiểm thử đạt, tức 70%."])) == 1
    assert numbers(["15/20 ca kiểm thử đạt (75%)."]) == []
    assert numbers(["10 trong 20 sinh viên hoàn thành, độ phủ mã đạt 80%."]) == []  # chỉ số khác
    assert numbers(["Ngày 21/12 hệ thống chạy ổn định, đạt 80% mục tiêu."]) == []  # ngày tháng
    assert scan(["Hệ thống đáp ứng nhu cầu thực tế, giao diện thân thiện, dễ sử dụng."])[0][1] == "A9"
    assert scan(["Người dùng đăng nhập , rồi chọn kỳ thi ."])[0][1] == "C9"
    assert scan(["Mở tệp .docx bằng Word; dùng ASP.NET Core. Ví dụ: một dòng."]) == []
    assert scan(["Sinh viên: <Họ và tên sinh viên>"])[0][1] == "D3"
    assert scan(["Trọng số chọn theo thử nghiệm. Chờ tác giả bổ sung lý do."])[0][1] == "D3"
    assert scan(["Theo {cite:nguyen-2020}, hệ thống chạy."])[0][1] == "D3"  # khóa chưa được thay bằng trích dẫn
    # A7: đoạn giới thiệu dưới tiêu đề và câu nối sang chương sau; câu đầu mục có thông tin thì không báo.
    a7 = lambda line: [h for _, c, h in scan([line]) if c == "A7"]
    for line in ("Chương này giới thiệu bài toán mà trung tâm đặt ra.", "Phần này đặc tả tám use case quan trọng nhất.",
                 "Chương 3 đã trình bày quá trình hiện thực hệ thống. Yêu cầu được đặc tả qua tám use case.",
                 "Hệ thống chạy đúng khi kênh bị đứt. Chương 4 trình bày kết quả và các số liệu kiểm thử."):
        assert len(a7(line)) == 1, line
    for line in ("Tám use case được chia thành ba nhóm.", "Mục 3.5.5 trình bày cách chọn trọng số.",
                 "Chương 2 trình bày cơ sở lý thuyết, còn bảng dưới tóm tắt yêu cầu và mục 1.2 nêu phạm vi đề tài"):
        assert a7(line) == [], line
    # R7: dẫn chiếu trong ngoặc ở đầu, giữa, cuối câu, nhiều ngoặc một đoạn, ngoặc hỗn hợp, ô bảng; tên bảng có ngày.
    r7 = lambda line: [h for _, c, h in scan([line]) if c == "R7"]
    assert len(r7("(Hình 4.1) Thí sinh nhập mã PIN. Màn hình (Hình 4.2) hiện phần thi. Listening khóa (Bảng 4.3).")) == 3
    assert r7("Gửi lại không tạo bản ghi mới (tính lũy đẳng, mục 2.2.1).") == ["(tính lũy đẳng, mục 2.2.1)"]
    assert r7("Đạt, xem mục 4.3") == [] and r7("Đạt (mục 4.3)") == []  # ô bảng: một dẫn chiếu là hợp lệ
    assert r7("Lỗi tìm thấy ở hai phòng (11 máy, 2 giám thị).") == [] and r7("Theo [3], hệ thống chạy (2026).") == []
    assert len(r7("Bảng 4.6. Lỗi phát hiện ngày 26/10/2026")) == 1 and r7("Bảng 4.6. Lỗi phát hiện trong lần thi thử đầu") == []
    assert len(r7("5. Bố cục báo cáo")) == 1 and r7("Thí sinh nhập mã. Kết quả ghi ở bảng dưới.") == []
    # “xem thêm”, phụ lục đánh chữ, ngày có gạch nối hay viết bằng chữ; phép đếm “17/17”, “6/6” không là ngày.
    for line in ("Bảng 4.2. Kết quả kiểm thử ngày 08-12-2026",
                 "Bảng 4.2. Kết quả kiểm thử ngày 8 tháng 12 năm 2026", "Bảng 4.2. Kết quả kiểm thử 08/12/2026"):
        assert len(r7(line)) == 1, line
    # Các câu trước đây lọt.
    for line in ("Trong chương này, tác giả sẽ trình bày các kết quả.", "Phần này sẽ giới thiệu phương pháp kiểm thử."):
        assert len(a7(line)) == 1, line
    assert a7("Trong chương này có ba bảng kết quả.") == []
    for line in ("Bảng 4.5. Kết quả kiểm thử 08/12",):
        assert len(r7(line)) == 1, line
    assert len(r7("Lần thi thử ngày 25/11 đạt 17/17. Ngày 08/12, hệ thống được kiểm thử lại.")) == 1
    for line in ("Bảng 4.4. Đạt 10/10 màn hình", "Bảng 4.4. Kết quả 16/16 tình huống", "Ngày thi có ba ca."):
        assert r7(line) == [], line
    # Ba câu còn lọt; đối chứng phép đếm và khoảng ngày của bảng kế hoạch.
    assert len(a7("Nội dung chương này gồm ba phần.")) == 1 and len(a7("Như đã mô tả ở trên, hệ thống có ba vai trò.")) == 1
    assert r7("Như đã mô tả ở trên (tham khảo Hình 4.1).") == []
    # Dẫn chiếu trong ngoặc hợp lệ, kể cả hai ngoặc một đoạn; ngoặc trộn nội dung vẫn báo.
    for line in ("Đã ghi nhận (xem thêm mục 4.3).", "Kết quả (Phụ lục A).", "Thí sinh đăng nhập bằng phiếu (như minh họa ở Hình 4.1).",
                 "Thời gian tìm sách được tính từ lúc bạn đọc bấm nút đến khi danh sách hiện ra (Bảng 4.1).",
                 "Thời gian tìm sách được tính từ lúc bấm nút tìm đến khi danh sách hiện ra (Bảng 4.1).",
                 "Trung vị là 180 ms (Bảng 4.1), p95 là 412 ms (Bảng 4.1 và Hình 4.2)."):
        assert r7(line) == [], line
    assert len(r7("Kết quả ổn định (Bảng 4.1, máy đã tắt mạng).")) == 1
    # Câu kế hoạch có hạn, điều kiện thì giữ đủ ngày. “nếu” không kèm hạn, hay từ kế hoạch ở câu khác, không được miễn.
    for line in ("Phần gia hạn mới làm được một nửa, dự kiến xong ngày 10/12/2026 nếu bên kho gửi đủ danh sách mã sách trước ngày 02/12/2026.",
                 "Phần gia hạn xong ngày 10/12/2026 nếu kho gửi danh sách trước ngày 02/12/2026.",
                 "Thử ngày 25/11, sửa ngày 02/12, thử lại ngày 07/12 và bàn giao ngày 10/12 theo kế hoạch."):
        assert r7(line) == [], line
    for line in ("Nếu tính cả lần thử ngày 25/11 và ngày 07/11 thì còn một lỗi.",
                 "Nếu mất mạng thì phiếu được giữ lại. Kết quả tính đến 08/12, sau ngày 25/11.",
                 "Kết quả tính đến 08/12, sau ngày 25/11. Phần gia hạn dự kiến xong trong tháng sau."):
        assert len(r7(line)) == 1, line
    assert len(r7("Kết quả tính đến 08/12, sau ngày 25/11 và ngày 07/11.")) == 1
    assert len(r7("Lỗi được sửa từ 02/11 đến 07/11, rồi kiểm thử lại vào 25/11.")) == 1  # khoảng ngày cộng một sự kiện riêng
    # Giới hạn đã biết, ghi lại chứ không mở rộng luật: hai câu đầu còn lọt, hai câu sau bị báo oan.
    assert not r7("Thử vào các ngày 2/11, 7/11 và 8/12.") and not r7("Thử ngày 2/11/2026, 7/11/2026 và 8/12/2026.")
    assert r7("Có 10/10 phiếu hợp lệ và 11/12 bài đạt.") and r7("Thử từ 22/10 đến hết ngày 27/10.")
    # Ngày một chữ số, ngày có năm; khoảng ngày có dấu cách quanh gạch
    for line in ("Thử ngày 2/11, ngày 7/11 và ngày 8/12.", "Thử ngày 22/10/2026, 07/11/2026 và 25/11/2026."):
        assert len(r7(line)) == 1, line
    for line in ("Thử trong khoảng 22/10 – 27/10.", "Thử trong khoảng 22/10 - 27/10.", "Thử từ ngày 2/11 đến ngày 7/11.",
                 "Thử từ 22/10/2026 đến 27/10/2026.", "Đạt 6/6 bước, 5/6 màn hình và 17/17 tình huống."):
        assert r7(line) == [], line
    for line in ("Đạt 17/17 tình huống và 6/6 bước.", "Cả 10/10 màn hình và 12/12 thí sinh nhận lệnh.",
                 "Sprint 3|22/10–27/10|Kiểm thử tải", "Thử từ 22/10 đến 27/10.", "Thử từ ngày 22/10 đến ngày 27/10.", "9|07/12–13/12|Dự phòng cho yêu cầu ngày 29/10", "Nội dung chính của hệ thống là chấm điểm."):
        assert r7(line) == [] and a7(line) == [], line
    for line in ("Bảng 4.4. Kết quả 17/17 tình huống thi thử", "Bảng 4.5. Đạt 6/6 tình huống", "Đã thử (hình ảnh minh họa).",
                 "Bảng 4.2. Kết quả trên phiên bản 2.9.10", "Bảng 4.2. Kết quả trên phiên bản 1.2.2026", "Bảng 4.2. Kết quả bản v2.9.10"):
        assert r7(line) == [], line
    # Có cả phiên bản lẫn ngày đo thì vẫn báo ngày đo.
    for line in ("Bảng 4.2. Kết quả phiên bản 2.9.10 ngày 08/12/2026", "Bảng 4.2. Kết quả đo 02.09.2026"):
        assert len(r7(line)) == 1, line
    dup = "Hệ thống đã xử lý 90 yêu cầu trong buổi thử ngày 20/12."
    assert [c for c, _ in repeats([dup, dup])] == ["A7"]
    assert [c for c, _ in repeats(["Mã  nguồn nằm trong thư mục src."])] == ["C9"]
    terms = ["Dùng PostgreSQL 16.", "Cài PostgreSQL trên máy chủ.", "Kết nối PostgreSQl qua cổng 5432."]
    assert [c for c, _ in extras(terms)] == ["B5"]  # cách viết khác của cùng thuật ngữ
    assert variants(["Hệ thống chạy.", "hệ thống chạy.", "POSTGRESQL", "PostgreSQL", "CHƯƠNG 1", "Chương 2",
                     "github.com/trhlow", "GitHub", "pip install pymupdf", "PyMuPDF"]) == []
    short = "Hệ thống đã xử lý 90 yêu cầu."  # dưới 40 ký tự nhưng liền nhau: dán trùng
    assert [c for c, _ in repeats([short, "", short])] == ["A7"]
    assert repeats([short, "Đoạn khác ở giữa.", short]) == [] and repeats(["Đạt", "Đạt"]) == []
    # Ô bảng: hai ô khác nhau cùng chữ không phải dán trùng; cùng một ô thì có; C9 vẫn kiểm trong ô.
    case = "Hệ thống từ chối truy cập khi mật khẩu hết hạn."
    assert repeats([case, case], cells={1: "ô 1", 2: "ô 2"}) == []
    assert [c for c, _ in repeats([case, case], cells={1: "ô 1", 2: "ô 1"})] == ["A7"]
    assert [c for c, _ in repeats(["Mật  khẩu hết hạn."], cells={1: "ô 1"})] == ["C9"]
    assert repeats(["```", "x = 1  # chú thích", "```", "Đoạn ngắn.", "Đoạn ngắn."]) == []
    assert numbers(["| Cỡ chữ | 22/22 | 13: 21 (95 %) |"]) == []  # số của hai ô khác nhau
    print("selftest ok")


def main(argv):
    if argv == ["--selftest"]:
        return selftest()
    sources = [(p, open(p, encoding="utf-8-sig").read().splitlines()) for p in argv] or [("stdin", sys.stdin.read().splitlines())]
    total = 0
    for name, lines in sources:
        for no, code, text in scan(lines):
            print(f"{name}:{no}: [{code}] {text}")
            total += 1
        for code, msg in extras(lines):
            print(f"{name}: [{code}] {msg}")
            total += 1
    print(f"{total} chỗ cần xem lại (dấu hiệu, chưa phải lỗi chắc chắn).", file=sys.stderr)


if __name__ == "__main__":
    sys.stdin.reconfigure(encoding="utf-8-sig")  # Windows mặc định cp1252 làm hỏng chữ Việt; -sig bỏ BOM PowerShell chèn
    sys.stdout.reconfigure(encoding="utf-8")
    sys.stderr.reconfigure(encoding="utf-8")
    main(sys.argv[1:])
