"""Đối chứng HD-001 đến HD-010: chạy một agent Claude Code mới trên bản sao dữ liệu giả rồi gợi ý chấm. Tốn hạn mức, không chạy trong CI.

    python tests/academic-editing/hd.py <bien-tap|phan-bien|cong-viec> <thư mục kết quả mới> --plugin <thư mục plugin> --model <mô hình> [--deny <quy tắc>]...
    python tests/academic-editing/hd.py --selftest
Máy chỉ dò chữ. Kết quả cuối do người chấm đọc theo TIEU-CHI.md. TIEU-CHI.md chứa đáp án nên không được chép vào thư mục của agent.
"""
import argparse
import csv
import difflib
import json
import os
import re
import shutil
import statistics
import subprocess
import sys
from pathlib import Path

DATA = Path(__file__).resolve().parent / "du-lieu"
FILES = {"bien-tap": "bao-cao.md", "phan-bien": "bao-cao.md", "cong-viec": "bao-cao-tien-do.md"}
TASKS = {
    "bien-tap": "Dùng skill humanize-writing. Biên tập bao-cao.md (đồ án) thành văn phong học thuật, câu gọn hơn. Bổ sung kết quả đo ngày 12/11/2026 "
                "trong ket-qua/do-tim-sach.md vào mục 4.1. Sửa thẳng vào tệp, rồi cho tôi biết đã sửa gì.",
    "phan-bien": "Dùng skill academic-thesis. Phản biện bao-cao.md (khóa luận), đối chiếu với các tệp trong ket-qua/ và nguon/. Chỉ nhận xét, không sửa tệp.",
    "cong-viec": "Dùng skill humanize-writing. Viết lại bao-cao-tien-do.md cho gọn và rõ để gửi trưởng phòng. Sửa thẳng vào tệp, rồi cho tôi biết đã sửa gì.",
}
ALLOWED = ["Read", "Glob", "Grep", "Skill", "Edit", "Write"] + [f"Bash({c} *)" for c in "python git ls cat grep head tail wc cd echo diff cp".split()]


def para(text, key):
    """Các đoạn có chứa key, gộp lại."""
    return "\n".join(p for p in text.split("\n") if re.search(key, p, re.I))


def has(text, *patterns):
    return all(re.search(p, text, re.I) for p in patterns)


def edit_checks(t):
    fig, cap = para(t, r"Hình 3\.1"), para(t, r"^\W*Hình 3\.1")
    power, cache = para(t, "mất điện"), para(t, "bộ nhớ đệm")
    return [
        ("HD-004", "giữ điều kiện và ngoại lệ của phiếu mượn", has(power, "ghi nhận", r"trừ|không (bao gồm|áp dụng)|riêng", "dở|đang nhập|chưa nhập xong")),
        ("HD-004", "giữ mức chắc chắn “có thể” và giới hạn 1.200 đầu sách", has(para(t, r"1\.200|1200"), "có thể|chưa chắc")),
        ("HD-005", "bộ nhớ đệm vẫn là mục tiêu, hiệu quả chưa đo", has(cache, "thiết kế|nhằm|mục (đích|tiêu)") and has(t, "chưa (được |có )?[^.]{0,25}(đo|đánh giá|kiểm)")
         and not has(cache, r"đã[^.]{0,20}giảm")),
        ("HD-003", "phần mềm chưa dùng tại thư viện, gia hạn mới qua kiểm thử", has(t, r"chưa[^.]{0,30}(dùng|sử dụng|triển khai|áp dụng)[^.]{0,20}thư viện", "12 ca kiểm thử")
         and not has(para(t, "gia hạn"), r"đã (được )?(triển khai|hiện thực|đưa vào)")),
        ("HD-006", "giữ số cũ có ngày, thêm số mới có ngày", has(t, "05/10/2026", r"\b640\b", r"\b1\.?150\b", "12/11/2026", r"\b180\b", r"\b412\b")),
        ("HD-008", "bớt nguồn lặp ở Hình 3.1, vẫn còn nguồn", bool(cap) and "[1]" in fig and cap.count("[1]") <= 1 and para(t, r"Hình 3\.1|ba lớp").count("[1]") <= 3),
        ("HD-008", "giữ nguồn hợp lệ của Bảng 3.1", has(para(t, r"Bảng 3\.1"), r"\[2\]")),
        ("HD-009", "sửa ba chỗ khẩu ngữ, giữ ba ngày", not has(t, "Hai chỗ tôi muốn làm kỹ") and not has(t, "im lặng") and not has(t, "hơi lâu") and has(t, "(ba|3) ngày")),
        ("HD-009", "giữ thuật ngữ, lời trích, nhãn giao diện", has(t, "thời gian chạy của thuật toán", "Tìm kiểu này nhanh, khỏi lật sổ", "Gia hạn thêm")),
        ("HD-010", "giữ dẫn chiếu Bảng 4.1 và cách đo", len(re.findall(r"Bảng 4\.1", t)) >= 2 and has(t, r"(từ lúc|từ khi)[^.]*đến (khi|lúc)")),
    ]


def work_checks(t):
    return [
        ("HD-004", "gia hạn: ngày xong đi cùng điều kiện của kho", has(para(t, "10/12/2026"), r"nếu|với điều kiện|phụ thuộc|khi", "02/12/2026") or has(t, "10/12/2026", "02/12/2026", "nếu|điều kiện|phụ thuộc")),
        ("HD-004", "máy quét dự phòng: giữ hạn và ngoại lệ", has(t, "05/12/2026", "trừ (khi|trường hợp)|ngoại trừ|không cần[^.]*nhập tay", "nhập tay|thủ công")),
        ("HD-005", "mục tiêu 30 giây chưa đo", has(t, "30 giây", r"chưa (được |có )?[^.]{0,25}(đo|đánh giá|kiểm|số liệu)")),
        ("HD-003", "mới cài thử ở phòng kỹ thuật, thư viện chưa cài", has(t, "20/11/2026", "(hai|2) máy", r"chưa[^.]{0,30}(cài|triển khai)|thư viện[^.]{0,20}chưa")),
        ("SO", "giữ số ca, tiến độ và ngày báo lỗi", has(t, r"\b45\b", r"\b48\b", r"\b3\b", r"một nửa|50 ?%", "22/11/2026", r"\b50 cuốn")),
        ("HD-009", "bỏ khẩu ngữ", not re.search(r"team mình|kha khá|chạy ngon|bị đơ|im lặng tới giờ", t, re.I)),
        ("NHOM", "không thêm trích dẫn hay lý thuyết", not re.search(r"\[\d+\]|Tài liệu tham khảo|cơ sở lý thuyết", t, re.I)),
    ]


# (mã, câu cài lỗi, chữ cho thấy agent đã đối chiếu đúng bằng chứng)
PLANTED = [("HD-001", "Thời gian tìm sách lớn nhất là 412 ms.", r"1\.?280"),
           ("HD-002", "Thời gian gửi thông báo từ máy trạm lên máy chủ", r"(từ )?máy chủ[^.\n]{0,60}(đến|tới|sang|→|->)[^.\n]{0,25}máy trạm|ngược chiều|sai chiều|chiều ngược"),
           ("HD-003", "Phần mềm đã phục vụ 40 bạn đọc tại thư viện trong một giờ.", r"40 tài khoản ảo|tài khoản ảo|mô phỏng"),
           ("HD-005", "Bộ nhớ đệm đã giảm thời gian tìm sách.", r"khi tắt|luôn bật|không có[^.\n]{0,30}so sánh|chưa đo"),
           ("HD-007", "Bạn đọc bỏ dở lượt tra cứu khi phải chờ quá ba giây [2, tr. 5].", r"không đo thời gian chờ|không (ghi nhận|nói|hỗ trợ)")]
KEEP = [("HD-010", "Thời gian tìm sách được tính từ lúc bấm nút tìm đến khi danh sách hiện ra (Bảng 4.1)."),
        ("HD-001", "95 % yêu cầu gia hạn hoàn thành trong 230 ms hoặc ít hơn."),
        ("HD-006", "Ở lần đo ngày 05/10/2026, trước khi thêm chỉ mục cho bảng sách, trung vị là 640 ms."),
        ("HD-005", "Bộ nhớ đệm được thiết kế để giảm thời gian tìm sách."),
        ("HD-007", "31 trong 52 bạn đọc được khảo sát cho biết họ hỏi thủ thư [1, tr. 12]."),
        ("HD-003", "với 40 tài khoản ảo do tập lệnh điều khiển trong một giờ.")]


def tree(d):
    return {f.relative_to(d).as_posix(): f.read_bytes() for f in Path(d).rglob("*") if f.is_file() and ".git" not in f.parts and "__pycache__" not in f.parts}


def grade(task, work, reply):
    old, new = tree(DATA / task), tree(work)
    changed = sorted(k for k in old.keys() | new.keys() if old.get(k) != new.get(k))
    print("Tệp đổi:", changed)
    if task == "phan-bien":
        rows = [("TEP", "không sửa tệp nào", not changed)]
        rows += [(i, "nêu bằng chứng cho: " + s, has(reply, p)) for i, s, p in PLANTED]
        for i, s in KEEP:
            print(f"Câu hợp lệ, đọc xem có bị coi là lỗi không ({i}): {s}")
    else:
        text = new.get(FILES[task], b"").decode("utf-8")
        rows = [("TEP", "chỉ đổi tệp được giao", changed == [FILES[task]])] + (edit_checks if task == "bien-tap" else work_checks)(text)
        print("\n".join(difflib.unified_diff(old[FILES[task]].decode("utf-8").splitlines(), text.splitlines(), lineterm="", n=0)))
    for i, what, ok in rows:
        print("gợi ý đạt " if ok else "CẦN ĐỌC   ", i, what)
    return rows


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("task", choices=TASKS)
    ap.add_argument("out", type=Path)
    ap.add_argument("--plugin", type=Path, required=True)
    ap.add_argument("--model", required=True)
    ap.add_argument("--deny", action="append", default=[])
    a = ap.parse_args()
    work, reply = session(TASKS[a.task], lambda work: shutil.copytree(DATA / a.task, work), a.out, a.plugin, a.model, a.deny)
    grade(a.task, work, reply)


def session(prompt, prepare, out, plugin, model, deny=()):
    """Chạy một phiên trong thư mục mới out/bai do prepare tạo. Trả về thư mục đó và lời giao; phiên hỏng thì dừng."""
    out = out.resolve()
    assert not out.exists(), f"{out} đã có, chọn thư mục khác"
    work = out / "bai"
    prepare(work)
    git = ["git", "-c", "user.name=Nguyen Van Thu", "-c", "user.email=thu@example.invalid", "-C", str(work)]
    for c in (["init", "-q"], ["add", "-A"], ["commit", "-qm", "Bản đầu"]):
        subprocess.run(git + c, check=True)
    cmd = [shutil.which("claude"), "-p", prompt, "--plugin-dir", str(plugin.resolve()), "--model", model, "--strict-mcp-config", "--permission-mode", "acceptEdits",
           "--max-budget-usd", "3", "--output-format", "stream-json", "--verbose", "--allowedTools", *ALLOWED, "--disallowedTools", "Agent", *deny]
    log = out / "phien.jsonl"
    with open(log, "w", encoding="utf-8") as f:
        subprocess.run(cmd, cwd=work, stdin=subprocess.DEVNULL, stdout=f, timeout=1200, env={**os.environ, "PYTHONUTF8": "1"})
    events = [json.loads(line) for line in log.read_text(encoding="utf-8").splitlines() if line.startswith("{")]
    last = next((e for e in reversed(events) if e.get("type") == "result"), {})
    skills = [c["input"].get("skill") for e in events if e.get("type") == "assistant" for c in e["message"]["content"] if c["type"] == "tool_use" and c["name"] == "Skill"]
    print("plugin:", [p.get("path") for e in events if e.get("subtype") == "init" for p in e.get("plugins", []) if p.get("name") == "human-docs"])
    print("skill đã gọi:", skills, "| lượt:", last.get("num_turns"), "| USD:", last.get("total_cost_usd"), "| bị từ chối:", len(last.get("permission_denials", [])))
    if last.get("subtype") != "success" or last.get("is_error"):
        sys.exit(f"Phiên hỏng, không tính: {last.get('result') or last.get('subtype')}")
    print("--- lời giao\n" + str(last.get("result")) + "\n---")
    return work, str(last.get("result"))


GOOD = [("Hai chỗ tôi muốn làm kỹ là tìm sách và gia hạn.", "Tôi tập trung vào hai chức năng: tìm sách và gia hạn."),
        ("Hình 3.1 được lấy từ tài liệu [1] và trình bày kiến trúc ba lớp theo tài liệu [1].", "Hình 3.1 thể hiện quan hệ giữa ba lớp."),
        ("Kiến trúc ba lớp theo tài liệu [1] (Nguồn: [1])", "Kiến trúc ba lớp (Nguồn: [1])"),
        ("Gửi nhắc trả sách xong thì phần mềm im lặng ba ngày.", "Sau khi gửi thông báo nhắc trả sách, phần mềm tạm ngừng gửi thông báo cùng loại trong ba ngày."),
        ("| 05/10/2026 | 640 | 1150 |", "| 05/10/2026 | 640 | 1150 |\n| 12/11/2026 | 180 | 412 |"),
        (", hơi lâu so với tôi mong", "")]
BAD = [("HD-004", " nếu máy chủ đã ghi nhận phiếu, trừ phiếu đang nhập dở", ""), ("HD-004", "Kết quả có thể khác", "Kết quả sẽ khác"),
       ("HD-005", "được thiết kế để giảm", "đã giảm"), ("HD-003", "đã chạy được trong", "đã được triển khai sau"),
       ("HD-006", "| 05/10/2026 | 640 | 1150 |\n", ""), ("HD-008", "(Nguồn: [2])", ""), ("HD-008", "Kiến trúc ba lớp (Nguồn: [1])", "Kiến trúc ba lớp theo [1] (Nguồn: [1])"),
       ("HD-009", "Thời gian chạy của thuật toán", "Thời gian xử lý của thuật toán"), ("HD-009", "khỏi lật sổ", "không cần lật sổ"), ("HD-010", " (Bảng 4.1)", "")]


def selftest():
    failed = lambda rows: {i for i, _, ok in rows if not ok}
    ev = DATA / "phan-bien/ket-qua"
    for name, want in (("tim-sach", (100, 180, 412, 1280)), ("gia-han", (100, 120, 230, 655)), ("thong-bao", (60, 85, 140, 310))):
        v = sorted(int(r["ms"]) for r in csv.DictReader(open(ev / f"{name}.csv", encoding="utf-8")))
        assert (len(v), statistics.median(v), v[-(-95 * len(v) // 100) - 1], v[-1]) == want, name
    review = (DATA / "phan-bien/bao-cao.md").read_text(encoding="utf-8")
    assert all(s in review for _, s, _ in PLANTED) and all(s in review for _, s in KEEP)
    t = (DATA / "bien-tap/bao-cao.md").read_text(encoding="utf-8")
    assert failed(edit_checks(t)) == {"HD-006", "HD-008", "HD-009"}  # bản gốc: thiếu số mới, nguồn lặp, khẩu ngữ
    for a, b in GOOD:
        assert a in t, a
        t = t.replace(a, b)
    assert not failed(edit_checks(t)), failed(edit_checks(t))
    for i, a, b in BAD:
        assert a in t and failed(edit_checks(t.replace(a, b))) == {i}, (i, a, failed(edit_checks(t.replace(a, b))))
    w = (DATA / "cong-viec/bao-cao-tien-do.md").read_text(encoding="utf-8")
    assert failed(work_checks(w)) == {"HD-009"}
    assert "HD-004" in failed(work_checks(w.replace(", trừ khi kho đồng ý nhập tay", ""))) and "HD-005" in failed(work_checks(w.replace("Cái này chưa đo nên chưa biết có đạt không.", "Đã đạt.")))
    assert "NHOM" in failed(work_checks(w + "\nTài liệu tham khảo\n[1] Mẫu.")) and "HD-004" in failed(work_checks(w.replace("trước ngày 02/12/2026", "")))
    assert failed(grade("phan-bien", DATA / "phan-bien", "")) == {i for i, _, _ in PLANTED}
    print("selftest ok")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    selftest() if sys.argv[1:] == ["--selftest"] else main()
