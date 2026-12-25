"""Đóng gói skill từ một tag và đối chiếu từng byte với tag đó.

python tests/release/zip.py build v2.13.0 THU_MUC
python tests/release/zip.py check v2.13.0 THU_MUC
python tests/release/zip.py --selftest
"""
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

SKILLS = ("humanize-writing", "docx-layout", "academic-thesis")
ROOT = Path(__file__).resolve().parents[2]


def git(*args):
    return subprocess.run(["git", *args], cwd=ROOT, capture_output=True, check=True).stdout


def build(tag, folder):
    folder = Path(folder).resolve()
    folder.mkdir(parents=True, exist_ok=True)
    for skill in SKILLS:
        # Nén từ cây con thì Git không đọc .gitattributes ở gốc, autocrlf=true sẽ đổi LF thành CRLF.
        git("-c", "core.autocrlf=false", "-c", "core.eol=lf", "archive", "--format=zip",
            "-o", str(folder / f"{skill}.zip"), f"{tag}:skills", skill)


def check(tag, folder):
    errors = []
    for skill in SKILLS:
        path = Path(folder) / f"{skill}.zip"
        if not path.is_file():
            errors.append(f"{path.name}: thiếu tệp")
            continue
        listed = git("ls-tree", "-r", "-z", "--name-only", f"{tag}:skills", f"{skill}/")
        want = sorted(n for n in listed.decode().split("\0") if n)
        with zipfile.ZipFile(path) as z:
            have = sorted(n for n in z.namelist() if not n.endswith("/"))
            if f"{skill}/SKILL.md" not in have or have != want:
                errors.append(f"{path.name}: danh sách tệp khác {tag}: {sorted(set(have) ^ set(want))}")
            for name in sorted(set(have) & set(want)):
                data, source = z.read(name), git("cat-file", "blob", f"{tag}:skills/{name}")
                if data != source:
                    crlf = data.replace(b"\r\n", b"\n") == source
                    errors.append(f"{path.name}: {name} " + ("chỉ khác CRLF" if crlf else "khác nội dung"))
    return errors


def selftest():
    def rewrite(path, change):
        with zipfile.ZipFile(path) as z:
            files = {n: z.read(n) for n in z.namelist() if not n.endswith("/")}
        change(files)
        with zipfile.ZipFile(path, "w") as z:
            for name, data in files.items():
                z.writestr(name, data)

    md = "academic-thesis/SKILL.md"
    cases = (
        ("chỉ khác CRLF", lambda f: f.update({md: f[md].replace(b"\n", b"\r\n")})),
        ("khác nội dung", lambda f: f.update({md: f[md] + b"x"})),
        ("danh sách tệp khác", lambda f: f.pop(md)),
        ("danh sách tệp khác", lambda f: f.update({"academic-thesis/la.txt": b"x"})),
    )
    with tempfile.TemporaryDirectory() as tmp:
        for expected, change in cases:
            build("HEAD", tmp)
            assert check("HEAD", tmp) == [], check("HEAD", tmp)
            rewrite(Path(tmp) / "academic-thesis.zip", change)
            errors = check("HEAD", tmp)
            assert len(errors) == 1 and expected in errors[0], (expected, errors)
        (Path(tmp) / "academic-thesis.zip").unlink()
        assert "thiếu tệp" in check("HEAD", tmp)[0]
    print("zip: selftest ok")


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    if sys.argv[1:] == ["--selftest"]:
        selftest()
    elif len(sys.argv) == 4 and sys.argv[1] in ("build", "check"):
        command, tag, folder = sys.argv[1:]
        if command == "build":
            build(tag, folder)
        errors = check(tag, folder)
        print("\n".join(errors) or f"Ba gói khớp từng byte với {tag}.")
        sys.exit(bool(errors))
    else:
        sys.exit(__doc__)
