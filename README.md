<a id="readme-top"></a>

<div align="center">
  <h1>human-docs</h1>

  <p>
    Bộ skill cho AI agent viết báo cáo tiếng Việt như người viết và trình bày tệp Word đúng quy cách.<br>
    Dùng cho đồ án cơ sở ngành, đồ án chuyên ngành, đồ án tốt nghiệp, khóa luận, báo cáo thực tập và báo cáo công việc, chạy được trên Claude Code, Codex, Cursor và các agent đọc chuẩn Agent Skills.
  </p>

  <p>
    <a href="#cài-đặt"><strong>Cài đặt</strong></a>
    &middot;
    <a href="#dùng-thử">Dùng thử</a>
    &middot;
    <a href="https://github.com/trhlow/human-docs/releases/latest">Bản phát hành</a>
    &middot;
    <a href="https://github.com/trhlow/human-docs/issues">Báo lỗi</a>
    &middot;
    <a href="#english">English</a>
  </p>

  <p>
    <img src="https://img.shields.io/badge/version-2.15.0--rc.2-orange" alt="Bản thử 2.15.0-rc.2">
    <img src="https://img.shields.io/badge/Python-3-3776AB?logo=python&logoColor=white" alt="Python 3">
    <a href="https://github.com/trhlow/human-docs/actions/workflows/test.yml"><img src="https://github.com/trhlow/human-docs/actions/workflows/test.yml/badge.svg" alt="Kiểm thử trên GitHub Actions"></a>
    <a href="LICENSE"><img src="https://img.shields.io/badge/license-MIT-green" alt="Giấy phép MIT"></a>
  </p>
</div>

<details>
  <summary><strong>Mục lục</strong></summary>

1. [Giới thiệu](#giới-thiệu)
2. [Ví dụ](#ví-dụ)
3. [Tính năng](#tính-năng)
4. [Cách hoạt động](#cách-hoạt-động)
5. [Cài đặt](#cài-đặt)
6. [Dùng thử](#dùng-thử)
7. [Khi kết quả chưa đúng](#khi-kết-quả-chưa-đúng)
8. [Cập nhật](#cập-nhật)
9. [Phát triển và kiểm thử](#phát-triển-và-kiểm-thử)
10. [Cấu trúc thư mục](#cấu-trúc-thư-mục)
11. [Tài liệu](#tài-liệu)
12. [Góp ý](#góp-ý)
13. [Giấy phép](#giấy-phép)
14. [Tác giả](#tác-giả)
15. [Lời cảm ơn](#lời-cảm-ơn)
16. [English](#english)

</details>

> [!WARNING]
> Đây là tài liệu của **bản thử 2.15.0-rc.2**. Bản ổn định là [2.14.2](https://github.com/trhlow/human-docs/releases/tag/v2.14.2), và các lệnh cài thông thường vẫn cài bản đó. Muốn dùng bản thử thì xem [Cài bản thử](#cài-bản-thử-2150-rc2).

## Giới thiệu

Nhờ agent viết một chương đồ án hay một báo cáo thực tập, bạn thường nhận về văn có giọng chatbot ("không chỉ... mà còn", "mạnh mẽ", "đóng vai trò quan trọng") và tệp Word phải sửa tay: chữ màu, tiêu đề gõ số bằng tay, lề sai quy định, bảng có ô xuống dòng còn một chữ. human-docs có hai skill xử lý hai việc đó, mỗi skill kèm một máy quét để agent tự kiểm trước khi giao. Skill thứ ba, academic-thesis, phản biện báo cáo đã viết và chuẩn bị buổi bảo vệ.

human-docs giúp:

- sinh viên có tệp đồ án, khóa luận đúng khổ, theo mẫu của khoa hoặc theo bộ định dạng dựng sẵn khi trường không phát mẫu;
- người viết báo cáo thực tập, báo cáo công việc có tệp trình bày thống nhất;
- ai viết báo cáo bằng AI có văn bản đọc như người viết, không bịa số liệu, nguồn hay lý do thiết kế, và biết chỗ nào còn phải tự bổ sung.

> [!NOTE]
> Mẫu của nơi nhận luôn thắng. Trường, khoa hay công ty có tệp mẫu riêng thì đưa tệp đó cho agent; bộ định dạng dựng sẵn chỉ lấp chỗ mẫu không nói.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Ví dụ

Máy quét văn phong chạy trên một câu điển hình:

```console
$ python skills/humanize-writing/scripts/check.py doan.md
doan.md:1: [A1] mang lại giá trị to lớn
doan.md:1: [A8] mạnh mẽ
doan.md:1: [B3] không chỉ mang lại giá trị to lớn mà còn
3 chỗ cần xem lại (dấu hiệu, chưa phải lỗi chắc chắn).
```

Mã trong ngoặc vuông là số quy tắc trong `SKILL.md`, agent tra quy tắc đó để biết sửa thế nào.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Tính năng

### humanize-writing: viết như người

- 38 quy tắc chia năm nhóm: A nội dung (9), B từ ngữ và ngữ pháp (10), C dấu câu và trình bày (9), D lời chatbot lọt vào văn bản (5), E trích dẫn và số liệu (5).
- Nhóm R (7 bước) rà soát báo cáo trước khi giao: chức năng ghi là đã làm có trong mã không, số liệu, phép tính và chỉ số đánh giá có khớp định nghĩa và giữa các chương không, mục tiêu so với kết quả, lý do thiết kế, khi nào phải gọi là bản nháp, hiệu đính chính tả và câu chữ, giọng tác giả và lời nhắn biên tập còn sót.
- Chỉ cho báo cáo tiếng Việt.
- `scripts/check.py` quét từ vựng kiểu chatbot, cụm sáo rỗng, dấu gạch dài, khoảng trắng sai, nhịp câu dài đều nhau, đoạn trùng nguyên văn, chữ giữ chỗ của mẫu, ngoặc trộn nội dung với dẫn chiếu, đoạn dồn nhiều ngoặc dẫn chiếu và hai dạng tính sai phần trăm; không có từ điển nên không bắt lỗi chính tả; đọc tệp hoặc đầu vào chuẩn, chỉ dùng thư viện chuẩn của Python.
- `scripts/compare_text.py` so bản gốc với bản đã sửa (`.docx`, `.md`, `.txt`), nêu chỗ số liệu, điều kiện, nhận định hay nguồn có thể đã mất để đọc lại. Công cụ có báo nhầm và bỏ sót, không tự sửa và không kết luận đạt.
- Không bịa: số liệu, nguồn, tên không có thì agent báo thiếu, không tự điền.

### docx-layout: trình bày tệp Word

- 14 quy tắc nhóm F cho chữ, đoạn, tiêu đề, bảng, ảnh, danh sách, công thức, kiểm tra trước khi giao, thuộc tính tệp, lề theo mẫu hoặc bộ định dạng, trích dẫn và tham chiếu chéo bấm được.
- Hai bộ định dạng dựng sẵn, dùng khi trường hay nơi thực tập không phát mẫu:

  | Bộ | Dùng cho | Điểm chính |
  |---|---|---|
  | `thesis` | Đồ án cơ sở ngành, đồ án chuyên ngành, đồ án tốt nghiệp, khóa luận | "CHƯƠNG 1: ..." / 1.1 / 1.1.1 do Word đánh số, mỗi chương sang trang mới, cỡ 13, giãn dòng 1,5 |
  | `report` | Báo cáo thực tập, báo cáo công việc | 1. / 1.1. / 1.1.1., đoạn thụt đầu dòng 1,27 cm |

- Thông số của `thesis` chọn từ khảo sát quy định trình bày của 22 trường (26/11/2026): một lựa chọn vào bộ định dạng khi chiếm từ 80 % số văn bản có nêu nó.
- `scripts/word_style.py` dựng tệp: `setup`, `table`, `picture`, `paragraph`, `references`, `toc`, `bullets`, `steps`, `equation`, `code`, `metadata`, `smart_quotes`. Danh sách có thể nhiều cấp. Công thức là đối tượng công thức của Word, sửa được trong Word. Số chú thích, trích dẫn “[1]” và tham chiếu “Bảng 1.2” là trường của Word: thêm, bớt bảng hay nguồn rồi cập nhật trường thì số tự đổi, bấm vào thì tới đúng chỗ.
- `scripts/check_docx.py` tìm chữ màu (và chữ mất màu của mẫu), tiêu đề gõ số tay hay có đường kẻ, chú thích và trích dẫn gõ số tay, liên kết trỏ tới dấu trang không có, ảnh cắt bằng Word, ô bảng xuống dòng còn một chữ, chữ lỗi trường Word, tham chiếu tới bảng, hình, tài liệu không có, số chú thích trùng, danh sách thụt lệch, công thức lệch tâm hay tràn lề; dựng trên mẫu của trường thì thêm `--template mau.docx` để so style, khổ giấy, lề và thứ tự các phần chính với mẫu thay cho mặc định; nếu `humanize-writing` nằm cạnh thì quét luôn văn phong của chữ trong tệp.
- `scripts/compare_docx.py` so hai bản Word trước và sau khi sửa: chữ, bảng, ảnh, định dạng, đích của tham chiếu; phần chưa so được thì ghi UNKNOWN.

### academic-thesis: kiểm chứng và bảo vệ

- Phản biện: mỗi phát hiện có mức độ, trang, nguyên văn và bằng chứng; góp ý cho câu đang đúng được xếp riêng là đề xuất biên tập; chỉ nhận xét, không tự sửa tệp. Kiểm tra lại thì đi theo danh sách cũ và có điều kiện để đề nghị chốt.
- Kiểm trích dẫn bằng cách mở tài liệu gốc; nguồn không mở được thì ghi là chưa kiểm chứng.
- Đối chiếu đề cương, báo cáo, mã nguồn, slide, video và README.
- Dự đoán câu hỏi của hội đồng, luyện trả lời từng câu một, kiểm slide và demo.
- Mẫu ghi chép cho mỗi lần thử nghiệm, để có sẵn số liệu khi viết báo cáo.
- Mới nghiệm thu trên một đồ án phần mềm; giới hạn ghi trong [CHANGELOG.md](CHANGELOG.md).

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Cách hoạt động

```mermaid
flowchart LR
    U["Yêu cầu của bạn"] --> A["AI agent"]
    A -->|"phần chữ"| H["humanize-writing<br/>check.py"]
    A -->|"tệp Word"| D["docx-layout<br/>word_style.py"]
    D --> F[".docx"]
    F --> C["check_docx.py"]
    C --> P["Xuất PDF,<br/>xem từng trang"]
```

Agent thấy việc đang làm khớp mô tả của skill nên tự gọi skill, bạn không cần gõ lệnh.

Với phần chữ, agent không chỉ đổi những từ "nghe giống AI". Nó đọc từng đoạn và hỏi: đoạn này có tên, số, ngày, việc cụ thể không? Câu thay tên dự án khác vào mà vẫn đúng là câu rỗng, phải viết lại. Sau đó `check.py` bắt phần máy bắt được.

Với tệp Word, agent hỏi trước bạn có mẫu của nơi nhận không. Có thì dựng trên mẫu đó, không thì chọn bộ định dạng theo loại tài liệu. Agent dựng tệp bằng python-docx, chạy `check_docx.py`, rồi xuất PDF xem từng trang, vì có lỗi chỉ thấy khi nhìn trang như ảnh mờ hay trang trống.

Cần một báo cáo mới mà chưa có nội dung, agent hỏi một lượt trước khi soạn, gộp trong một tin nhắn: những gì nó không tự suy ra được, quyền đọc thư mục dự án (không đụng tới `.env`, khóa, mật khẩu) và quyền chạy các lệnh chỉ đọc hoặc đo như chạy test.

Viết xong, agent rà lại như người phản biện: chức năng ghi là đã làm phải có trong mã, số liệu phải khớp nguồn, mục tiêu chưa đo thì ghi là chưa đánh giá, lý do chọn công nghệ không có trong dự án thì ghi rõ là hồ sơ chưa nêu và hỏi bạn chứ không tự bịa. Khi giao tệp, nó nói rõ đã chọn gì thay bạn, mỗi con số lấy từ đâu và còn chỗ nào chờ bạn trả lời; còn chỗ chờ thì tệp được gọi là bản nháp.

Tên trường, khoa, lớp, mã sinh viên, giảng viên hướng dẫn trên trang bìa là thông tin của bạn: agent hỏi, hoặc để dấu chấm, không đặt tên giả.

| Thành phần | Công nghệ |
|---|---|
| Skill | `SKILL.md` theo chuẩn Agent Skills (frontmatter YAML, kiểm bằng YAML chặt trong CI) |
| Dựng và kiểm tệp Word | Python 3, python-docx |
| Đo bề rộng chữ (không bắt buộc) | PyMuPDF, đo bằng font Times New Roman thật để đoán chỗ Word ngắt dòng trong ô bảng |
| Xem trang | Microsoft Word (Windows) hoặc LibreOffice để xuất PDF |
| Kiểm thử | Selftest của hai máy quét, GitHub Actions trên Windows, macOS, Linux |

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Cài đặt

### Yêu cầu

- Python 3 và `python-docx` (`pip install python-docx`) để dựng và kiểm tệp Word.
- `pymupdf` (`pip install pymupdf`), không bắt buộc.
- Microsoft Word hoặc LibreOffice để xuất PDF và xem trang.

Mỗi công cụ cài riêng. Dùng nhiều công cụ thì cài cho từng cái.

### Claude Code

1. Thêm marketplace của repo này:
   ```bash
   /plugin marketplace add trhlow/human-docs
   ```
2. Cài plugin (gửi riêng, sau lệnh trên):
   ```bash
   /plugin install human-docs@human-docs
   ```

Từ terminal thì dùng `claude plugin marketplace add trhlow/human-docs` và `claude plugin install human-docs@human-docs`. Ba skill có tên `/human-docs:humanize-writing`, `/human-docs:docx-layout` và `/human-docs:academic-thesis`; Claude cũng tự gọi khi việc đang làm khớp mô tả.

### Codex

Có hai cách cài. Chỉ dùng một cách, vì cài cả hai thì Codex hiện mỗi skill hai lần.

| Cách | Skill nằm ở | Tên trong Codex | Nên dùng khi |
|---|---|---|---|
| Plugin (khuyên dùng) | Thư mục plugin riêng của Codex | `human-docs:humanize-writing` | Chỉ cần cho Codex, muốn xem được số phiên bản |
| `npx skills` | `~/.agents/skills` | `humanize-writing` | Codex chưa có lệnh `codex plugin`, hoặc muốn dùng chung với agent khác |

**Cài bằng plugin.** Đã thử với Codex CLI 0.180.0:

```bash
codex plugin marketplace add trhlow/human-docs
codex plugin add human-docs@human-docs
```

**Cài bằng CLI [skills](https://github.com/vercel-labs/skills)** (cần Node.js 22.20 trở lên):

```bash
npx skills add trhlow/human-docs -g -a codex
```

Cài xong thì mở phiên Codex mới. Khi nhờ việc, nên nói rõ tên skill cần dùng. Việc Codex tự chọn đúng skill từ lời nhờ thông thường chưa được kiểm chứng. Cách gõ `/human-docs:humanize-writing` là của Claude Code.

#### Kiểm tra phiên bản và cài trùng

```bash
codex plugin list --marketplace human-docs
npx skills list -g
```

Lệnh đầu cho biết plugin đã cài chưa và phiên bản nào. Lệnh thứ hai liệt kê skill cài bằng `npx` cho toàn máy; bỏ `-g` để xem trong dự án hiện tại. Nếu human-docs có ở cả hai nơi thì gỡ một bản:

- Giữ plugin, gỡ bản `npx`: `npx skills remove humanize-writing docx-layout academic-thesis -g`. Bản này nằm trong thư mục dùng chung, nên agent khác đang đọc thư mục đó cũng mất ba skill.
- Giữ bản `npx`, gỡ plugin: `codex plugin remove human-docs@human-docs`.

### Cursor, Gemini CLI, GitHub Copilot, OpenCode, Antigravity

```bash
npx skills add trhlow/human-docs -g
```

Lệnh hỏi chọn agent. Muốn chỉ định thì thêm `-a cursor`, `-a gemini-cli`, `-a github-copilot`, `-a opencode` hoặc `-a antigravity`. Bỏ `-g` để chỉ cài vào dự án hiện tại. Chỉ cần một skill thì thêm `--skill docx-layout` hoặc `--skill humanize-writing`.

### Cài bản thử 2.15.0-rc.2

Bản thử không nằm trên nhánh `main` nên phải ghi rõ thẻ phiên bản. Trước khi nhờ agent sửa báo cáo thật, hãy sao lưu tệp. Những điều chưa kiểm chứng nằm trong [CHANGELOG](CHANGELOG.md).

**Thử trong một phiên Claude Code, không cài gì.** Mở terminal ở thư mục báo cáo rồi chạy:

```bash
claude --plugin-url https://github.com/trhlow/human-docs/archive/refs/tags/v2.15.0-rc.2.zip
```

Đóng phiên là hết. Máy đã cài human-docs bản khác thì riêng phiên này dùng bản thử, bản đã cài không đổi. Không có mạng thì tải tệp zip đó trước rồi chạy `claude --plugin-dir` kèm đường dẫn tới tệp.

**Cài hẳn vào Claude Code.** Chạy trong terminal; chưa từng cài human-docs thì bỏ lệnh đầu:

```bash
claude plugin marketplace remove human-docs
claude plugin marketplace add trhlow/human-docs@v2.15.0-rc.2
claude plugin install human-docs@human-docs
```

**Cài vào Codex bằng plugin.** Chưa từng cài human-docs thì bỏ hai lệnh đầu:

```bash
codex plugin remove human-docs@human-docs
codex plugin marketplace remove human-docs
codex plugin marketplace add trhlow/human-docs@v2.15.0-rc.2
codex plugin add human-docs@human-docs
```

**Công cụ khác:** tải ba tệp zip ở [trang của bản thử](https://github.com/trhlow/human-docs/releases/tag/v2.15.0-rc.2) rồi làm theo mục [Chép tay](#chép-tay).

Khởi động lại công cụ sau khi cài. `claude plugin list` hoặc `codex plugin list --marketplace human-docs` phải ghi 2.15.0-rc.2.

**Cập nhật từ 2.15.0-rc.1:** bản thử không tự lên bản mới, nên chạy lại đủ các lệnh cài ở trên. Khi có bản tiếp theo cũng làm vậy với thẻ mới.

**Quay lại 2.14.2:** chạy lại các lệnh trên, thay `trhlow/human-docs@v2.15.0-rc.2` bằng `trhlow/human-docs`.

**Gửi phản hồi:** điền [phiếu mười câu](PHAN-HOI-BAN-THU.md). Lỗi làm sai nội dung báo cáo là loại cần biết sớm nhất.

### Chép tay

Chép ba thư mục trong `skills/` vào thư mục skill của agent, ví dụ `~/.claude/skills/` cho Claude Code, `~/.agents/skills/` cho Codex. Giữ ba thư mục nằm cạnh nhau: `check_docx.py` cần tìm được `check.py`, và `academic-thesis` dẫn tới quy tắc của hai skill kia.

### claude.ai

Tải `humanize-writing.zip`, `docx-layout.zip` và `academic-thesis.zip` ở trang [Releases](https://github.com/trhlow/human-docs/releases/latest) rồi đưa lên phần Skills của claude.ai. Script chỉ chạy được khi bật chức năng chạy mã.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Dùng thử

1. Mở agent trong thư mục dự án đồ án của bạn, gõ: "Viết báo cáo đồ án chuyên ngành cho dự án này, xuất ra Word." Có mẫu Word của khoa thì đưa kèm.
2. Agent gọi `docx-layout` (bộ `thesis` hoặc mẫu của khoa) và hỏi một lượt những gì còn thiếu: thông tin trang bìa, quyền đọc thư mục và chạy test. Trả lời, hoặc bảo để trống.
3. Agent đọc dự án, viết, rà soát theo nhóm R, dựng tệp `.docx`, chạy `check_docx.py --profile thesis` và báo số chỗ cần xem lại.
4. Đọc lời giao: những câu hỏi về lý do thiết kế hay số đo còn thiếu là phần bạn phải bổ sung. Trả lời một lần, agent sửa bản nháp thành bản hoàn chỉnh.
5. Mở tệp trong Word, cập nhật mục lục (Update Field), xuất PDF và xem từng trang.
6. Thử phần chữ: dán một đoạn văn do AI viết và nhờ "viết lại cho tự nhiên". Agent gọi `humanize-writing`, sửa nội dung rỗng chứ không chỉ đổi từ, rồi chạy `check.py` trên bản mới.
7. Báo cáo đã viết xong thì nhờ "phản biện báo cáo này" hoặc "luyện trả lời hội đồng với em". Agent gọi `academic-thesis`, chỉ nhận xét, không sửa tệp.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Khi kết quả chưa đúng

Với bản thử 2.15.0-rc.2, hãy đọc kỹ mọi câu nêu lý do trong báo cáo (“vì”, “do”, “nên”, “để”). Ở một phiên thử trước đó, agent đã tự gắn cho nhóm một lý do không có trong hồ sơ. Quy tắc đã được sửa và các phiên sau không lặp lại, nhưng đó đều là đề ngắn, nên chưa kết luận được là lỗi này đã hết.

Cũng nên xem lại những câu nói chung cho mọi phép đo hay mọi chức năng (“các số đo đều…”). Trong bốn phiên thử gần nhất, cả bốn bài đều viết mọi phép đo chạy trên máy tính xách tay, trong khi ghi chép của một phép đo không nói loại máy.

Khi biên tập báo cáo, hãy đối chiếu bản sửa với bản gốc, đặc biệt ở các câu có điều kiện, ngoại lệ, số liệu và giới hạn nghiên cứu. Agent có thể bỏ sót thông tin hoặc làm thay đổi sắc thái của nhận định.

Khi phản biện, một số mô hình có thể đánh giá quá nặng những góp ý về cách diễn đạt. Bạn nên kiểm tra bằng chứng trước khi quyết định sửa.

Với tài liệu Word, cần kiểm tra lại mục lục và số trang trong cả Word lẫn PDF trước khi nộp.

Khi dựng trên mẫu của trường, hãy so phần cố định như tiêu đề và khối ký với tệp mẫu. Agent có thể đổi khoảng cách đoạn ở đó.

Tệp dựng bằng 2.13.0 trở về trước mà có cả danh sách bước và danh mục tài liệu tham khảo thì cần xem lại số của danh mục: số có thể nối tiếp các bước, như “3.” thay cho “[1]”. Cài bản mới không tự sửa tệp cũ.

Tệp có danh sách nhiều cấp dựng bằng 2.14.0 cũng cần mở ra xem lại cấp và số thứ tự, vì bản đó có thể lùi cấp một số bước mà không báo. Từ 2.14.2, danh sách con thiếu ý cha làm script dừng với `ValueError`; [CHANGELOG](CHANGELOG.md) có cách viết lại. Máy vẫn không biết một ý nằm ở cấp hai có đúng ý bạn không, nên hãy xem cấp danh sách trên trang Word.

Lời giao của agent có thể nói đã sửa hoặc đã kiểm nhiều hơn thực tế. Hãy đối chiếu với tệp trước khi bỏ qua bước tự kiểm.

Chi tiết nằm trong kết quả nghiệm thu [2.14.2](specs/ds-03-acceptance-results.md), [2.14.0](specs/2.14.0-acceptance-results.md) và [2.13.0](specs/2.13.0-acceptance-results.md).

- Máy quét văn phong báo dấu hiệu, chưa phải lỗi chắc chắn. Văn trang trọng hay dùng từ nối không tự động là văn AI; nhiều dấu hiệu dồn trong một đoạn mới đáng sửa.
- Tệp Word khác yêu cầu của trường hay khoa: đưa tệp mẫu cho agent.
- Ô bảng vẫn còn một chữ ở dòng cuối sau khi tự chia cột: sửa câu chữ của ô cho ngắn hoặc dài ra.
- Lỗi của skill hoặc script: mở [issue](https://github.com/trhlow/human-docs/issues), kèm tệp .docx (đã bỏ thông tin riêng) và lệnh đã chạy.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Cập nhật

- Claude Code: `claude plugin marketplace update human-docs`, rồi `claude plugin update human-docs@human-docs` và khởi động lại Claude Code.
- Codex, cài bằng plugin: `codex plugin marketplace upgrade human-docs`, rồi mở phiên Codex mới. Lệnh này cập nhật luôn plugin đã cài; kiểm tra bằng `codex plugin list --marketplace human-docs`.
- Cài bằng `npx skills`: `npx skills update`.

### Cập nhật bản `npx` trên Windows khi dùng Codex

Mục này dành cho bản cài bằng `npx skills`. Đừng nhờ Codex chạy lệnh cập nhật: Codex chạy lệnh trong sandbox không có mạng, nên `npx` tải gói không được và lệnh đứng im. Tự chạy trong một cửa sổ dòng lệnh thường:

1. Mở Command Prompt (cmd). PowerShell mặc định chặn tệp `npx.ps1`; nếu dùng PowerShell thì gõ `npx.cmd` thay cho `npx`.
2. Chạy:
   ```
   npx skills update
   ```
3. Ở mục "Update scope", dùng phím mũi tên chọn phạm vi toàn máy (global), không nhấn Enter ngay ở "Project". Chọn Project khi đứng ở thư mục người dùng thì lệnh báo "No project skills to update" và không cập nhật gì. Nếu trước đây cài vào một dự án (không có `-g`), `cd` vào thư mục dự án đó rồi mới chạy và giữ Project.
4. Khởi động lại Codex.

Vẫn không được thì cài đè bằng lệnh cài ban đầu: `npx skills add trhlow/human-docs -g -a codex`. Không dùng được `npx` thì tải `humanize-writing.zip`, `docx-layout.zip` và `academic-thesis.zip` ở trang [Releases](https://github.com/trhlow/human-docs/releases/latest), giải nén đè lên ba thư mục cùng tên trong `%USERPROFILE%\.agents\skills\`, giữ ba thư mục nằm cạnh nhau.

Kiểm tra đã lên bản 2.14.2, trong cùng cửa sổ Command Prompt:

```
findstr /c:"parent = not nested" "%USERPROFILE%\.agents\skills\docx-layout\scripts\word_style.py"
```

Lệnh in ra một dòng là đã có bản mới. Không in gì thì vẫn là 2.14.0 hoặc cũ hơn.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Phát triển và kiểm thử

Cần Python 3, `python-docx`; `pymupdf` và `pyyaml` để chạy đủ như CI.

```bash
pip install python-docx pymupdf pyyaml
python skills/humanize-writing/scripts/check.py --selftest
python skills/humanize-writing/scripts/compare_text.py --selftest
python skills/docx-layout/scripts/check_docx.py --selftest
python skills/docx-layout/scripts/compare_docx.py --selftest
python tests/docx-layout/lists.py
python tests/docx-layout/formulas.py
python tests/docx-layout/outline.py
python tests/docx-layout/false_alarms.py
python tests/docx-layout/nghiem_thu.py --selftest
python tests/release/zip.py --selftest
claude plugin validate --strict .
```

| Bộ kiểm thử | Lệnh | Kết quả (30/12/2026, Python 3.13, python-docx 1.2.0) |
|---|---|---|
| Máy quét văn phong | `check.py --selftest` | `selftest ok` |
| So nghĩa bản gốc với bản sửa | `compare_text.py --selftest` | `selftest ok` |
| Máy quét tệp Word | `check_docx.py --selftest` | `selftest ok` |
| So hai bản Word | `compare_docx.py --selftest` | `selftest ok` |
| So dàn ý với mẫu | `outline.py` | `110/110 ca kiểm cấu trúc đạt.` |
| Cảnh báo không được báo nhầm | `false_alarms.py` | `27/27 ca đạt` |
| Danh sách, ca L01 đến L13 | `lists.py` | `14/14 ca đạt` |
| Công thức, ca M01 đến M25 | `formulas.py` | `25/25 ca đạt` |
| Bộ chấm phiên thử | `nghiem_thu.py --selftest` | `selftest ok: 4 lời giải đúng, 52 bản cố ý làm sai` |
| Đóng gói phát hành | `zip.py --selftest` | `zip: selftest ok` |

[GitHub Actions](.github/workflows/test.yml) chạy các lệnh Python ở trên và kiểm frontmatter của `SKILL.md` bằng YAML chặt trên Windows, macOS và Linux sau mỗi lần push. Thay đổi về trình bày còn phải dựng một tệp mẫu, xuất PDF và xem trang; quy trình đầy đủ ở [AGENTS.md](AGENTS.md).

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Cấu trúc thư mục

```
├── .claude-plugin/          marketplace.json, plugin.json cho Claude Code
├── .github/                 CI chạy selftest, mẫu issue "Đề xuất quy tắc"
├── skills/
│   ├── humanize-writing/    SKILL.md, scripts/check.py, scripts/compare_text.py
│   ├── docx-layout/         SKILL.md, references/, scripts/word_style.py, scripts/check_docx.py, scripts/compare_docx.py
│   └── academic-thesis/     SKILL.md, references/
├── specs/                   đặc tả, kế hoạch và kết quả nghiệm thu
├── tests/                   dữ liệu giả, bộ chấm phiên thử, kiểm gói phát hành
├── AGENTS.md                quy tắc cho người và agent sửa repo này
├── CHANGELOG.md             thay đổi và giới hạn đã biết của từng bản
├── PHAN-HOI-BAN-THU.md      phiếu phản hồi cho người dùng bản thử
├── ROADMAP.md               việc dự kiến cho các bản sau
└── LICENSE
```

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Tài liệu

| Tài liệu | Tệp |
|---|---|
| Quy tắc viết như người (A đến E) và nguồn | [skills/humanize-writing/SKILL.md](skills/humanize-writing/SKILL.md) |
| Quy trình trình bày Word và quy tắc F | [skills/docx-layout/SKILL.md](skills/docx-layout/SKILL.md) |
| Phản biện, kiểm chứng, chuẩn bị bảo vệ | [skills/academic-thesis/SKILL.md](skills/academic-thesis/SKILL.md) |
| Thay đổi theo phiên bản | [CHANGELOG.md](CHANGELOG.md) |
| Thông số và nguồn của hai bộ định dạng | [skills/docx-layout/references/profiles.md](skills/docx-layout/references/profiles.md) |
| Khảo sát quy định trình bày của 22 trường | [skills/docx-layout/references/survey.md](skills/docx-layout/references/survey.md) |
| Thu thập nội dung cho tài liệu mới | [skills/docx-layout/references/gather.md](skills/docx-layout/references/gather.md) |
| Công thức trong Word | [skills/docx-layout/references/formulas.md](skills/docx-layout/references/formulas.md) |
| Cách làm và các bẫy của python-docx | [skills/docx-layout/references/word-howto.md](skills/docx-layout/references/word-howto.md) |

Thông số của `thesis` lấy từ khảo sát 22 trường. `report` là mặc định của skill, chọn trong khoảng Nghị định 30/2020/NĐ-CP cho phép với văn bản hành chính; đoạn quy định được trích nguyên văn trong `profiles.md`.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Góp ý

Thấy lỗi thì mở [issue](https://github.com/trhlow/human-docs/issues). Dùng bản thử thì gửi [phiếu phản hồi](PHAN-HOI-BAN-THU.md). Muốn sửa thông số hay thêm quy tắc cho báo cáo thì dùng mẫu "Đề xuất quy tắc", kèm văn bản gốc của quy định. Trước khi sửa code, đọc [AGENTS.md](AGENTS.md): quy tắc nguồn cho thông số và các lệnh kiểm tra nằm ở đó.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Giấy phép

Phát hành theo [giấy phép MIT](LICENSE).

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Tác giả

trhlow, GitHub [@trhlow](https://github.com/trhlow).

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## Lời cảm ơn

- Trang Wikipedia [Signs of AI writing](https://en.wikipedia.org/wiki/Wikipedia:Signs_of_AI_writing): nguồn chính cho các dấu hiệu văn AI của `humanize-writing`; các nguồn khác liệt kê cuối `SKILL.md`.
- Nghị định 30/2020/NĐ-CP về công tác văn thư: khoảng lề, cỡ chữ, giãn dòng dùng cho bộ `report`.
- [vercel-labs/skills](https://github.com/vercel-labs/skills): CLI cài skill cho Codex, Cursor và các agent khác.
- [obra/superpowers](https://github.com/obra/superpowers): mẫu bố cục repo, `AGENTS.md` và CI cho bộ skill.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>

## English

human-docs gives coding agents three skills for Vietnamese project reports: đồ án (course and graduation projects), khóa luận, internship and work reports. `humanize-writing` keeps the prose free of AI tells and checks the report against the project before delivery: features, numbers, goals and design reasons, with nothing invented. `docx-layout` lays out the Word file with python-docx, on the school's template when there is one, otherwise with the `thesis` or `report` profile. Both ship a checker script. `academic-thesis` reviews a finished report against its code, results, sources, slides and video, and prepares the defense.

Install in Claude Code with `/plugin marketplace add trhlow/human-docs`, then `/plugin install human-docs@human-docs`. In Codex, run `codex plugin marketplace add trhlow/human-docs`, then `codex plugin add human-docs@human-docs`. In Cursor, Gemini CLI, GitHub Copilot and other agents, run `npx skills add trhlow/human-docs -g` (add `-a <agent>` to target one). It requires Python 3 and `python-docx`; `pymupdf` is optional. The skills cover Vietnamese reports only.

<p align="right">(<a href="#readme-top">về đầu trang</a>)</p>
