---
name: humanize-writing
description: Rules for writing Vietnamese project reports that read as written by a person, not by an AI model - đồ án cơ sở ngành, đồ án chuyên ngành, đồ án tốt nghiệp, khóa luận, báo cáo thực tập, báo cáo công việc - concrete content instead of inflated claims, no AI vocabulary or chatbot phrases, natural sentence rhythm, no invented sources or numbers, and a review of features, numbers, goals and design reasons against the project - with a scanner script that flags the patterns. Quy tắc viết báo cáo đồ án, báo cáo thực tập tiếng Việt không mang dấu hiệu văn AI, kèm máy quét. Use when writing or editing a Vietnamese report or đồ án, when asked to "viết báo cáo", "viết lại cho tự nhiên", "bớt giọng AI", or when the skill is named. For Word (.docx) layout use the docx-layout skill together with this one.
---

# Viết như người

Mục tiêu là văn bản rõ và cụ thể. Né từ cấm mà vẫn nói chung chung thì chưa đạt: trang Wikipedia cảnh báo rằng chỉ sửa dấu hiệu bề mặt thì vấn đề thật (nội dung rỗng, thổi phồng, nguồn bịa) vẫn còn.

Skill này dành cho báo cáo tiếng Việt: đồ án cơ sở ngành, đồ án chuyên ngành, đồ án tốt nghiệp, khóa luận, báo cáo thực tập, báo cáo công việc.

Đường dẫn trong skill này tính từ thư mục chứa tệp SKILL.md này.

## Quy trình

1. Xác định được giao việc gì theo bảng “Quyền sửa theo việc được giao” rồi mới viết hoặc nhận văn bản.
2. Với văn bản dài hoặc file, chạy máy quét:
   `python scripts/check.py <file...>` (không có file thì đọc stdin; mỗi dòng là một đoạn). Script tự đọc, ghi UTF-8 nên gọi thẳng, không đặt biến môi trường phía trước. Không chạy được thì nói trong lời giao.
   Máy quét bắt từ, dấu câu, khoảng trắng, nhịp câu (đoạn có câu dài đều nhau, nhiều câu liền nhau mở cùng một từ), đoạn trùng nguyên văn và hai dạng tính sai phần trăm (E4). Nó không có từ điển nên không bắt lỗi chính tả, và không bắt được lỗi nội dung.
3. Đọc lại theo nhóm A (nội dung) bên dưới, vì đây là phần máy không bắt được. Với mỗi đoạn, hỏi: đoạn này có nói điều gì
   chỉ tài liệu này mới nói được không (tên, số, ngày, việc cụ thể)? Câu thay tên dự án khác vào vẫn đúng là câu rỗng (A9).
4. Báo cáo, đồ án hay tài liệu kể kết quả của một dự án: rà soát thêm theo nhóm R, dù viết mới hay sửa bản có sẵn, dù có mẫu của nơi nhận hay không.
   Khi biên tập bài có sẵn, trước khi sửa, kiểm từng dẫn chiếu trong phạm vi được giao, kể cả câu định giữ. Đối chiếu từng vế với đích về đối tượng, số liệu, điều kiện và phạm vi. Nếu dẫn sai và xác định được nơi chứng minh trọn từng vế, sửa và dẫn đủ các đích, rồi báo lại. Nếu thiếu căn cứ, có mâu thuẫn hoặc chưa đọc được đích, giữ nhận định và dẫn chiếu, giao bản nháp và hỏi rõ phần cần xác nhận. Quy tắc giữ này ưu tiên hơn chỉ dẫn đổi hoặc bỏ ý. Chỉ hiệu chỉnh nhận định khi được giao rõ, có căn cứ xác định và báo rõ thay đổi.
5. Sửa. Giữ nguyên nghĩa và số liệu, không thêm thông tin không có trong bản gốc. Câu đã ổn thì để nguyên.
   Khi gộp hoặc rút câu, đối chiếu từng kết quả với đối tượng, điều kiện và đơn vị ban đầu. Giữ số đo tác giả dùng để phân tích dù có thể tính lại từ số khác. Nếu chuyển dẫn nguồn, kiểm người đọc còn xác định được nguồn chứng minh cho câu, hàng hay cột nào. Báo rõ chỗ chuyển làm thay đổi phạm vi trích dẫn.
6. Sửa bài có sẵn thì so nghĩa với bản gốc sau lần sửa cuối, trên `.docx`, `.md` hoặc `.txt`:
   `python scripts/compare_text.py <bản gốc> <bản đã sửa>` (có số liệu gốc dạng chữ thì thêm `--so-lieu <tệp hoặc thư mục>`).
   Script nêu câu trước, câu sau, chỗ số liệu, điều kiện, nhận định hay nguồn có thể đã mất; nó không sửa tệp và không kết luận đạt. Đọc từng điểm cùng nguồn của câu đó, đọc cả danh sách “máy không thấy dấu hiệu”, rồi tự quyết: giữ bản sửa, trả lại phần mất hay hỏi tác giả. Nghĩa không đổi thì giữ, không sửa để danh sách ngắn lại. Lời giao gọi đúng tên chỗ đổi nội dung, không gộp vào “đổi trật tự từ”, và nói phần script chưa đọc được.
7. Nếu kết quả là tệp Word (.docx): dùng thêm skill docx-layout. Máy quét của skill đó chạy luôn `check.py` trên chữ của tệp.
8. Khi sửa theo góp ý, mở lại đúng bản sắp giao sau lần lưu cuối. Đối chiếu từng yêu cầu với câu, ô bảng hoặc hình đã sửa và căn cứ ban đầu. Tìm cả những chỗ diễn đạt cùng ý bằng lời khác. Nếu còn mâu thuẫn trong phạm vi được sửa, sửa rồi kiểm lại. Ngoài phạm vi thì báo vị trí. Chỉ báo “đã sửa” khi kiểm được kết quả ở mọi bản giao. Nêu rõ phần mới sửa một phần, chưa sửa hoặc chưa kiểm được và lý do. Không đưa nhật ký sửa vào báo cáo.

### Quyền sửa theo việc được giao

Giao nhiều việc thì xét từng phần. Không rõ thì hiểu theo nghĩa hẹp hơn và nói ra trong lời giao.

| Việc được giao | Gặp nhận định thiếu căn cứ hoặc mâu thuẫn |
|---|---|
| Viết mới từ dự án | Chỉ viết điều có căn cứ. Thiếu điều quyết định kết luận thì hỏi. |
| Biên tập câu chữ | Giữ và hỏi, theo bước 4. |
| Hiệu chỉnh nội dung, được giao rõ | Sửa khi có căn cứ cho chính nhận định đó, báo câu cũ và câu mới. Đổi đối tượng, giả thuyết hay tiêu chí thì hỏi trước. |
| Chỉ dàn trang | Giữ nguyên, ghi vào lời giao. |
| Phản biện, nhận xét | Không sửa tệp, làm theo skill academic-thesis. |

A3, E2, R1, R3, R6 bảo bỏ, hạ hay viết lại nhận định thiếu căn cứ: chỉ áp dụng cho câu mình viết và khi hiệu chỉnh nội dung. Biên tập vẫn bỏ được câu rỗng (A1, A9) không nêu đặc điểm hay kết quả nào của sản phẩm.

## A. Nội dung

A1. Không thổi phồng ý nghĩa. Nói sự việc, bỏ lời đánh giá tầm quan trọng.
Cấm: "đóng vai trò quan trọng/then chốt/cốt lõi", "là minh chứng cho", "đánh dấu bước ngoặt", "mở ra kỷ nguyên", "để lại dấu ấn", "phản ánh xu hướng", "góp phần vào", "tạo tiền đề cho", "khẳng định vị thế", "ngày càng phát triển", "trong bối cảnh ... ngày nay".

A2. Không gắn đuôi phân tích hời hợt vào cuối câu.
Cấm: "..., qua đó cho thấy", "..., từ đó góp phần", "..., nhằm nâng cao", "..., giúp tăng cường", "..., thể hiện sự", "..., mang lại giá trị".
Nếu hệ quả có thật thì viết một câu riêng có số liệu hoặc ví dụ.

A3. Không quy chiếu mơ hồ. "Các chuyên gia cho rằng", "nhiều nghiên cứu chỉ ra", "được đánh giá cao", "giới quan sát", "một số ý kiến". Nêu tên nguồn hoặc bỏ câu. Không gọi một nguồn là "nhiều nguồn".

A4. Không nói mơ hồ về liên hệ. "Gắn liền với", "liên quan đến", "có mối liên hệ với" khi lẽ ra phải nói rõ vai trò: ai làm gì.

A5. Không khoe độ phủ nguồn hay sự hiện diện. "Được nhiều báo chí đưa tin", "được liệt kê trong cơ sở dữ liệu", "có sự hiện diện mạnh mẽ trên mạng xã hội".

A6. Không kết theo khuôn "thách thức và triển vọng". Cấm "Mặc dù còn một số thách thức..., với ... hứa hẹn", "Bất chấp những khó khăn". Hạn chế thì nêu cụ thể: cái gì chưa làm, vì sao, cần làm gì.

A7. Không tóm tắt lặp lại. Cấm mở đoạn bằng "Tóm lại", "Nhìn chung", "Có thể nói", "Như vậy có thể thấy" để nhắc lại điều vừa viết. Không thêm mục "Kết luận" cho một phần ngắn. Không viết đoạn giới thiệu ngay dưới tiêu đề chương, mục, tiểu mục để kể trước phần đó sẽ viết gì ("Chương này trình bày…", "Phần này đặc tả…", "Hình 3.12 và Hình 3.13 là hai sơ đồ…"); sau tiêu đề đi thẳng vào mục con đầu tiên hoặc nội dung. Không thay đoạn đó bằng một câu dẫn ngắn hơn hay một danh sách đề mục. Tiểu kết không mở bằng "Chương 1 đã trình bày…" và không kết bằng câu giới thiệu chương sau ("Chương 2 trình bày…"): giữ kết quả, quyết định, hạn chế. Câu đầu mục có thông tin riêng (nguồn, phạm vi, phiên bản, số lượng) thì giữ: đừng bỏ chỉ vì vị trí. Phần Mở đầu và Kết luận có sẵn thì giữ, trừ khi được giao đổi cấu trúc; viết mới thì theo dàn ý được giao. Máy quét báo ba dạng trên (A7); sửa báo cáo có sẵn thì đọc phần ngay sau từng tiêu đề và câu cuối trước khi sang chương. Hai đoạn giống hệt nhau trong một bài thường là dán trùng: máy quét báo đoạn từ 40 ký tự lặp nguyên văn, và câu từ 4 từ lặp ở ngay đoạn sau. Trong tệp Word, hai ô bảng khác nhau cùng chữ (hai ca kiểm thử cùng kết quả mong đợi) không bị coi là dán trùng. Ý lặp mà chữ khác (chương 3 kể lại chương 2) thì phải đọc mới thấy; giữ lại khi đó là phần tóm tắt có chủ ý, như mở đầu chương nhắc kết quả chương trước trong một câu.

A8. Không giọng quảng cáo. Cấm: "nổi bật", "vượt trội", "hàng đầu", "đột phá", "toàn diện", "liền mạch", "mạnh mẽ", "tối ưu" (khi không đo), "đa dạng", "phong phú", "sôi động", "tuyệt vời", "nằm giữa lòng", "cam kết mang đến".

A9. Không viết câu ai cũng viết được. "Hệ thống giúp nâng cao hiệu quả quản lý", "giao diện thân thiện, dễ sử dụng", "đáp ứng nhu cầu thực tế" đúng với mọi đồ án nên không nói gì. Thay bằng việc cụ thể và số đo: "giám thị tạm dừng 30 thí sinh bằng một lần bấm", "200 thí sinh mô phỏng nộp bài, không ghi nhận phản hồi 5xx". Câu chỉ giải thích điều hiển nhiên ("lưu bài tự động rất quan trọng vì giúp không mất bài") thì cắt; bản nháp do máy viết thường bỏ được khá nhiều câu loại này mà không mất ý. Máy quét báo vài cụm hay gặp ("đáp ứng nhu cầu thực tế", "giao diện thân thiện, dễ sử dụng", "nâng cao hiệu quả quản lý"). Câu có số đo hay ví dụ cụ thể đi kèm thì giữ; không có thì thay bằng chi tiết thật hoặc bỏ, không bịa ví dụ để câu nghe tự nhiên.

## B. Từ ngữ và ngữ pháp

B1. Tránh từ vựng AI. Một từ lẻ chưa phải lỗi, cụm nhiều từ dày đặc mới là dấu hiệu mạnh. Chỉ dùng khi đúng nghĩa đen.
"Bên cạnh đó"/"Ngoài ra"/"Đặc biệt" mở câu liên tiếp, "đáng chú ý", "nhấn mạnh", "làm nổi bật", "bức tranh", "hành trình", "hành trang", "không ngừng", "chiều sâu", "đa chiều", "thúc đẩy", "tận dụng", "nâng tầm", "trao quyền", "khai phá", "tầm nhìn".
Mở câu bằng "Hơn nữa", "Thêm vào đó", "Mặt khác" liên tiếp trong một đoạn cũng là dấu hiệu.

B2. Dùng "là" và "có". Không thay bằng "đóng vai trò là", "được xem như", "đóng vai trò như", "sở hữu", "tự hào có", "mang đến". "Redis là bộ nhớ đệm của hệ thống" thay cho "Redis đóng vai trò như bộ nhớ đệm của hệ thống".

B3. Không song song phủ định. Cấm "không chỉ... mà còn", "không phải X mà là Y", "không ..., không ..., chỉ có ...", "Y thay vì X" dùng để nhấn mạnh. Chỉ được dùng "X chứ không Y" khi người đọc thật sự có thể hiểu nhầm thành Y.

B4. Không ép bộ ba. Liệt kê đúng số ý có thật. Không chuỗi ba tính từ hay ba cụm ngắn cho tròn câu.

B5. Không đổi từ đồng nghĩa liên tục để gọi cùng một đối tượng. Đã gọi là "hệ thống" thì giữ "hệ thống", đừng luân phiên "nền tảng", "giải pháp", "ứng dụng". Thuật ngữ và chữ viết tắt cũng giữ một cách viết trong cả bài; một từ chỉ gọi một cấp (đã gọi Reading and Writing là “phần thi” thì không gọi part là “phần”), thuật ngữ giữ nguyên tiếng Anh (“part”) thì giải thích một lần ở lần xuất hiện đầu tiên, kể cả khi lần đó nằm ở chương đầu; chữ viết tắt giải thích ở lần đầu ("cơ sở dữ liệu (CSDL)"), trừ khi người đọc chắc chắn đã biết (API, HTTP). Máy quét báo tên công nghệ viết hoa nhiều kiểu trong cùng bài ("PostgreSQL" và "PostgreSQl"); sửa về cách viết chính thức của tên đó, không theo cách xuất hiện nhiều hơn.

B6. Nhịp câu tự nhiên. Trộn câu dài và ngắn theo ý; đoạn dài ngắn khác nhau theo lượng ý, không đoạn nào cũng 3–4 câu. Câu dài bằng nhau suốt một đoạn là dấu hiệu cần xem lại: máy quét báo đoạn từ 5 câu có độ lệch độ dài dưới 25 % độ dài trung bình. Ngưỡng 25 % là mặc định của skill, chọn để ít báo nhầm văn người viết, không phải kết quả nghiên cứu. Không mở ba câu liền nhau bằng cùng một từ, không kết mỗi đoạn bằng một câu đúc kết, không câu khẩu hiệu cụt lủn.

B7. Trong báo cáo, ưu tiên từ dễ hiểu, phù hợp với chuyên ngành và người đọc: "viết" hơn "chấp bút", "dùng" hơn "tận dụng", "thử" hơn "nỗ lực", "chuyển" hơn "di dời", "mất" hơn "qua đời" (trừ khi văn cảnh cần trang trọng). Khi thay cách nói khẩu ngữ, giữ nguyên ý nghĩa, tần suất, điều kiện và mức độ chắc chắn: “mạng hay rớt” thành “mạng thường mất kết nối”, không thành “mạng mất kết nối”. Dễ hiểu không phải là văn nói: “máy chủ lo hết phần tính phạt” viết thành “máy chủ tính toàn bộ tiền phạt”; hình ảnh ví von thay bằng việc xảy ra. Máy quét không bắt được nhóm này, phải đọc. Giữ giọng tác giả, lời trích dẫn, lời người tham gia khảo sát, nhãn giao diện và thuật ngữ chuyên môn. Lời thuyết trình có thể dùng cách diễn đạt tự nhiên như khi nói. Được nói khẳng định cụ thể ("là hệ thống duy nhất", "lần đầu tiên") khi đúng, và được dùng "khá", "có lẽ", "thường" khi thật sự không chắc.

B8. Không câu khởi động, câu tự khen, câu hỏi tự trả lời. "Vấn đề là...", "Điều đáng nói là...", "Hãy cùng tìm hiểu...", "Và đó chính là điều quan trọng.", "Kết quả? ...", "Dù bạn là X hay Y...", "Nhanh. Gọn. Rẻ." (mảnh câu ghép cho kịch tính), "bớt X, thêm Y". Bắt đầu ngay ở câu có thông tin; câu có ý thì để ý tự nói.

B9. Tiếng Việt: không Hán Việt hóa và Tây hóa câu. "Một cách hiệu quả/toàn diện/nhanh chóng" thường bỏ được hoặc thay bằng con số; "tối ưu hóa" khi chưa đo hiệu quả thì chỉ nêu thao tác đã thực hiện nếu có bằng chứng (“thêm chỉ mục cho cột mã sách”), còn nếu mới là mục tiêu thiết kế thì giữ cách diễn đạt về mục tiêu (“được thiết kế để giảm thời gian tìm”); "mang lại nhiều giá trị tinh thần", "bài học quý báu" thì nói ra cụ thể. Câu nhiều mệnh đề phụ nối bằng "đồng thời", "trong khi đó", "bên cạnh đó" thì tách ra. Báo cáo không gọi người đọc là "bạn"; “bạn” trong phiếu khảo sát, lời trích, nhãn giao diện thì giữ. Người viết tự xưng (tôi, em, nhóm, chúng em) theo mẫu hay quy định của trường; biên tập thì giữ cách xưng đang có nếu hợp mẫu. Xưng theo người đã làm việc đó, cùng một vai thì cùng một cách xưng: “Nhóm xây dựng ứng dụng, em phụ trách kiểm thử” là đúng khi có căn cứ, không phải lỗi đổi ngôi. Chưa rõ ai làm thì hỏi (R4), không nhận phần của người khác; bảng phân công chưa chứng minh đã làm. Việc phần mềm làm thì chủ ngữ là phần mềm. Không viết thay lời cam đoan, lời xác nhận đóng góp hay chữ ký. Lời cảm ơn trang trọng hơn thân bài và không mở câu nào cũng bằng “Em cảm ơn”; ai giúp việc gì thì giữ đúng điều tác giả cho biết, không thêm công lao cho câu hay hơn. Viết hoa đúng tên riêng tiếng Việt ("Tết Nguyên đán").

B10. Không khoảng ước lượng giả. "Mất 5–10 phút", "tăng 20–30 %" khi đã có số đo thật thì ghi số đo ("mất 7 phút ở lần chạy ngày 22/10"). Khoảng chỉ dùng khi đúng là có biên (thời lượng theo quy định, kết quả của nhiều lần đo) và ghi luôn biên đó từ đâu ra: “5–10 phút qua 12 lần chạy, nhật ký ngày 22/10”. Khoảng không rõ xuất xứ thì hỏi người viết lấy số đo, không tự thu về một số.

## C. Dấu câu và trình bày

C1. Không dùng dấu gạch ngang dài (—) để chèn hay nối ý. Thay bằng dấu phẩy, ngoặc đơn, dấu hai chấm, chấm phẩy hoặc tách câu. Gạch nối ngắn (–) trong khoảng số ("tr. 3–4") và cặp thuật ngữ ("đối tượng – quan hệ") vẫn dùng bình thường.
Lưu ý: bỏ dấu gạch dài chưa đủ. Dùng cả chấm phẩy, ngoặc đơn, dấu hai chấm khi đúng chức năng; đoạn chỉ có dấu phẩy và dấu chấm thường đọc đơn điệu. Không dựa vào dấu câu để đoán ai viết văn bản. (The Economist, 2026, qua tóm tắt của hrih.si, nhận xét văn chatbot ít dấu chấm phẩy và ngoặc đơn hơn văn người.)

C2. Ngoặc kép theo quy ước sẵn có của tài liệu. Trong mã nguồn và lệnh thì dùng ngoặc thẳng (" '). Trong tài liệu Word thì dùng ngoặc cong “ ” và ’, vì Word tự đổi khi người gõ; ngoặc thẳng trong .docx cho thấy chữ được dán từ nơi khác (hàm `smart_quotes` của skill docx-layout). Không trộn hai kiểu trong một văn bản.

C3. Tiêu đề viết hoa kiểu câu: "Thiết kế cơ sở dữ liệu", không "Thiết Kế Cơ Sở Dữ Liệu".

C4. Không in đậm rải rác trong văn xuôi.

C5. Trong văn xuôi không dùng danh sách gạch đầu dòng có nhãn in đậm kiểu "**Hiệu năng:** ...". Viết thành đoạn, hoặc dùng bảng khi dữ liệu thật sự có dạng bảng. Danh sách chỉ dùng cho các mục thật sự song song (các bước, các mục tiêu đã đánh số trong đề cương): không đặt danh sách sau mọi tiêu đề, không phải lúc nào cũng 3–5 mục dài bằng nhau, và không thay đoạn văn bằng chuỗi danh sách nối nhau.

C6. Không emoji ở đầu tiêu đề hay mục danh sách.

C7. Đúng định dạng của nơi nhận: không Markdown (`**`, `#`, `---`, ``` ``` ```) trong văn bản dán vào Word. Không dùng nhiều tiêu đề cấp 1.

C8. Không ký tự ẩn: dấu cách độ rộng 0 (U+200B, U+200C, U+200D), dấu gạch mềm (U+00AD), BOM (U+FEFF) trong chữ. Máy kiểm tra văn AI coi chúng là dấu hiệu văn máy. Muốn đường dẫn dài xuống dòng ở "/" thì chèn ngắt dòng thật tại chỗ cần, không rải ký tự ẩn. Dấu cách không ngắt (U+00A0, Ctrl+Shift+Space trong Word) thì được dùng, ví dụ trong "[12, tr. 13]".

C9. Khoảng trắng: không cách trước dấu phẩy, chấm phẩy, hai chấm, chấm than, chấm hỏi; không để hai dấu cách liền nhau giữa chữ. Máy quét bắt cả hai, trừ trong khối mã.

## D. Lời chatbot lọt vào văn bản

D1. Không câu giao tiếp với người dùng: "Chắc chắn rồi!", "Dưới đây là...", "Hy vọng điều này hữu ích", "Bạn có muốn...", "Hãy cho tôi biết", "Bạn hoàn toàn đúng!", "Trước khi nộp, hãy kiểm tra...".

D2. Không rào đón về nguồn: "thông tin cụ thể còn hạn chế", "chưa được công bố rộng rãi", "dựa trên thông tin hiện có", "cần lưu ý rằng", "điều quan trọng là", "... nên được hiểu là ... thay vì ...", "tự nó không chứng minh ...", "không nên nhầm lẫn với". Từ giữa 2026 chatbot hay thêm "khung sửa sai": "X nên được hiểu là truyền thống thay vì sự thật", "điều này không đủ để khẳng định...", "nên phân biệt với...". Không có nguồn thì không viết câu đó; có nguồn thì nói điều nguồn nói.
D2 không áp dụng cho giới hạn có căn cứ của chính kết quả. “Mới đo trên 3 máy nên chưa suy rộng cho cả phòng thi” là thông tin người đọc cần, giữ lại. Chỉ cắt lời rào không nêu được giới hạn cụ thể nào. Quy ước đọc bảng thì ghi ngắn dưới bảng (“Ô trống: tài liệu không đề cập”), không kể trong bài là mình đã tránh suy diễn thế nào.

D3. Không để lại chỗ trống mẫu hay chữ hướng dẫn của mẫu trường: "<Họ và tên sinh viên>", "[Điền tên]", "(nếu có)", "2026-XX-XX", "INSERT_SOURCE_URL", "example.com/source1".

D4. Không nhắc mốc dữ liệu huấn luyện, không "với tư cách là một mô hình AI", không câu bị cắt ngang ở cuối.

D5. Khi tóm tắt việc đã làm hay đã sửa (phần kết quả, nhật ký công việc, lời giao bản sửa), nói cụ thể đã làm gì. Không viết "tinh chỉnh để đảm bảo rõ ràng, mạch lạc, tuân thủ chuẩn".

## E. Trích dẫn

E1. Chỉ trích nguồn có thật và đã kiểm. Sách có số trang. DOI, ISBN phải đúng. Bỏ `utm_source=` khỏi URL. Không gán cho nguồn một nhận định mà nguồn không nói.

E2. Không bịa bất cứ thông tin nào. Mỗi số liệu, ngày tháng, tên, định nghĩa, quy định hay nhận định không phải hiểu biết phổ thông phải có nguồn được trích ngay tại câu đó (theo kiểu trích dẫn của tài liệu, ví dụ IEEE "[3, tr. 15]"). Kết quả của chính người viết (số đo, kiểm thử, ảnh chụp) thì nói rõ đo khi nào, ở đâu, bằng cách nào. Không tìm được nguồn thì không viết câu đó và báo người dùng là thiếu nguồn; không "làm tròn" bằng một nguồn gần giống, không suy ra số liệu nguồn không có.

E3. Danh mục tài liệu tham khảo không ghi ngày truy cập (“truy cập 26/11/2026”, “Accessed: Nov. 26, 2026”): ghi tác giả, tên, nơi công bố, năm hoặc ngày ban hành và đường dẫn là đủ. Đây là quy ước của skill. Nơi nhận yêu cầu ghi ngày truy cập (mẫu của trường, kiểu trích dẫn bắt buộc) thì làm theo nơi nhận.

E4. Số suy ra (tổng, hiệu, trung bình, phần trăm, số lần) phải tính lại từ số gốc trước khi viết. Giảm từ 10 % xuống 8 % là giảm 2 điểm phần trăm, tức 20 % so với ban đầu, không phải 50 % hay 2 %. 10 trong 20 sinh viên hoàn thành là 50 %, không phải 80 %. Máy quét chỉ bắt hai dạng câu: “từ X % xuống Y %, giảm Z % (hoặc Z điểm phần trăm)”, kiểm chiều tăng giảm và đơn vị của những số mà câu gọi là mức thay đổi; và “X trong Y …, đạt Z %”, “X/Y (Z %)”, “tức Z %”. Số của chỉ số khác trong cùng câu thì bỏ qua; tổng, trung bình, số trong bảng so với số trong đoạn phải tự tính lại.

E5. Nguồn tiếng Việt. Khi nội dung phù hợp, ưu tiên tài liệu tiếng Việt và công trình của tác giả Việt Nam đã đăng ở nơi kiểm được (tạp chí của trường, hội nghị trong nước). Chỉ trích khi đã đọc phần hỗ trợ đúng câu đang viết. Không đoán quốc tịch tác giả từ tên. Tài liệu gốc của API, thư viện, tiêu chuẩn thì giữ nguồn gốc. Kết quả của nghiên cứu khác không dùng để chứng minh hiệu quả của đồ án.

## R. Rà soát nội dung báo cáo

Viết hoặc sửa xong, đọc lại ba lượt trước khi giao: biên tập viên (câu chữ, thuật ngữ, lời nhắn còn sót, đoạn lặp: R6, R7), giảng viên phản biện (mục tiêu, bằng chứng, lý do chọn, giới hạn, khả năng tái hiện: R1–R5) và người chế bản (ảnh, số tự động, liên kết, trang PDF: F10 của docx-layout). Mỗi lượt chỉ đóng một mục khi có kết quả kiểm tương ứng. Lúc thu thập đã ghi nguồn của từng thông tin thì dùng bản ghi đó; sửa bản có sẵn thì đối chiếu với dự án hoặc tài liệu người dùng đưa.

R1. Trạng thái chức năng. Chức năng viết là đã làm phải thấy trong mã, commit hoặc kết quả chạy. Có trong kế hoạch mà không thấy trong mã thì ghi là dự kiến hoặc bỏ. Câu nói về cả quá trình (“chức năng nào cũng được kiểm thử trước khi lưu”) cần lịch sử làm việc hoặc lời tác giả; bộ kiểm thử hiện có chưa đủ.

R2. Số liệu. So từng số với nguồn đã ghi lúc đọc và đo. Tính lại số suy ra (E4). Số nhắc lại trong đoạn phải khớp số trong bảng, tổng và trung bình phải khớp các dòng. Tên công nghệ, trạng thái chức năng, mục tiêu và số liệu phải giống nhau giữa các chương. Hai nguồn ghi khác nhau thì không tự chọn một số cho xong: ghi cả hai cùng nguồn, thời điểm, cách đo, hoặc hỏi tác giả số nào đúng.

Khi tổng hợp kiểm thử, phân biệt tổng số ca, số đã chạy, đạt, không đạt và bỏ qua: số đã chạy bằng đạt cộng không đạt, cộng thêm bỏ qua thì ra tổng. Chỉ áp dụng phép cộng khi các trạng thái đã bao phủ toàn bộ số ca. Nếu công cụ kiểm thử có trạng thái khác (lỗi thiết lập, bị hủy, dự kiến thất bại) thì giữ nguyên cách phân loại của nguồn và giải thích riêng. Giữ riêng kết quả từng lần chạy và điều kiện tương ứng. Khi rút gọn cho Tóm tắt hoặc Kết luận, không làm người đọc hiểu ca chưa chạy là ca đã đạt: “340 ca đạt trong 352 ca đã chạy, 8 ca bỏ qua vì thiếu máy in” thay cho “bộ kiểm thử có 360 ca”. Không rõ vì sao bỏ qua thì chỉ ghi số.

Chỉ số đánh giá (HR@K, MRR, độ chính xác, giá trị p) phải khớp với định nghĩa ghi trong bài: công thức, độ dài danh sách K, mẫu số, lượt không trúng tính thế nào. Kiểm giới hạn toán học từ chính bảng kết quả. Ví dụ bảng chỉ cho số lượt trúng tích lũy trong top 1, 3, 5, 8: MRR@8 lớn nhất có thể có được khi mỗi lượt trúng ở top 1 tính 1, mỗi lượt mới trúng giữa hai mốc tính như nằm ở hạng tốt nhất của khoảng đó (từ top 1 tới top 3 là hạng 2, tính 1/2), cộng lại rồi chia cho số lượt. MRR trong bài lớn hơn cận này thì hoặc công thức trong bài sai, hoặc số được tính trên phạm vi khác (toàn danh sách chứ không chỉ 8 vị trí đầu): đối chiếu dữ liệu thứ hạng gốc, không lấy cận trên thay cho kết quả đo và không sửa số cho lọt. Phép kiểm định ghi rõ giả thuyết, cái được hoán vị hay lấy mẫu lại, số lần lặp, cách tính p; nhiều lượt thử của cùng một người thì nói đơn vị lấy mẫu là lượt hay người. Mỗi số đo ghi đúng điểm bắt đầu và điểm kết thúc mà mã đo dùng: đọc mã đo trước khi viết nhãn bảng, vì “máy khách nhận tín hiệu” khác “màn hình đổi”, và “công cụ không ghi nhận phản hồi 5xx” khác “máy chủ không có lỗi nào”. Một hàng bảng chỉ chứa một đại lượng (không trộn trung vị của lượt này với cực đại của lượt kia). Phân vị 99 không phải giá trị lớn nhất: “mọi lượt đều dưới 0,2 giây” chỉ viết được khi có giá trị lớn nhất từ dữ liệu đo. Những từ khái quát như “vẫn như cũ”, “đều”, “tối đa”, “không đổi” phải khớp đúng hàng, cột, nhóm thử và đại lượng trong bảng (12 676 và 12 654 yêu cầu là khác nhau). Kết luận về công suất chỉ trong điều kiện đã thử: một máy xách tay chạy cả công cụ tạo tải trong 3 phút chưa nói được gì về máy chủ thật. Sửa một nhận định ở phần phân tích thì tìm lại nó ở Tóm tắt, tiểu kết, bảng đối chiếu mục tiêu và Kết luận. Công thức lý thuyết khác cấu hình chạy thật (ví dụ IDF có làm trơn) thì mô tả cái đã chạy. Thử bằng trình duyệt hay kịch bản mô phỏng thì nói rõ là mô phỏng, không viết “nhiều người dùng thao tác thật”; số người mô phỏng khác số người trực tiếp tham gia. Nhận xét kết quả nêu số cụ thể (“cả hai lần đạt 17/17; thời gian tạm dừng cả phòng tăng từ 224 ms lên 420 ms”) thay cho “một số số đo lệch”, và hai lần quan sát chưa đủ để quy nguyên nhân. Thiếu mã hay dữ liệu để kiểm thì không tự điền thông số: đưa thành câu hỏi cho tác giả (R4).

R3. Mục tiêu, bằng chứng, kết luận. Làm sau khi viết xong cả bài và trước khi giao, trên một bảng nháp để ngoài báo cáo. Mỗi hàng là một câu kết luận ở Tóm tắt, tiểu kết hay Kết luận, đặt cạnh nguyên văn mục tiêu, câu hỏi hay chỉ tiêu nó trả lời và bằng chứng ở phần kết quả. Rồi tìm năm chỗ lệch:

- Mức hoàn thành. Giữ đúng mức của từng mục tiêu: đạt, đạt trong điều kiện nào, đạt phần nào, chưa đạt, chưa đánh giá. Các mức khác nhau không gộp thành “bốn trong năm mục tiêu đã đạt”. Phần chưa kiểm có phải điều kiện bắt buộc của mục tiêu không thì đọc lại nguyên văn đề cương.
- Đối tượng đo. Chỉ tiêu và phép đo phải cùng đối tượng, sự kiện bắt đầu, sự kiện kết thúc và điều kiện. Máy chủ trả lời trong 0,3 giây chưa cho biết màn hình thủ thư đổi sau bao lâu. Chỉ có phép đo gần giống thì ghi chỉ tiêu đó chưa đo. Chế độ dự phòng theo thiết kế có thể vượt chỉ tiêu (hỏi lại 10 giây một lần, chỉ tiêu 5 giây) thì nói ra.
- Phạm vi khẳng định. Với “luôn”, “không thể”, “không ai”, “không mất”, “bảo đảm”, hỏi căn cứ thuộc loại nào: cơ chế được thiết kế, hành vi đã thấy khi thử, hay tính chất đúng trong mọi trường hợp. Các từ này không sai sẵn: khóa duy nhất trong cơ sở dữ liệu đủ để viết “không thể có hai thẻ cùng mã”. Căn cứ hẹp hơn thì viết cơ chế làm gì, trong điều kiện nào.
- Câu hỏi bỏ ngỏ. Mỗi câu hỏi, mục tiêu ở chương đầu có câu trả lời ở Kết luận, kể cả khi câu trả lời là chưa đánh giá. Kết quả không ứng với câu hỏi nào vẫn được nêu, nhưng không thay cho câu trả lời còn thiếu.
- Hai nơi nói khác nhau. Dữ liệu hay cơ chế được nhắc ở nhiều chương thì đặt các câu đó cạnh nhau, dù không có số nào lệch. Câu khái quát ở bảng yêu cầu có ngoại lệ ở phần hiện thực thì câu khái quát phải nêu ngoại lệ. Đối chiếu mã hay dữ liệu trước khi sửa, không chọn câu nghe hợp lý hơn.

Biên tập bài có sẵn thì giữ và hỏi theo bước 4. Lập xong bảng chưa phải là xong: sửa từng chỗ lệch trong bài, rồi đọc lại câu đó ở mọi nơi nó xuất hiện. Lời giao nêu chỗ đã sửa và chỗ chưa xử lý được; chưa làm bước này thì cũng nói.

R4. Lý do thiết kế. Với mỗi lựa chọn chính về kỹ thuật, phương pháp hay cách đo, tìm trong hồ sơ vì sao chọn, đã thử thế nào, kết quả đúng trong điều kiện nào. Không tự đặt lý do, không dựng phương án đã loại hay trải nghiệm của tác giả.

Khi báo cáo phải giải thích một lựa chọn thiết kế, phân biệt lý do nhóm đã xác nhận với nhận xét về sự phù hợp. Nếu chưa tìm thấy lý do, nói rõ một lần tại chỗ phân tích, hỏi tác giả trong lời giao và để phần căn cứ ở trạng thái chờ xác nhận trong bảng mục tiêu và kết luận. Chỉ gọi một đặc tính là yêu cầu khi có căn cứ. Khi biên tập, giữ nhận định gốc và hỏi theo quyền được giao.

Ví dụ, phương án gợi ý và câu trả lời mẫu do AI hoặc người khác soạn chưa phải lời xác nhận của tác giả, kể cả khi người dùng gửi lại nguyên văn. Chỉ gán trải nghiệm, động cơ và quyết định cá nhân khi tác giả xác nhận nội dung đó đúng với mình. Nếu chưa rõ, hỏi lại hoặc chỉ phân tích sự phù hợp. Khi hỏi, để câu hỏi mở (“vì sao nhóm chọn MySQL?”), không kèm sẵn một lý do để tác giả gật.

Soát các câu mình viết kể nhóm làm gì kèm “vì”, “do”, “nên”, “để”: vế lý do phải có trong hồ sơ, dù nghe hợp lý. Không có thì chỉ kể việc đã làm, hoặc nhận xét về chính công cụ, phương pháp: “SignalR báo cho trình duyệt ngay khi có thay đổi” thay cho “Nhóm cần báo ngay nên dùng SignalR”. Hồ sơ im lặng thì viết “tài liệu hiện có chưa nêu lý do”. “Nhóm chưa ghi lại”, “nhóm chưa so sánh” là khẳng định thay tác giả, chỉ dùng khi hồ sơ nói vậy.

Câu hỏi ở R4 không hỏi giữa chừng. Chúng nằm trong câu trả lời cuối, để người dùng trả lời một lần cho cả tài liệu. Tác giả đã trả lời là không nhớ hoặc không có dữ liệu thì không hỏi lại: ghi điều đó thành giới hạn trong tài liệu và nêu trong lời giao.

R5. Bản nháp. Còn chỗ chờ tác giả ở chương chính (số đo hay lý do thiết kế chưa hỏi được, hoặc đã hỏi mà chưa có câu trả lời) thì câu trả lời khi giao gọi tệp là bản nháp và liệt kê các chỗ đó, không nói tệp đã sẵn sàng nộp. Điều tác giả đã xác nhận là không có (chưa từng đo, không nhớ lý do) không còn là chỗ chờ: tài liệu ghi nó thành giới hạn, mục tiêu liên quan ghi là chưa đánh giá theo R3. Hết là bản nháp chưa có nghĩa là nộp được: đề cương hay mẫu của nơi nhận bắt buộc một mục mà tài liệu ghi là chưa đánh giá (ví dụ đo tải) thì lời giao nói rõ yêu cầu nào chưa đáp ứng. Agent không tự nhận tài liệu đủ điều kiện nộp; chỉ liệt kê những yêu cầu đã đối chiếu và kết quả.

R6. Hiệu đính. Đọc từng câu như người sửa bài: lỗi chính tả và gõ nhầm ("đăng nhặp"), dấu thanh đặt sai, từ lặp thừa, câu thiếu chủ thể hành động, dấu câu. Máy quét không có từ điển nên không thay được bước này. Giữ nguyên tên riêng, mã nguồn, tên gói phần mềm (`MySql.EntityFrameworkCore`), nhãn giao diện đúng như trên màn hình (*Audio is Playing*), thuật ngữ đúng ngữ cảnh; hai từ giống nhau có vai trò khác nhau ("người dùng dùng tài khoản") thì viết lại câu chứ không xóa máy móc. Mức chắc chắn của câu đúng với bằng chứng: chưa đo thì không viết "đã chứng minh". Sửa xong thì đọc lại cả câu trong đoạn của nó, không chỉ cụm vừa thay, và chạy lại máy quét. Gặp một lỗi diễn đạt thì tìm cả những cách viết tương tự ở thân bài, ô bảng, chú thích, tóm tắt và phụ lục (ví dụ tìm “máy đã tắt”, “tự nộp”, “khi hết giờ” khi một câu lẫn chủ thể). Đối chiếu ai làm thao tác, cái gì chịu tác động và vào lúc nào. Không thay đồng loạt: chỉ tiêu ở bảng yêu cầu, số đo ở bảng kết quả và câu nhận xét có mục đích khác nhau, mỗi chỗ viết theo vai trò của nó và không chép lại số đo của chỗ kia.

R7. Giọng tác giả. Viết như người làm ra hệ thống, không kể lại việc agent đã đọc mã: “Máy chủ Node.js tính các gợi ý hiển thị trên website” thay cho “Theo mã nguồn hiện tại, hàm X trong tệp Y cho thấy...”. Giữ tên hàm, đường dẫn, phiên bản, câu lệnh khi chúng giúp giải thích một quyết định hay tái hiện một phép đo; bỏ phần liệt kê trùng với bảng. Không biến suy đoán của agent thành trải nghiệm của tác giả (R4). Những thứ thuộc lời giao, không thuộc tài liệu: lời nhắn cho tác giả (“Chờ tác giả bổ sung”, máy quét báo D3; trạng thái chờ xác nhận theo R4 thì giữ), nguồn gốc ảnh (“ảnh chụp từ bản báo cáo trước”), giờ chạy lệnh, thao tác xử lý tệp. Tên bảng, hình nói nội dung (“Kết quả kiểm thử tự động”); thời điểm đo ghi ở đoạn mô tả khi người đọc cần đối chiếu. Hai lần đo thì đặt tên theo thứ tự thời gian (“lần đánh giá thứ nhất”). Ảnh cũ không còn đúng phiên bản thì chụp lại; buộc dùng thì ghi một lần phạm vi minh họa. Dẫn chiếu trong ngoặc như “(Bảng 4.6)” hợp lệ khi câu tự đủ ý và ngoặc chỉ cho biết nơi xem dữ liệu: giữ nguyên, không đổi thành câu dẫn chỉ để bỏ ngoặc. Sửa khi nhiều ngoặc dồn trong một đoạn làm ngắt mạch đọc, hoặc khi ngoặc trộn nội dung với dẫn chiếu: “(tính lũy đẳng, mục 2.2.1)”. Máy quét báo R7 cho ngoặc trộn và cho đoạn có từ ba ngoặc dẫn chiếu; ngưỡng ba là lựa chọn của skill để nhắc đọc lại, không phải quy định học thuật, nên đọc thấy vẫn mạch lạc thì giữ. Hình hay bảng đặt ngay sau đoạn giải thích và có chú thích rõ thì bỏ câu chỉ để nhắc xem hình; nội dung kỹ thuật trong ngoặc hỗn hợp thì viết thành câu (“Gửi lại cùng một yêu cầu không tạo thêm bản ghi. Đây là tính lũy đẳng.”). Khi cần nói rõ quan hệ giữa các phần thì viết thành câu: “Mục 3.5.5 trình bày cách chọn trọng số.”, “Bảng 4.3 cho biết số kiểm thử qua từng đợt, còn Bảng 4.2 là kết quả của đợt cuối.” Đổi đồng loạt sang “Hình … cho thấy” vẫn biến đoạn văn thành danh sách ảnh: viết theo việc người dùng làm, gộp các hình cùng mục đích. Không xóa ngoặc hàng loạt: giữ trích nguồn, đơn vị, ký hiệu. Tên bảng, hình có ngày tháng, kể cả ngày không năm như “08/12”, thì máy quét cũng báo R7; ngày đo nằm ở đoạn dẫn, tên nói nội dung (“Lỗi phát hiện trong lần thi thử đầu tiên”). Câu mở đầu bằng ngày (“Ngày 08/12, hệ thống được kiểm thử lại.”) hay chứa nhiều mốc ngày (“tính đến 08/12, sau ngày 25/11 và ngày 07/11”) kể theo nhật ký: máy đánh dấu để người biên tập xem, không tự xóa. Câu kế hoạch nêu hạn và điều kiện thì giữ đủ ngày. Giữ ngày ở kế hoạch, hồ sơ kiểm thử, trích nguồn, chữ ký; trong lời kể, nói điều thay đổi và vì sao, gọi các lần thử theo thứ tự (“lần thi thử đầu”, “lượt tải thứ hai”) và đặt bảng ánh xạ lần thử với ngày, tệp kết quả một lần. Lần thử là chuỗi riêng của từng loại: không gọi lần thi thử thứ tư là lượt tải thứ tư. Sửa một báo cáo có sẵn thì đọc lại toàn bộ tên bảng, hình và đoạn dẫn, kể cả phần không nằm trong yêu cầu sửa, vì lỗi cũ hay nằm ở đó.

## Không được làm quá tay

- Đây là dấu hiệu, không phải bằng chứng. Văn bản đúng ngữ pháp, trang trọng hay dùng từ nối không tự động là văn AI.
- Không thay máy móc mọi từ trong danh sách bằng từ đồng nghĩa: làm vậy chỉ giấu dấu hiệu chứ không sửa được câu rỗng.
- Công thức không phải câu văn: không đổi tên biến, thứ tự phép tính, ngoặc, dấu, đơn vị. Chỉ sửa câu dẫn vào và đoạn giải thích ký hiệu. Cách trình bày thuộc F14 của docx-layout.
- Thuật ngữ chuyên ngành ("vai trò" trong phân quyền, "tối ưu" khi có số đo) giữ nguyên nếu đúng nghĩa.
- Không cố "lừa" máy dò AI bằng lỗi chính tả, tiếng lóng, từ viết tắt kiểu "kô", "cx": tài liệu trang trọng cần đúng chính tả. Máy dò báo nhầm khá nhiều: Liang và cộng sự (Patterns, 2023) thấy bảy máy dò xếp nhầm trung bình 61 % bài luận TOEFL của người không bản ngữ vào loại văn AI. Thứ người chấm nhận ra là nội dung rỗng và khuôn sáo, nên sửa thứ đó.
- Một dấu hiệu lẻ không chứng minh gì; nhiều dấu hiệu dồn trong một đoạn mới đáng sửa.

## Nguồn (đọc ngày 26/11/2026)

Wikipedia "Signs of AI writing" (bản tháng 10/2026, oldid 1387897756); hrih.si "Signs of AI writing, and how to fix each one" (tổng hợp số liệu của Pew, Reinhart và cộng sự, Kobak và cộng sự, Liang và cộng sự); chín dấu hiệu của Ruben Hassid (13/8/2026, qua ghi chú của Nicolas Deville); findskill.ai "10 dấu hiệu mùi AI" tiếng Việt; The Economist 2026 (qua tóm tắt của hrih.si).
