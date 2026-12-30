# Lộ trình Human Docs

> **Biên tập đúng chuyên môn, trung thực với bằng chứng, phù hợp với ngữ cảnh và tôn trọng tác giả.**

Lộ trình đã được duyệt. Các tiêu chí dưới đây dùng để nghiệm thu từng phiên bản. Kết quả phát hành được ghi trong [CHANGELOG.md](CHANGELOG.md).

Human Docs phục vụ hai nhóm tài liệu:

| Nhóm | Loại tài liệu |
|---|---|
| Học thuật | Báo cáo thực tập, đồ án, khóa luận, nghiên cứu khoa học, slide và lời thuyết trình học thuật |
| Công việc | Báo cáo công việc, báo cáo tiến độ, báo cáo tổng kết |

Báo cáo công việc cần rõ ràng, ngắn gọn và trung thực về kết quả, tiến độ. Các yêu cầu về lập luận nghiên cứu, trích dẫn học thuật và phản biện đồ án chỉ dành cho nhóm học thuật. Email, README và tài liệu hướng dẫn sử dụng nằm ngoài phạm vi.

## 2.12.1 · Phân trang, mục lục và đối chiếu tệp Word (tạm hoãn)

Hoãn ngày 25/12/2026 vì chưa qua nghiệm thu: có phiên thử vẫn gợi ý dựng lại tệp Word khi chưa kiểm chứng. Lỗi giao tệp Word có mục lục còn số trang cũ vẫn tồn tại ở 2.12.0 và 2.13.0, chưa sửa ở 2.14.0. Các ca HD-011 đến HD-014 chờ cùng 2.12.1.

## 2.13.0 · Văn phong học thuật và bằng chứng

Phạm vi chốt ngày 25/12/2026 sau đối chứng gồm ba nhóm: chấp nhận dẫn chiếu hợp lệ (HD-010), đổi khẩu ngữ mà giữ ý nghĩa (HD-009), tách lỗi khỏi đề xuất biên tập (HD-007). Cả ba đã triển khai và được chấp nhận phát hành có ngoại lệ, giới hạn ghi trong [kết quả nghiệm thu](specs/2.13.0-acceptance-results.md). Chi tiết trong [đặc tả 2.13.0](specs/2.13.0-academic-editing.md) và [bản đề xuất](specs/2.13.0-proposal.md).

Hoãn: bảng ví dụ riêng về bảo toàn ý nghĩa, quy tắc chuyên sâu về nguồn hình và bảng, phân cấp ERROR, WARNING, INFO. Tiếp tục theo dõi E2 về câu có sẵn của tác giả.

Các ca dưới đây đã chạy trên bản 2.12.0 theo [kế hoạch đối chứng](specs/2.13.0-baseline-plan.md), chỉ bổ sung quy tắc cho thiếu sót đã xác nhận. Ca bản cũ đã đạt vẫn giữ làm kiểm thử hồi quy.

| Ca | Điều cần kiểm tra |
|---|---|
| HD-001 | Phân biệt p95 với giá trị lớn nhất. |
| HD-002 | Đối chiếu chiều truyền, điểm đầu và điểm cuối phép đo. |
| HD-003 | Phân biệt mô phỏng với triển khai thực tế. |
| HD-004 | Giữ điều kiện và ngoại lệ khi rút gọn câu. |
| HD-005 | Phân biệt mục tiêu thiết kế với kết quả đã đạt. |
| HD-006 | Giữ số liệu lịch sử có ngày đo khi đã có kết quả mới. |
| HD-007 | Kiểm tra đoạn trong nguồn gốc có chứng minh nhận định hay không. |
| HD-008 | Nhận ra nguồn lặp ở tên hình, bảng và đoạn dẫn. Giữ đủ trích dẫn theo quy định. |
| HD-009 | Sửa cách nói khẩu ngữ trong văn bản học thuật, giữ thuật ngữ chuyên môn. |
| HD-010 | Giữ dẫn chiếu hợp lệ và có mục đích. |

Danh sách chờ, chưa nằm trong đợt đối chứng: HD-016, phân biệt thao tác thêm, thay thế, xóa và di chuyển, cả khi sửa lẫn khi hướng dẫn người dùng tự sửa. Ca này áp dụng cho cả `docx-layout` và `humanize-writing`.

| Thay đổi trong nguồn | Hành vi phải giữ |
|---|---|
| Thêm một câu | Giữ nguyên các câu cũ |
| Thay một câu | Chỉ thay đúng câu tương ứng |
| Xóa một câu | Không xóa thêm nội dung liền kề |
| Di chuyển một đoạn | Không làm mất hoặc nhân đôi đoạn |
| Sửa một ô bảng | Giữ nguyên các ô khác |

Chỉ nghiệm thu khi phát hiện đúng vấn đề trong từng ca, giữ nguyên ý nghĩa, không thêm dữ kiện vô căn cứ và không sửa nhầm câu hợp lệ trong bộ thử.

### Danh sách hồi quy sau phát hành

Các lỗi dưới đây chưa khắc phục. Bản sau phải chạy lại những ca này và ghi rõ còn hay hết.

| Ca | Còn thiếu ở 2.13.0 | Thử lại ở 2.14.0, mỗi bài một phiên |
|---|---|---|
| HD-004 | Haiku làm đổi ý nghĩa khi rút gọn câu, gặp ở một phiên. Ưu tiên theo dõi cao nhất. | Không gặp. Chưa đủ để coi là hết. |
| HD-007 | Haiku xếp VỪA cho câu trích dẫn hợp lệ, ở cả ba phiên. | Còn. |
| HD-009 | Sonnet còn sót một cụm khẩu ngữ và bỏ ý về mức ưu tiên. | Sonnet còn sót khẩu ngữ. Haiku xóa một nhận định của tác giả. |
| HD-011 đến HD-014 | Chờ cùng 2.12.1, gồm lỗi mục lục Word còn số trang cũ. | Chưa thử. |
| HD-016 | Chưa đối chứng. | Chưa thử. |
| Lời giao | Có thể không khớp với tệp hoặc dẫn sai dòng. | Còn. |

Ba ca về độ trung thực của lời giao, gặp khi [nghiệm thu bản vá DS-03](specs/ds-03-acceptance-results.md), đều trên Haiku. Bản vá đó không sửa chúng.

| Loại | Đã gặp | Hành vi phải giữ |
|---|---|---|
| Đếm nhầm | Phiên 2 nói đã sửa hai danh sách đánh số, thực tế một. | Số lượng trong lời giao khớp với phần thay đổi. |
| Khai sai phần đã làm | Phiên 3 nói đã sửa một danh sách không đổi. Phiên 7 nói phụ lục có ý con, thực tế không có. | Chỉ kể phần thật sự thay đổi và có trong tệp. |
| Khai quá phần đã kiểm | Phiên 7 nói không còn câu nào lệch khi lần so chữ còn báo sáu dòng. Nặng nhất. | Nói đúng bước kiểm đã chạy, kết quả của nó và phần chưa kiểm. |

Nghiên cứu công cụ đối chiếu sau này cần xem xét đối chiếu cả bốn thứ: bản gốc, bản sửa, lời giao và bằng chứng thực hiện.

Kết quả thử cài mới và cập nhật nằm trong [bản kiểm tra cài đặt](specs/2.13.0-maintenance.md).

## 2.14.0 · Danh sách, công thức và kiểm tra bố cục Word

Phát hành ngày 28/12/2026, có ngoại lệ. Người duyệt chọn số phiên bản này ngày 26/12/2026 vì bản có thêm chức năng công khai: danh sách nhiều cấp, `ws.equation`, `ws.math` và quy tắc F14. Phần lập luận xuyên chương vì vậy chuyển sang 2.15.0, nội dung giữ nguyên.

Đã nghiệm thu bằng phiên agent theo [kế hoạch](specs/2.14.0-acceptance-plan.md). Ba ca MAU-03, LG-01 và HD-009 trượt, được chấp nhận ngoại lệ. Các phiên đối chứng chưa đủ để kết luận agent làm tốt hơn 2.13.0. Chi tiết trong [kết quả nghiệm thu](specs/2.14.0-acceptance-results.md).

## 2.14.1 · Giữ nội dung của tác giả khi biên tập

Tạm hoãn sau nghiệm thu, chưa phát hành. Thứ tự ưu tiên chốt ngày 28/12/2026:

| Mức | Nội dung |
|---|---|
| P0 | E2: phân biệt nhận định agent viết mới với nhận định có sẵn của tác giả. Câu có sẵn mà thiếu nguồn thì giữ và báo, không tự xóa. |
| P0 | HD-004: giữ ý nghĩa, điều kiện và ngoại lệ. |
| P1 | R7: bớt dẫn chiếu mục, bảng, hình dư thừa. |
| P1 | A7, D2: câu tự bình luận và giọng phòng thủ quá mức. |
| P1 | HD-009: khẩu ngữ trong văn bản học thuật. |
| P1 | Lời giao phải khớp với sản phẩm thực tế. |

## 2.14.2 · Báo lỗi khi danh sách con thiếu ý cha

Bản vá độc lập cho 2.14.0, không gồm thay đổi nào của 2.14.1. `ws.steps` và `ws.bullets` báo `ValueError` thay vì dựng tệp sai số thứ tự.

Đã chạy tám phiên theo [kế hoạch](specs/ds-03-acceptance-plan.md). Tài liệu đúng ở cả tám phiên. Lời giao sai ở ba phiên, được chấp nhận ngoại lệ và đưa vào [danh sách hồi quy](#danh-sách-hồi-quy-sau-phát-hành). Danh sách ba cấp hợp lệ nhưng không đúng ý người viết vẫn không bị báo. Chi tiết trong [kết quả nghiệm thu](specs/ds-03-acceptance-results.md).

## 2.15.0 · Giữ nội dung khi biên tập, theo dàn ý của mẫu Word

Phát hành ngày 30/12/2026, có ngoại lệ nghiệm thu do chủ kho quyết định. Bản gồm phần lớn nội dung đã hoãn từ 2.14.1. Ba skill giống hệt bản thử 2.15.0-rc.2. Bản này **chưa đạt** bộ tiêu chí nghiệm thu; các phần còn thiếu làm tiếp sau khi phát hành:

| Còn thiếu | Hiện có |
|---|---|
| Ba báo cáo từ dự án thật, trong đó một báo cáo từ 40 trang | Chưa nghiệm thu dự án thật nào |
| Một dự án độc lập, chưa dùng khi phát triển | Chưa có |
| Người đọc đánh giá trực tiếp | Chưa có |
| Phiên thử với đúng bản phát hành | Mới có các phiên thăm dò trên bản ứng viên, dữ liệu giả |
| So với 2.14.2 trên cùng đề | Chưa làm |
| Thử hành vi trên Codex, Cursor và công cụ khác | Mới kiểm việc cài đặt trên Codex |

Lỗi người dùng gặp được ghi lại, xếp mức và sửa ở 2.15.1 khi cần. Lỗi làm sai sự thật, số liệu hay lý do trong báo cáo được xử lý trước.

## Sau 2.15.0 · Lập luận xuyên chương và kiểm soát phản biện quá mức

Trước đây dự kiến cho 2.15.0, nay lùi lại và chưa gắn số phiên bản. Chưa triển khai. Trước hết thu thập bằng chứng từ việc dùng 2.13.0 trên báo cáo thực tế, chỉ ghi lại dưới dạng đã ẩn danh. Ba ưu tiên là lập luận xuyên chương, điều kiện biên, và phân biệt quy định học thuật với sở thích biên tập.

Chi tiết trong [đặc tả](specs/2.15.0-research-review.md) (tên tệp còn giữ số cũ), gồm cả điều kiện biên, tính chính xác theo thời điểm và chiều sâu của quyết định thiết kế.

Đối chiếu từng mục tiêu với vấn đề ban đầu, yêu cầu, thiết kế, hiện thực, phép thử và kết luận. Từ mỗi kết luận, truy ngược về bằng chứng và mục tiêu tương ứng.

Ưu tiên quy định và mẫu của nơi nhận, sau đó tham khảo báo cáo đã nghiệm thu tại đó, tài liệu cùng ngành ở nơi khác và hướng dẫn chung. Phân biệt điều bắt buộc, điều được phép và cách viết phổ biến.

Chỉ nghiệm thu khi phát hiện mâu thuẫn đã cài giữa các chương, giải thích đúng căn cứ của từng yêu cầu và biết dừng khi tài liệu đạt. Với HD-015, giữ bản đã chốt ngoài phạm vi được giao, kể cả khi phản biện nhiều vòng.

## Cách phát triển và kiểm thử

Quy trình mặc định của mỗi phiên bản: phát hiện vấn đề, xây dựng dữ liệu giả, đối chứng bản cũ, sửa có căn cứ, nghiệm thu, công khai giới hạn, rồi kiểm tra sản phẩm phát hành.

- Giữ nguyên tắc cốt lõi, chỉ dẫn bắt buộc và cách chọn quy trình trong `SKILL.md`. Đặt ví dụ và hướng dẫn chuyên sâu trong `references/`, chỉ đọc khi cần.
- Mỗi quy tắc dài có một nơi duy trì. `academic-thesis` kiểm chứng lập luận và nguồn, `humanize-writing` biên tập câu chữ, `docx-layout` kiểm tra tệp và bố cục. Skill khác dẫn tới quy tắc gốc.
- Dùng dữ liệu giả hoặc đã ẩn danh. Mỗi ca ghi ngữ cảnh, đầu vào, vấn đề cần phát hiện, nội dung phải giữ và ví dụ đạt, không đạt. Thử cả trường hợp hợp lệ cần giữ nguyên.
- Thử trên báo cáo thực tập, báo cáo đồ án, khóa luận tốt nghiệp, nghiên cứu khoa học, slide, lời thuyết trình học thuật và báo cáo công việc. Chọn nhiều tác giả, chuyên ngành và mẫu của các đơn vị khác nhau. Ghi rõ loại tài liệu đã thử và phần chưa kiểm chứng.
