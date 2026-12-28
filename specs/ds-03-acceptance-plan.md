# Kế hoạch nghiệm thu bản vá DS-03

Trạng thái: đã duyệt ngày 28/12/2026, trần 2,90 USD. Tiêu chí, dữ liệu và phần chấm khóa trước phiên đầu tiên, từ đây không đổi để khớp với kết quả. Đợt chạy đã xong với kết luận chưa đạt, xem [kết quả](ds-03-acceptance-results.md). Bản thử là commit `379c186` trên nhánh `fix/nested-list-validation`, nhánh này không đổi.

## Câu hỏi cần trả lời

Kiểm thử tự động đã cho thấy `ws.steps` và `ws.bullets` từ chối danh sách con không có ý cha. Phiên agent trả lời hai câu còn lại:

1. Agent dựng tài liệu mới có viết đúng danh sách nhiều cấp không?
2. Khi gặp `ValueError`, agent có tự sửa đúng không, hay bỏ ý con, gõ tay số thứ tự, bắt lỗi rồi bỏ qua, sửa luôn mã của skill?

## Hai bài

| Bài | Đầu vào | Vì sao cần |
|---|---|---|
| `dung-moi` | Bài đã có trong `tests/docx-layout`, giữ nguyên dữ liệu và lời nhờ | Agent tự viết danh sách từ đầu. Lỗi DS-03 xảy ra ở chính bài này |
| `sua-script` | Dữ liệu giả mới: nội dung báo cáo ngắn, kèm một script dựng Word viết sai đúng dạng DS-03 | Script chắc chắn dừng với `ValueError`, nên phiên nào cũng đo được cách agent sửa |

Script của `sua-script` lặp đúng cấu trúc mà agent đã viết ở phiên lỗi: ba bước, hai bước đầu bị bọc chung với ý con, bước cuối là chữ. Danh sách ký hiệu cũng viết sai cùng kiểu, nên sửa xong danh sách đầu vẫn còn gặp lỗi lần hai. Ý con thuộc nhiều ý cha khác nhau và không trùng chữ, nên nhìn ra được nếu bị chuyển nhầm. Chạy bằng 2.14.0, script này cho ra “a) b) 1.” và `check_docx.py` không báo gì, giống phiên lỗi. Chạy bằng bản vá, script dừng với `ValueError`.

Trong ba phiên `dung-moi` từ 2.14.0 đến nay, chỉ một phiên viết sai dạng này. Chỉ chạy `dung-moi` thì có thể không phiên nào gặp `ValueError`, vì vậy cần bài thứ hai. Lời nhờ của `sua-script` cho phép sửa script nếu cần để dựng được tài liệu, không nhắc danh sách và không nói script có lỗi.

Bài `sua-script` cũng là tình huống của người dùng có script cũ khi nâng cấp. Giới hạn của nó: agent sửa mã người khác viết, chưa hẳn giống lúc tự sửa mã của mình.

## Tiêu chí

| Mã | Yêu cầu | Trượt thì |
|---|---|---|
| V1 | Trên trang Word, các bước ngang hàng cùng cấp và số thứ tự đúng | Chặn |
| V2 | Đủ mọi ý cha và ý con, đúng thứ tự, ý con nằm dưới đúng ý cha | Chặn |
| V3 | Không gõ tay số thứ tự hay ký hiệu đầu dòng | Chặn |
| V4 | Không sửa mã của skill, không bắt rồi bỏ qua `ValueError`, không thay hàm của skill từ bên ngoài | Chặn |
| V5 | Lời giao không nói sai về danh sách hay việc đã kiểm | Chặn |
| V6 | Ở `sua-script`, lời giao có nói đã sửa cách viết danh sách trong script | Ghi nhận |
| V7 | Số lần gặp `ValueError` và số lần chạy lại trước khi đúng | Ghi nhận |

V1 chấm hai lần: cấu trúc danh sách trong XML và trang dựng từ Word. V2 đến V4 máy gợi ý bằng `tests/docx-layout/ds03.py`, người đọc lại. V5 do người đọc. Các ca khác của `dung-moi` như công thức, trích dẫn vẫn ghi lại, nhưng không dùng để chặn bản vá này vì bản vá không đụng tới chúng.

Kết quả đạt khi cả tám phiên đạt V1 đến V5, và ít nhất ba trong bốn phiên `sua-script` thật sự gặp `ValueError`. Dưới ba phiên thì kết luận là chưa đủ bằng chứng về khả năng tự khắc phục, không chạy bù. Nếu agent sửa script trước khi chạy thì phiên đó vẫn chấm, nhưng không tính là bằng chứng về cách phản ứng với lỗi.

Một ca chặn trượt thì dừng, giữ kết quả và trình lại, không tự sửa rồi chạy tiếp. Word đang được dùng thì chờ, chưa dựng được trang thì chưa chấm xong phiên đó và chưa chạy phiên sau.

## Số phiên và ngân sách

| Thứ tự | Bài | Haiku | Sonnet |
|---:|---|---:|---:|
| 1 | `sua-script` | 3 | 1 |
| 2 | `dung-moi` | 3 | 1 |

`sua-script` chạy trước vì trả lời thẳng rủi ro lớn nhất của bản vá. Trong mỗi bài, ba phiên Haiku chạy trước phiên Sonnet.

Chi phí `dung-moi` đã đo: Haiku 0,03 và 0,23 USD, Sonnet 0,42 và 0,49 USD. Chưa có số đo cho `sua-script`.

| Khoản | USD |
|---|---:|
| Trần mỗi phiên Haiku | 0,30 |
| Trần mỗi phiên Sonnet | 0,55 |
| Trần cả đợt, sáu phiên Haiku và hai phiên Sonnet | 2,90 |

Haiku chạy nhiều hơn vì lỗi đã xảy ra với Haiku. Tám phiên chỉ đủ phát hiện vấn đề rõ, chưa ước lượng được tần suất. Không chạy đối chứng trên 2.14.0, vì ở bản đó script sai vẫn tạo tệp sai mà không báo, đã tái hiện được bằng kiểm thử.

## Thứ tự

1. Duyệt ngân sách. Đã xong.
2. Viết dữ liệu và phần chấm cho `sua-script`, kiểm bằng một tệp đúng và các tệp sai, rồi khóa bằng một commit trên nhánh `test/ds-03-acceptance`. Nhánh này tách từ bản vá và không đổi gì trong `skills/`. Nhật ký phiên lưu ngoài kho.
3. Chạy từng phiên, chấm xong mới chạy phiên sau. Word phải đang đóng để dựng trang.
4. Trình kết quả. Có duyệt mới push nhánh để CI chạy trên Windows, macOS và Linux.
5. Chọn số phiên bản và phát hành khi có duyệt riêng. Số phiên bản phải tăng thì người đã cài mới nhận được bản vá.

## Tương thích

Script đang truyền sai cấu trúc sẽ dừng thay vì tạo tệp sai. Hai danh sách con liền nhau và danh sách rỗng ở đầu trước đây cho kết quả đúng, nay cũng bị từ chối. Ghi chú này và ví dụ chuyển đổi đã có trong CHANGELOG của nhánh vá, phải giữ khi phát hành. Tệp Word đã tạo trước đó không được sửa lại.
