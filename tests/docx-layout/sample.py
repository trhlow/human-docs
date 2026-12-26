"""Dựng tệp mẫu có đủ các kiểu danh sách và công thức để xuất PDF và xem bằng mắt. Dữ liệu giả.

    python tests/docx-layout/sample.py mau.docx [thesis|report]
"""
import os
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, "..", "..", "skills", "docx-layout", "scripts"))
import docx  # noqa: E402
import word_style as ws  # noqa: E402

VIEC = ["Thủ thư quét mã trên thẻ bạn đọc, màn hình hiện tên, số sách đang mượn và những cuốn đã quá hạn trả.",
        "Phiếu mượn lưu ngay khi bấm xác nhận. Mất mạng giữa chừng thì phiếu nằm lại trên máy và được gửi lại khi có mạng.",
        "Bạn đọc tra được tình trạng của từng cuốn sách, kể cả cuốn đang nằm ở kho của cơ sở hai, mà không cần đăng nhập."]


def build(path, profile="thesis"):
    s, r = (lambda i: ws.sub("s", str(i))), (lambda i: ws.sub("r", str(i)))
    d = docx.Document()
    ws.setup(d, profile)
    d.add_paragraph("MỤC LỤC", style=ws.TITLE_NOTOC)
    ws.toc(d)
    d.add_paragraph("DANH MỤC BẢNG BIỂU", style=ws.UNNUMBERED)
    ws.caption_list(d, "Bảng")

    d.add_paragraph("Danh sách", style="Heading 1")
    ws.paragraph(d, "Phần mềm quản lý thư viện trong ví dụ này có ba yêu cầu chính, viết thành danh sách gạch đầu dòng:")
    ws.bullets(d, ["Mượn sách.", *VIEC])
    d.add_paragraph("Danh sách dưới mục", style="Heading 2")
    ws.bullets(d, [VIEC[1].replace("Phiếu mượn", "Phiếu trả"), "Theo *Library Guide* {cite:guide, tr. 5} và Bảng {ref:quy_doi}, hạn trả tính "
                   "từ ngày sách rời quầy, không tính từ ngày bạn đọc đặt chỗ trên trang tra cứu."], level=2)
    d.add_paragraph("Danh sách dưới tiểu mục", style="Heading 3")
    ws.bullets(d, ["Chấm tròn dùng khi mẫu của nơi nhận yêu cầu, cách thụt không đổi so với gạch ngắn ở các mục phía trên.",
                   "Ý ngắn."], char="•", level=3)
    d.add_paragraph("Danh sách đánh số và nhiều cấp", style="Heading 2")
    ws.paragraph(d, "Mười hai bước cài đặt, số một chữ số và hai chữ số thẳng cùng một cột chữ:")
    ws.steps(d, ["Cài hệ quản trị cơ sở dữ liệu.", "Tạo cơ sở dữ liệu trống.", "Chạy tệp tạo bảng.", "Nhập danh mục sách.",
                 "Nhập danh sách bạn đọc.", "Tạo tài khoản thủ thư.", "Đặt thư mục sao lưu.", "Mở cổng mạng cho máy quầy.",
                 "Cài trình duyệt trên máy quầy rồi mở trang quản lý bằng địa chỉ nội bộ, lưu địa chỉ này vào thanh dấu trang.",
                 "Đăng nhập bằng tài khoản thủ thư, đổi mật khẩu ở lần đầu và ghi lại thời điểm đổi trong sổ quản lý tài khoản.",
                 "Quét thử một thẻ bạn đọc.", "In thử một phiếu mượn, so tên sách và hạn trả trên giấy với dữ liệu trên màn hình."])
    ws.paragraph(d, "Danh sách ba cấp:")
    ws.steps(d, ["Chuẩn bị kho dữ liệu sách.",
                 ["Xuất danh mục từ sổ cũ ra tệp bảng tính, mỗi đầu sách một dòng, giữ nguyên mã đăng ký cá biệt của từng cuốn.",
                  ["Cuốn mất bìa thì ghi vào danh sách riêng để thủ thư đối chiếu trên kệ trước khi nhập vào phần mềm."],
                  "Bỏ các dòng trùng."],
                 "Nhập dữ liệu rồi đếm lại.", ["So số dòng với sổ cũ."]])

    d.add_paragraph("Công thức", style="Heading 1")
    d.add_paragraph("Công thức trên dòng riêng", style="Heading 2")
    p = ws.paragraph(d, "Điểm quy đổi được nội suy tuyến tính giữa hai mốc liền nhau. Với ")
    ws.math(p, r(1), " ≤ r ≤ ", r(2))
    p.add_run(" thì:")
    ws.equation(d, ["s = ", s(1), " + ", ws.frac(["(r - ", r(1), ")(", s(2), " - ", s(1), ")"], [r(2), " - ", r(1)])],
                number="2.1", label="noi_suy")
    p = ws.paragraph(d, "Trong đó r là số câu đúng, ")
    ws.math(p, s(1))
    p.add_run(" và ")
    ws.math(p, s(2))
    p.add_run(" là điểm quy đổi ở hai mốc.")
    ws.paragraph(d, "Công thức ({ref:noi_suy}) chỉ dùng khi hai mốc khác nhau. Ví dụ, 7 câu đúng nằm giữa mốc 5 và mốc 10. Khoảng cách giữa hai điểm tính bằng căn bậc hai:")
    ws.equation(d, ["d = ", ws.root([ws.sup(["(", ws.sub("x", "2"), " - ", ws.sub("x", "1"), ")"], "2"), " + ",
                                    ws.sup(["(", ws.sub("y", "2"), " - ", ws.sub("y", "1"), ")"], "2")])])
    ws.paragraph(d, "Tiền phạt trả muộn viết bằng tên đại lượng:")
    ws.equation(d, [ws.words("Tiền phạt"), " = ", ws.words("Số ngày trễ"), " × ", ws.words("Đơn giá mỗi ngày"), " - ",
                    ws.words("Số tiền được miễn")], number="2.2", label="phat")
    d.add_paragraph("Công thức dài, có khung và trong bảng", style="Heading 2")
    ws.paragraph(d, "Tổng chi phí vận hành trong một năm chia thành ba dòng, ngắt ở dấu cộng:")
    ws.equation(d, ["C = ", ws.sub("n", "1"), " × (", ws.sub("a", "1"), " + ", ws.sub("b", "1"), ") × 12"],
                ["+ ", ws.sub("n", "2"), " × (", ws.sub("a", "2"), " + ", ws.sub("b", "2"), ") × 12"],
                ["+ ", ws.frac([ws.sub("K", "0"), " - ", ws.sub("K", "1")], "5")], number="2.3", label="chi_phi")
    ws.paragraph(d, "Công thức có khung, dùng khi nơi nhận yêu cầu:")
    ws.equation(d, ["m = ", ws.frac("a + b + c", "3")], box=True)
    ws.paragraph(d, "Bảng {ref:quy_doi} ghi công thức ngay trong ô. Công thức ({ref:phat}) và ({ref:chi_phi}) được dùng lại ở đây.")
    ws.table(d, [["Đại lượng", "Cách tính", "Đơn vị"], ["Trung bình", "", "điểm"], ["Quy đổi", "Tra bảng", "điểm"]],
             caption="Bảng 2.1. Quy đổi điểm", label="quy_doi", widths_cm=[4, 8, 4])
    ws.math(d.tables[-1].rows[1].cells[1].paragraphs[0], "m = ", ws.frac("a + b", "2"))
    ws.paragraph(d, "Đoạn mã dưới đây có dấu bằng nhưng là mã nguồn, không phải công thức:")
    ws.code(d, ["s = s1 + (r - r1) * (s2 - s1) / (r2 - r1)"])
    d.add_paragraph("Tài liệu tham khảo", style=ws.UNNUMBERED)
    ws.references(d, [("guide", "A. Alpha, *Library Guide*. Nhà xuất bản Ví dụ, 2020.")])
    ws.metadata(d, author="Người viết", title="Mẫu danh sách và công thức")
    d.save(path)


if __name__ == "__main__":
    build(sys.argv[1], *sys.argv[2:3])
