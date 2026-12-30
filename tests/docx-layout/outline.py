"""Kiểm phép so các phần chính của báo cáo với mẫu (template_outline_changes). Dùng: python outline.py"""
import sys
from pathlib import Path
import docx

sys.path.insert(0, str(Path(__file__).resolve().parents[2] / "skills/docx-layout/scripts"))
import check_docx


def selftest(compare):
    def sample(names, typed=False):
        d=docx.Document()
        for name in names:
            if typed: d.add_paragraph(name)
            else: d.add_heading(name, level=1)
        return d
    ref=['TÓM TẮT','Tổng quan','Cài đặt','Đánh giá']
    base=sample(['TÓM TẮT','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: CÀI ĐẶT','CHƯƠNG 3: ĐÁNH GIÁ'],True)
    plus=ref[:1]+['MỞ ĐẦU']+ref[1:]
    def verify(doc,template,expected):
        msgs=compare(doc,template)
        if bool(msgs)!=bool(expected) or expected and not any(expected in s for s in msgs):
            raise ValueError((expected,msgs))
    verify(sample(ref),base,None)
    verify(sample(plus),base,'mở đầu')
    verify(sample([s.upper() for s in plus],True),base,'mở đầu')
    verify(sample(plus),sample(plus),None)
    verify(sample(plus),sample(ref),'mở đầu')
    verify(sample(plus),sample(['BÌA'],True),None)
    verify(sample(plus),sample(['TÊN ĐỀ TÀI']),None)
    verify(sample(ref[0:2]+ref[3:]),base,'cài đặt')
    verify(sample([ref[0],ref[2],ref[1],ref[3]]),base,'vị trí')
    verify(sample([ref[0],ref[1],'Thiết kế',ref[3]]),base,'thiết kế')
    normal=sample(ref)
    normal.paragraphs[1].insert_paragraph_before('Mở đầu bằng một câu ngắn.')
    normal.paragraphs[1].insert_paragraph_before('Lý do chọn đề tài',style='Heading 2')
    verify(normal,base,None)
    normal.styles.add_style("TOC 1",1)
    normal.paragraphs[0].insert_paragraph_before("MỞ ĐẦU   15",style="TOC 1")
    verify(normal,base,None)
    # Có mốc đứng sau chương cuối thì so tới mốc đó: chương thêm ở cuối hay thiếu chương cuối cũng phải báo.
    end=['TÀI LIỆU THAM KHẢO']
    base=sample(['TÓM TẮT','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: CÀI ĐẶT','CHƯƠNG 3: ĐÁNH GIÁ']+end,True)
    verify(sample(ref+end+['PHỤ LỤC']),base,None)
    verify(sample(ref+['Hướng phát triển']+end),base,'hướng phát triển')
    verify(sample(ref[:3]+end),base,'đánh giá')
    verify(sample(ref+['PHỤ LỤC']),base,'tài liệu tham khảo')
    kw=sample(ref+end)
    kw.paragraphs[1].insert_paragraph_before("TỪ KHÓA: IOT, ESP32")
    verify(kw,base,None)
    kw.paragraphs[2].insert_paragraph_before("MỞ ĐẦU")
    verify(kw,base,'mở đầu')
    example=sample(['TÓM TẮT','CHƯƠNG 1: NỘI DUNG 1','CHƯƠNG 2: CÀI ĐẶT','CHƯƠNG 3: ĐÁNH GIÁ']+end,True)
    verify(sample(ref+end),example,None)
    verify(sample(['TÓM TẮT','Cài đặt','Cài đặt','Đánh giá']+end),example,'nội dung 1')
    verify(sample(plus+end),example,'mở đầu')
    verify(sample(['TÓM TẮT','Tổng quan','Thiết kế','Đánh giá']+end),example,'thiết kế')
    explicit=sample(ref+end)
    explicit.paragraphs[1].insert_paragraph_before("TỪ KHÓA: IOT",style='Heading 1')
    verify(explicit,base,'từ khóa')
    # Từ hai chỗ điền liền nhau là dãy minh họa: số chương được khác mẫu, nhưng Mở đầu tự thêm vẫn phải báo.
    for name in ('TÊN CHƯƠNG','Tên chương …','………','<Tên chương>','[Tên chương]'):
        blank=sample(['TÓM TẮT']+[f'CHƯƠNG {i}: {name}' for i in (1,2,3)]+end,True)
        verify(sample(ref+end),blank,None)
        verify(sample(ref+['Hướng phát triển']+end),blank,None)
        verify(sample(plus+end),blank,'mở đầu')
        verify(sample(['TÓM TẮT','MỞ ĐẦU','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: CÀI ĐẶT']+end,True),blank,'mở đầu')
        verify(sample(['TÓM TẮT','CHƯƠNG 1: MỞ ĐẦU','CHƯƠNG 2: CÀI ĐẶT']+end,True),blank,None)
        verify(sample(['TÓM TẮT']+end),blank,'chương')
    blank=sample(['TÓM TẮT','Nội dung 1','Nội dung 2']+end)
    verify(sample(ref+end),blank,None)
    verify(sample(plus+end),blank,'mở đầu')
    verify(sample(['TÓM TẮT','MỞ ĐẦU']+ref[1:]+end),sample(['TÓM TẮT','MỞ ĐẦU','Nội dung 1','Nội dung 2']+end),None)
    # Dòng viết hoa trong thân chương không phải phần chính.
    caps=sample(ref+end)
    caps.paragraphs[2].insert_paragraph_before('LƯU Ý KHI VẬN HÀNH')
    verify(caps,sample(['TÓM TẮT','CHƯƠNG 1: TÊN CHƯƠNG','CHƯƠNG 2: TÊN CHƯƠNG']+end,True),None)
    # Một chỗ điền đứng giữa các tên cố định chỉ thay cho một chương.
    verify(sample(['TÓM TẮT','Tổng quan','Thiết kế']+ref[2:]+end),example,'thiết kế')
    # Mất chính phần làm mốc (Mở đầu bắt buộc, Kết luận) thì phải báo, không được im lặng.
    full=['TÓM TẮT','MỞ ĐẦU','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: CÀI ĐẶT','CHƯƠNG 3: ĐÁNH GIÁ','KẾT LUẬN','TÀI LIỆU THAM KHẢO','PHỤ LỤC (NẾU CÓ)']
    must=sample(['TRƯỜNG ĐẠI HỌC','TÊN ĐỀ TÀI']+full,True)
    good=['TÓM TẮT','MỞ ĐẦU']+ref[1:]+['KẾT LUẬN']+end
    verify(sample(good),must,None)
    verify(sample([s for s in good if s!='MỞ ĐẦU']),must,'mở đầu')
    verify(sample([s for s in good if s!='KẾT LUẬN']),must,'kết luận')
    verify(sample([s for s in good if s!='TÀI LIỆU THAM KHẢO']),must,'tài liệu tham khảo')
    verify(sample([s for s in good if s not in ('MỞ ĐẦU','Cài đặt')]),must,'cài đặt')
    verify(sample(ref),sample(['TÊN ĐỀ TÀI','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: CÀI ĐẶT','CHƯƠNG 3: ĐÁNH GIÁ'],True),None)
    # Tên minh họa của mẫu còn nằm trong bài.
    example=sample(['TÓM TẮT','CHƯƠNG 1: TỔNG QUAN','CHƯƠNG 2: <TÊN CHƯƠNG, VÍ DỤ: THIẾT KẾ WEBSITE BÁN HÀNG>','CHƯƠNG 3: ĐÁNH GIÁ']+end,True)
    verify(sample(ref+end),example,None)
    verify(sample(['TÓM TẮT','Tổng quan','Thiết kế website bán hàng','Đánh giá']+end),example,'minh họa')
    # Mục cấp hai: mẫu gõ tay, bài dùng Heading. Chỉ xét chương mà bài còn theo tên mục của mẫu.
    def sub(parts, typed=False):
        d=docx.Document()
        for part, names in parts:
            d.add_paragraph(part) if typed else d.add_heading(part, level=1)
            for name in names:
                d.add_paragraph(name) if typed else d.add_heading(name, level=2)
        return d
    tpl=sub([('TÓM TẮT',[]),('MỞ ĐẦU',['1. Lý do chọn đề tài','2. Phạm vi']),('CHƯƠNG 1 – TỔNG QUAN',['1.1. Bài toán','1.2. Mục tiêu','1.3. Phạm vi (nếu có)','1.4. <Tên mục>']),
             ('CHƯƠNG 2 – CÀI ĐẶT',['2.1. Phần cứng','2.2. Phần mềm']),('KẾT LUẬN',[])],True)
    def body(intro=('1. Lý do chọn đề tài','2. Phạm vi'), one=('Bài toán','Mục tiêu'), two=('Phần cứng','Phần mềm'), name='Cài đặt'):
        return sub([('TÓM TẮT',[]),('MỞ ĐẦU',intro),('Tổng quan',one),(name,two),('KẾT LUẬN',[])])
    verify(body(),tpl,None)
    verify(body(one=('1.1. Bài toán','1.2. Mục tiêu','1.3. Khảo sát')),tpl,None)
    verify(body(one=('Mục tiêu','Bài toán')),tpl,'thứ tự mục')
    verify(body(two=('Phần cứng',)),tpl,'phần mềm')
    verify(body(intro=('1. Lý do chọn đề tài',)),tpl,'phạm vi')
    verify(body(two=('Sơ đồ mạch','Chương trình nhúng')),tpl,None)
    verify(body(two=()),tpl,None)
    listed=body()
    listed.paragraphs[-1].insert_paragraph_before('2. Cắm dây LAN vào máy chủ.')
    verify(listed,tpl,None)
    print('74/74 ca kiểm cấu trúc đạt.')


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    selftest(lambda doc, tpl: check_docx.template_outline_changes(doc, tpl) + check_docx.template_section_changes(doc, tpl))
