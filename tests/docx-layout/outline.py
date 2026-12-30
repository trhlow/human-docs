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
    count=0
    def verify(doc,template,expected):
        nonlocal count
        count+=1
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
    # Mất hết hay quá nửa mục con vẫn phải nhắc đối chiếu.
    verify(body(two=('Sơ đồ mạch','Chương trình nhúng')),tpl,'thiếu 2/2 mục')
    verify(body(two=()),tpl,'thiếu 2/2 mục')
    verify(body(name='Triển khai',two=()),tpl,'triển khai')
    listed=body()
    listed.paragraphs[-1].insert_paragraph_before('2. Cắm dây LAN vào máy chủ.')
    verify(listed,tpl,None)
    def marked(*lines):
        return sub([('TÓM TẮT',[]),('CHƯƠNG 1 – TỔNG QUAN',lines),('CHƯƠNG 2 – CÀI ĐẶT',[]),('KẾT LUẬN',[])],True)
    def one(*names):
        return sub([('TÓM TẮT',[]),('Tổng quan',names),('Cài đặt',[]),('KẾT LUẬN',[])])
    # Mục minh họa: không nhắc. Mẫu ghi ở đầu chương thì tính cả chương, ghi dưới một mục thì chỉ tính mục đó.
    for hint in ('(Các mục dưới đây chỉ là ví dụ.)','(Số mục tùy đề tài.)','(Tên mục có thể thay đổi.)','(Gợi ý các mục:)','(Các mục sau không bắt buộc.)'):
        verify(one('Khảo sát'),marked(hint,'1.1. Bài toán','1.2. Mục tiêu'),None)
    verify(one('Khảo sát'),marked('1.1. Bài toán (ví dụ)','1.2. Mục tiêu (gợi ý)','1.3. Tên mục','1.4. Nội dung 1'),None)
    verify(one('Bài toán'),marked('1.1. Bài toán','1.2. Mục tiêu','(Có thể bỏ mục này.)'),None)
    verify(one('Mục tiêu'),marked('1.1. Bài toán','1.2. Mục tiêu','(Có thể bỏ mục này.)'),'bài toán')
    # Câu hướng dẫn nội dung có chữ "ví dụ" không biến mục thành minh họa.
    verify(one('Khảo sát'),marked('(Nêu ví dụ cho từng khái niệm.)','1.1. Bài toán','1.2. Mục tiêu'),'thiếu 2/2 mục')
    # Mục mẫu ghi bắt buộc: nêu riêng, kể cả khi các mục khác chỉ là minh họa.
    verify(one('Khảo sát'),marked('(Các mục dưới đây chỉ là ví dụ.)','1.1. Bài toán (bắt buộc)','1.2. Mục tiêu'),'mẫu ghi bắt buộc: bài toán')
    verify(one('Mục tiêu'),marked('1.1. Bài toán','1.2. Mục tiêu','1.3. Phạm vi','(Mục bắt buộc.)'),'mẫu ghi bắt buộc: phạm vi')
    verify(one('Bài toán','Mục tiêu'),marked('1.1. Bài toán (bắt buộc)','1.2. Mục tiêu'),None)
    # Mục cấp hai viết hoa toàn bộ vẫn là mục, không phải phần chính, ở cả mẫu lẫn bài.
    up=lambda names: [s.upper() for s in names]
    intro=['1. Lý do chọn đề tài','2. Phạm vi']
    def caps_doc(opening, first, second=('2.1. Phần cứng','2.2. Phần mềm'), typed=True):
        return sub([('TÓM TẮT',[]),('MỞ ĐẦU',opening),('CHƯƠNG 1 – TỔNG QUAN',first),('CHƯƠNG 2 – CÀI ĐẶT',up(second)),('KẾT LUẬN',[])],typed)
    big=caps_doc(up(intro),['1.1. BÀI TOÁN','1.2. MỤC TIÊU'])
    small=caps_doc(intro,['1.1. Bài toán','1.2. Mục tiêu'])
    for tpl in (big, small):
        for typed in (True, False):
            verify(caps_doc(up(intro),['1.1. BÀI TOÁN','1.2. MỤC TIÊU'],typed=typed),tpl,None)
            verify(caps_doc(up(intro),['1.1. BÀI TOÁN'],typed=typed),tpl,'mục tiêu')
            verify(caps_doc(up(intro),['1.1. MỤC TIÊU','1.2. BÀI TOÁN'],typed=typed),tpl,'thứ tự mục')
            verify(caps_doc(up(intro),['1.1. KHẢO SÁT'],typed=typed),tpl,'thiếu 2/2 mục')
            verify(caps_doc(up(intro[:1]),['1.1. BÀI TOÁN','1.2. MỤC TIÊU'],typed=typed),tpl,'phạm vi')
    # Bài dùng Heading có số tự động nên chữ không có số.
    verify(body(intro=('LÝ DO CHỌN ĐỀ TÀI','PHẠM VI'),one=('BÀI TOÁN','MỤC TIÊU'),two=('PHẦN CỨNG','PHẦN MỀM')),big,None)
    verify(body(intro=('LÝ DO CHỌN ĐỀ TÀI','PHẠM VI'),one=('BÀI TOÁN','MỤC TIÊU'),two=('PHẦN CỨNG',)),big,'phần mềm')
    verify(sub([('TÓM TẮT',[]),('MỞ ĐẦU',up(intro)),('CHƯƠNG 1 – TỔNG QUAN',['1.1. BÀI TOÁN','1.2. MỤC TIÊU']),('CHƯƠNG 2 – CÀI ĐẶT',['2.1. PHẦN CỨNG','2.2. PHẦN MỀM']),
                ('CHƯƠNG 3 – HƯỚNG PHÁT TRIỂN',[]),('KẾT LUẬN',[])],True),big,'hướng phát triển')
    # Không có chữ "Chương" thì dòng "1. TỔNG QUAN" gõ tay là phần chính, không phải mục.
    flat=['TÓM TẮT','1. TỔNG QUAN','1.1. BÀI TOÁN','1.2. MỤC TIÊU','2. CÀI ĐẶT']
    parts=check_docx.template_section_changes(sample([s for s in flat if s!='1.2. MỤC TIÊU'],True),sample(flat,True))
    if not any('“1. tổng quan”' in s and 'mục tiêu' in s for s in parts):
        raise ValueError(parts)
    print(f'{count}/{count} ca kiểm cấu trúc đạt.')


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    selftest(lambda doc, tpl: check_docx.template_outline_changes(doc, tpl) + check_docx.template_section_changes(doc, tpl))
