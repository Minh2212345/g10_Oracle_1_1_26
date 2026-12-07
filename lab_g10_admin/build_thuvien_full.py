# -*- coding: utf-8 -*-
"""Bao cao de 8: CSDL quan ly thu vien, chuong 1 den 4."""
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

OUT = r"C:\Users\ducmi\Downloads\Bao_cao_Nguyen_Dinh_An_25T600967.docx"


def font(run, size=13, bold=False, italic=False, name="Times New Roman", color=None):
    run.font.name = name
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for a in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(a), name)


def P(doc, text="", size=13, bold=False, italic=False, align="justify", before=0, after=6,
      first=0, color=None, name="Times New Roman"):
    p = doc.add_paragraph()
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = 1.15
    p.alignment = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
    }[align]
    if first:
        pf.first_line_indent = Cm(first)
    if text:
        font(p.add_run(text), size, bold, italic, name, color)
    return p


def H(doc, text, level):
    size = {1: 15, 2: 13, 3: 13}[level]
    return P(doc, text, size=size, bold=True, align="left", before=12, after=6,
             color=(0x1F, 0x3A, 0x5F))


def shade(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def cell(c, text, bold=False, size=11, center=False, color=None, fill=None):
    c.text = ""
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    font(p.add_run(text), size, bold, color=color)
    if fill:
        shade(c, fill)


def table(doc, headers, rows, widths=None):
    t = doc.add_table(rows=1 + len(rows), cols=len(headers))
    t.style = "Table Grid"
    t.autofit = True
    for i, h in enumerate(headers):
        cell(t.rows[0].cells[i], h, bold=True, size=11, center=True, color=(255, 255, 255), fill="1F3A5F")
    for r, row in enumerate(rows):
        fill = "F4F7FB" if r % 2 else None
        for c, val in enumerate(row):
            cell(t.rows[r + 1].cells[c], val, size=11, center=(c == 0), fill=fill)
    if widths:
        for row in t.rows:
            for i, w in enumerate(widths):
                row.cells[i].width = Cm(w)
    P(doc, "", after=4)
    return t


def code(doc, sql, title=""):
    if title:
        P(doc, title, size=12, bold=True, italic=True, align="left", before=6, after=2)
    t = doc.add_table(rows=1, cols=1)
    t.style = "Table Grid"
    c = t.cell(0, 0)
    shade(c, "F7F7F7")
    c.text = ""
    first = True
    for line in sql.strip("\n").split("\n"):
        p = c.paragraphs[0] if first else c.add_paragraph()
        first = False
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        p.paragraph_format.line_spacing = 1.0
        font(p.add_run(line if line else " "), 9, name="Consolas")
    P(doc, "", after=6)


def bullet(doc, text):
    p = P(doc, "", align="left", after=2)
    p.paragraph_format.left_indent = Cm(0.75)
    font(p.add_run("•  " + text), 13)


def page_number(paragraph):
    run = paragraph.add_run()
    font(run, 11)

    def fld(kind, instr=None):
        r = paragraph.add_run()
        font(r, 11)
        el = OxmlElement("w:fldChar" if kind != "instr" else "w:instrText")
        if kind == "instr":
            el.set(qn("xml:space"), "preserve")
            el.text = instr
            r._r.append(el)
        else:
            el.set(qn("w:fldCharType"), kind)
            r._r.append(el)

    # rebuild cleanly
    paragraph.clear()
    r1 = paragraph.add_run()
    font(r1, 11)
    b = OxmlElement("w:fldChar")
    b.set(qn("w:fldCharType"), "begin")
    r1._r.append(b)
    r2 = paragraph.add_run()
    font(r2, 11)
    ins = OxmlElement("w:instrText")
    ins.set(qn("xml:space"), "preserve")
    ins.text = " PAGE "
    r2._r.append(ins)
    r3 = paragraph.add_run()
    font(r3, 11)
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), "end")
    r3._r.append(e)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(2.0)
    sec.right_margin = Cm(1.6)
    sec.top_margin = Cm(1.6)
    sec.bottom_margin = Cm(1.6)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")
    hd = sec.header.paragraphs[0]
    hd.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    font(hd.add_run("Bài tập lớn  •  Công nghệ Oracle  •  Đề số 8"), 10, italic=True, color=(0x55, 0x55, 0x55))
    ft = sec.footer.paragraphs[0]
    ft.alignment = WD_ALIGN_PARAGRAPH.CENTER
    page_number(ft)

    P(doc, "BỘ GIÁO DỤC VÀ ĐÀO TẠO", 14, True, align="center", before=6, after=0)
    P(doc, "TRƯỜNG ĐẠI HỌC GIAO THÔNG VẬN TẢI", 14, True, align="center", after=0)
    P(doc, "KHOA CÔNG NGHỆ THÔNG TIN", 13, True, align="center", after=10)
    P(doc, "BÀI TẬP LỚN", 16, True, align="center", before=8, after=0, color=(0x1F, 0x3A, 0x5F))
    P(doc, "HỌC PHẦN: CÔNG NGHỆ ORACLE", 14, True, align="center", after=8)
    P(doc, "ĐỀ SỐ 8", 13, True, align="center", after=0)
    P(doc, "XÂY DỰNG CƠ SỞ DỮ LIỆU", 16, True, align="center", after=0, color=(0x1F, 0x3A, 0x5F))
    P(doc, "HỆ THỐNG QUẢN LÝ THƯ VIỆN", 16, True, align="center", after=12, color=(0x1F, 0x3A, 0x5F))
    info = [
        ("Giảng viên hướng dẫn", "Thầy Nguyễn Việt Hưng"),
        ("Sinh viên thực hiện", "Nguyễn Đình An"),
        ("Mã sinh viên", "25T600967"),
        ("Lớp", "CNTTC1"),
        ("Khóa", "T66.2"),
    ]
    info_table = doc.add_table(rows=len(info), cols=2)
    info_table.style = "Table Grid"
    for i, (a, b) in enumerate(info):
        cell(info_table.rows[i].cells[0], a, bold=True, size=12, fill="F4F7FB")
        cell(info_table.rows[i].cells[1], b, size=12)
    P(doc, "Hà Nội, năm 2026", 13, italic=True, align="center", before=16)
    doc.add_page_break()
    H(doc, "MỤC LỤC", 1)
    for line in [
        "Chương 1. Giới thiệu đề tài, mô tả thực thể và mối quan hệ",
        "    1.1. Lý do chọn đề tài và mục tiêu hệ thống",
        "    1.2. Khảo sát nghiệp vụ và quy trình vận hành thư viện",
        "    1.3. Phân tích tám thực thể dữ liệu",
        "    1.4. Mối quan hệ và chuẩn hóa 3NF",
        "    1.5. Lược đồ quan hệ schema QL_THUVIEN",
        "Chương 2. Xây dựng cơ sở dữ liệu trên Oracle Database",
        "    2.1. Tablespace mới và user mới",
        "    2.2. Bảng, khóa chính, khóa ngoại và ràng buộc",
        "    2.3. Sequence và trigger",
        "    2.4. Kiểm tra lược đồ trên data dictionary",
        "    2.5. Dữ liệu mẫu",
        "Chương 3. Truy vấn SQL nghiệp vụ và thống kê",
        "    3.1. Kết nối nhiều bảng",
        "    3.2. Gom nhóm và ROLLUP",
        "    3.3. Truy vấn lồng và tương quan",
        "    3.4. CTE, cập nhật trả sách và view",
        "Chương 4. Quản trị cơ sở dữ liệu Oracle",
        "    4.1. Quản lý instance",
        "    4.2. Quản lý tablespace và datafile",
        "    4.3. Người dùng, phân quyền, chức danh",
        "    4.4. Import và export schema",
        "Kết luận",
    ]:
        P(doc, line, align="left", after=2)

    H(doc, "CHƯƠNG 1. GIỚI THIỆU ĐỀ TÀI, MÔ TẢ THỰC THỂ VÀ MỐI QUAN HỆ", 1)
    H(doc, "1.1. Lý do chọn đề tài và mục tiêu hệ thống", 2)
    P(doc, "Thư viện trường và nhiều thư viện nhỏ vẫn theo dõi mượn trả bằng sổ hoặc bằng một file bảng tính. Cách làm đó không ngăn được hai phiếu cùng mở trên một cuốn, không tính phạt quá hạn theo đúng ngày, và rất khó biết tựa nào còn bản sẵn sàng trên giá. Khi số độc giả tăng, sổ giấy không còn đủ để đối soát cuối ngày.", first=0.75)
    P(doc, "Đề số 8 chọn hệ thống quản lý thư viện vì nghiệp vụ ổn định, dữ liệu có cấu trúc rõ và cần đúng các công cụ của Oracle: khóa ngoại, CHECK, sequence, trigger, view và phân quyền theo chức danh. Oracle AI Database 26ai Free trên máy thực hành đáp ứng được bài lab: có PDB để chứa schema, có SQL*Plus và Data Pump, đồng thời không bắt buộc phải tắt instance đang phục vụ ứng dụng khác.", first=0.75)
    P(doc, "Mục tiêu của bài nằm ở cơ sở dữ liệu và quản trị:", first=0.75)
    bullet(doc, "Thiết kế lược đồ 8 bảng đạt 3NF, tách tựa sách khỏi bản sao vật lý và tách danh mục khỏi phiếu mượn.")
    bullet(doc, "Tạo tablespace mới TBS_THUVIEN_DATA và user mới QL_THUVIEN, không để bảng của đề tài rơi vào tablespace USERS có sẵn.")
    bullet(doc, "Ràng buộc để một bản sao chỉ có một phiếu đang mượn, và trigger tự đổi trạng thái bản sao cùng tính phạt 2.000 đồng mỗi ngày quá hạn.")
    bullet(doc, "Viết truy vấn kết nối, gom nhóm, lồng nhau, CTE và view phục vụ quầy mượn và đối soát cuối tháng.")
    bullet(doc, "Minh họa quản trị instance, datafile, role và Data Pump mà không SHUTDOWN instance FREE.")

    H(doc, "1.2. Khảo sát nghiệp vụ và quy trình vận hành thư viện", 2)
    P(doc, "Phạm vi bài là một thư viện một cơ sở: có kho sách in, quầy mượn và hạn thẻ độc giả. Chưa gồm mượn liên thư viện, sách điện tử hay đặt chỗ trước. Bốn quy trình dưới đây xác định thực thể cần lưu.", first=0.75)
    P(doc, "Quy trình 1, biên mục. Khi có sách mới, thủ thư xác định tựa, thể loại, nhà xuất bản, tác giả chính, năm xuất bản, số trang và giá bìa. Nếu thể loại, nhà xuất bản hoặc tác giả chưa có trong danh mục thì bổ sung danh mục trước. Mỗi cuốn vật lý được dán một mã vạch và thành một bản sao của tựa đó, tình trạng ban đầu là TỐT và trạng thái SẴN SÀNG. Hai cuốn cùng tựa là hai bản sao, không phải hai dòng trong bảng SACH.", first=0.75)
    P(doc, "Quy trình 2, cấp thẻ. Độc giả đăng ký bằng họ tên, căn cước, điện thoại và ngày hết hạn thẻ. Thẻ có ba trạng thái: còn hạn, hết hạn, khóa. Quầy chỉ lập phiếu khi thẻ còn hạn. Bài không tách bảng thẻ riêng vì một độc giả một thẻ. Ngày hết hạn và trạng thái nằm trên DOC_GIA.", first=0.75)
    P(doc, "Quy trình 3, cho mượn. Thủ thư quét mã vạch. Hệ thống từ chối nếu bản sao không ở SẴN SÀNG, hoặc đã có phiếu DANG_MUON trên đúng bản sao đó. Phiếu ghi độc giả, nhân viên, bản sao, ngày mượn và ngày hẹn trả. Hạn trả không được sớm hơn ngày mượn. Ngay khi phiếu được ghi, bản sao chuyển sang ĐANG MƯỢN để quầy khác không cho mượn tiếp.", first=0.75)
    P(doc, "Quy trình 4, trả sách và đối soát. Khi nhận sách, thủ thư ghi ngày trả và chuyển phiếu sang ĐÃ TRẢ. Nếu ngày trả sau ngày hẹn, tiền phạt bằng số ngày chênh lệch nhân 2.000 đồng. Bản sao trở lại SẴN SÀNG. Cuối tháng, thư viện cần số lượt mượn theo thể loại, độc giả mượn nhiều, tựa chưa ai mượn và danh sách đang quá hạn.", first=0.75)

    H(doc, "1.3. Phân tích tám thực thể dữ liệu", 2)
    P(doc, "Schema QL_THUVIEN có tám bảng. Tựa sách chỉ gắn một tác giả chính để khỏi thêm bảng nối trong phạm vi bài. Nếu sau này một tựa có nhiều tác giả, thêm SACH_TAC_GIA mà không phải sửa PHIEU_MUON.", first=0.75)
    H(doc, "1.3.1. THE_LOAI", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_THE_LOAI", "VARCHAR2(10)", "PK", "Mã thể loại, ví dụ TL01"],
        ["TEN_THE_LOAI", "VARCHAR2(100)", "NOT NULL, UNIQUE", "Tên thể loại, không trùng"],
        ["MO_TA", "VARCHAR2(300)", "NULL", "Mô tả ngắn, được phép trống"],
    ])
    P(doc, "THE_LOAI là danh mục. Tên phải duy nhất để khỏi có hai dòng cùng là Văn học. Xóa thể loại đang được SACH trỏ tới sẽ bị khóa ngoại chặn.", first=0.75, before=4)

    H(doc, "1.3.2. NHA_XUAT_BAN", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_NXB", "VARCHAR2(10)", "PK", "Mã nhà xuất bản"],
        ["TEN_NXB", "VARCHAR2(150)", "NOT NULL", "Tên nhà xuất bản"],
        ["DIEN_THOAI", "VARCHAR2(20)", "NULL", "Điện thoại liên hệ"],
        ["DIA_CHI", "VARCHAR2(200)", "NULL", "Địa chỉ"],
    ])
    P(doc, "Nhà xuất bản được tách riêng vì nhiều tựa dùng chung một nhà xuất bản. Địa chỉ và điện thoại đổi một lần, mọi tựa của nhà đó thấy cùng một giá trị.", first=0.75, before=4)

    H(doc, "1.3.3. TAC_GIA", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_TAC_GIA", "VARCHAR2(10)", "PK", "Mã tác giả"],
        ["HO_TEN", "VARCHAR2(100)", "NOT NULL", "Họ tên"],
        ["QUOC_TICH", "VARCHAR2(60)", "NULL", "Quốc tịch"],
        ["NAM_SINH", "NUMBER(4)", "NULL, 1700–2100", "Năm sinh nếu biết"],
    ])
    P(doc, "Năm sinh là NUMBER(4) kèm CHECK vì không cần kiểu DATE khi chỉ biết năm. Giá trị NULL vẫn hợp lệ khi biên mục không có năm sinh.", first=0.75, before=4)

    H(doc, "1.3.4. SACH", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_SACH", "VARCHAR2(10)", "PK", "Mã tựa sách"],
        ["TEN_SACH", "VARCHAR2(200)", "NOT NULL", "Tên tựa"],
        ["MA_THE_LOAI", "VARCHAR2(10)", "FK, NOT NULL", "Thể loại"],
        ["MA_NXB", "VARCHAR2(10)", "FK, NOT NULL", "Nhà xuất bản"],
        ["MA_TAC_GIA", "VARCHAR2(10)", "FK, NOT NULL", "Tác giả chính"],
        ["NAM_XUAT_BAN", "NUMBER(4)", "NULL", "Năm xuất bản"],
        ["SO_TRANG", "NUMBER(5)", "NULL, > 0", "Số trang"],
        ["GIA_BIA", "NUMBER(12,0)", "NULL, >= 0", "Giá bìa, đồng"],
    ])
    P(doc, "SACH mô tả tựa, không mô tả từng cuốn trên giá. Số lượng không lưu trên SACH. Số bản sẵn sàng được đếm từ BAN_SAO. Nếu lưu số lượng trên SACH thì mỗi lần mượn phải sửa cả hai chỗ và rất dễ lệch.", first=0.75, before=4)

    H(doc, "1.3.5. BAN_SAO", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_BAN_SAO", "VARCHAR2(12)", "PK", "Mã vạch dán trên sách"],
        ["MA_SACH", "VARCHAR2(10)", "FK, NOT NULL", "Tựa của bản này"],
        ["TINH_TRANG", "VARCHAR2(20)", "TOT / HU_NHE / HONG", "Tình trạng vật lý"],
        ["TRANG_THAI", "VARCHAR2(20)", "SAN_SANG / DANG_MUON", "Còn trên giá hay đang mượn"],
        ["NGAY_NHAP", "DATE", "DEFAULT SYSDATE", "Ngày nhập kho"],
    ])
    P(doc, "Hai bản của cùng một tựa có hai MA_BAN_SAO. TRANG_THAI do trigger đồng bộ với phiếu đang mở. TINH_TRANG do thủ thư đánh giá khi nhận sách trả, trigger không đụng cột này.", first=0.75, before=4)

    H(doc, "1.3.6. DOC_GIA", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_DOC_GIA", "VARCHAR2(10)", "PK", "Mã thẻ"],
        ["HO_TEN", "VARCHAR2(100)", "NOT NULL", "Họ tên"],
        ["CCCD", "VARCHAR2(12)", "UNIQUE", "Căn cước, không trùng"],
        ["DIEN_THOAI", "VARCHAR2(15)", "NULL", "Điện thoại"],
        ["NGAY_HET_HAN", "DATE", "NOT NULL", "Ngày thẻ hết hạn"],
        ["TRANG_THAI", "VARCHAR2(20)", "CON_HAN / HET_HAN / KHOA", "Tình trạng thẻ"],
    ])
    P(doc, "CCCD unique ngăn một người có hai thẻ. Trạng thái HET_HAN hoặc KHOA là điều kiện nghiệp vụ ở quầy. Bài không thêm trigger chặn mượn theo trạng thái thẻ để giữ trigger phiếu đơn giản. Thủ thư kiểm tra thẻ trước khi lập phiếu, và câu SELECT thẻ còn hạn nằm ở chương 3.", first=0.75, before=4)

    H(doc, "1.3.7. NHAN_VIEN", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_NV", "VARCHAR2(10)", "PK", "Mã nhân viên"],
        ["HO_TEN", "VARCHAR2(100)", "NOT NULL", "Họ tên"],
        ["CHUC_VU", "VARCHAR2(50)", "NOT NULL", "Chức vụ"],
        ["DIEN_THOAI", "VARCHAR2(15)", "NULL", "Điện thoại"],
    ])
    P(doc, "NHAN_VIEN là người lập phiếu, khác với user Oracle đăng nhập. Một nhân viên có thể có hoặc không có tài khoản database. Phân quyền Oracle nằm ở chương 4, không trộn vào bảng này.", first=0.75, before=4)

    H(doc, "1.3.8. PHIEU_MUON", 3)
    table(doc, ["Thuộc tính", "Kiểu", "Ràng buộc", "Ý nghĩa"], [
        ["MA_PHIEU", "NUMBER", "PK", "Số phiếu, lấy từ sequence"],
        ["MA_BAN_SAO", "VARCHAR2(12)", "FK, NOT NULL", "Bản được mượn"],
        ["MA_DOC_GIA", "VARCHAR2(10)", "FK, NOT NULL", "Độc giả"],
        ["MA_NV", "VARCHAR2(10)", "FK, NOT NULL", "Nhân viên lập phiếu"],
        ["NGAY_MUON", "DATE", "DEFAULT SYSDATE", "Ngày mượn"],
        ["NGAY_HEN_TRA", "DATE", "NOT NULL, >= ngày mượn", "Ngày hẹn trả"],
        ["NGAY_TRA", "DATE", "NULL", "Ngày trả thực tế"],
        ["TIEN_PHAT", "NUMBER(10,0)", "DEFAULT 0, >= 0", "Tiền phạt, đồng"],
        ["TRANG_THAI", "VARCHAR2(20)", "DANG_MUON / DA_TRA", "Phiếu đang mở hay đã đóng"],
    ])
    P(doc, "Một phiếu gắn một bản sao. Không gắn trực tiếp MA_SACH vì thủ thư cho mượn một cuốn cụ thể. Tên sách lấy bằng cách nối PHIEU_MUON sang BAN_SAO rồi sang SACH. TIEN_PHAT do trigger ghi khi trả, không nhập tay.", first=0.75, before=4)
    H(doc, "1.4. Mối quan hệ và chuẩn hóa 3NF", 2)
    table(doc, ["Quan hệ", "Bậc", "Khóa ngoại", "Hành vi khi xóa cha"], [
        ["Thể loại – Sách", "1-N", "SACH.MA_THE_LOAI", "RESTRICT, không xóa thể loại còn sách"],
        ["Nhà xuất bản – Sách", "1-N", "SACH.MA_NXB", "RESTRICT"],
        ["Tác giả – Sách", "1-N", "SACH.MA_TAC_GIA", "RESTRICT, một tác giả chính"],
        ["Sách – Bản sao", "1-N", "BAN_SAO.MA_SACH", "RESTRICT, còn bản thì không xóa tựa"],
        ["Độc giả – Phiếu", "1-N", "PHIEU_MUON.MA_DOC_GIA", "RESTRICT"],
        ["Nhân viên – Phiếu", "1-N", "PHIEU_MUON.MA_NV", "RESTRICT"],
        ["Bản sao – Phiếu", "1-N", "PHIEU_MUON.MA_BAN_SAO", "RESTRICT, giữ lịch sử mượn"],
    ])
    P(doc, "Không có quan hệ N-N trong lược đồ này. Tác giả chính được nhúng vào SACH. Lịch sử mượn là các phiếu DA_TRA, không cần bảng lịch sử riêng.", first=0.75, before=4)
    P(doc, "Dạng chưa chuẩn nếu gộp tất cả vào một bảng MUON_SACH(ten_sach, the_loai, nxb, dia_chi_nxb, ma_vach, doc_gia, cccd, ngay_muon) sẽ lặp tên thể loại, địa chỉ nhà xuất bản và căn cước mỗi lần mượn. Sửa địa chỉ nhà xuất bản phải sửa nhiều dòng. Xóa phiếu cuối của một tựa thì mất luôn thông tin tựa.", first=0.75)
    P(doc, "1NF: mỗi ô một giá trị. Tên hai tác giả không viết chung một cột. Hai bản in không nhét vào một cột MA_BAN_SAO.", first=0.75)
    P(doc, "2NF: khóa chính đều là một cột, nên không có phụ thuộc bộ phận vào một phần khóa. Thuộc tính không khóa phụ thuộc cả khóa.", first=0.75)
    P(doc, "3NF: không có phụ thuộc bắc cầu. Địa chỉ nhà xuất bản phụ thuộc MA_NXB, nên nằm ở NHA_XUAT_BAN, không nằm ở SACH. Căn cước phụ thuộc MA_DOC_GIA, không nằm ở PHIEU_MUON. Tên thể loại không lặp trên SACH. TIEN_PHAT phụ thuộc ngày trả và ngày hẹn của chính phiếu, được trigger tính từ hai cột của cùng dòng, không phụ thuộc bảng khác.", first=0.75)
    P(doc, "Ràng buộc ngoài 3NF: chỉ một phiếu DANG_MUON trên một MA_BAN_SAO. Unique index thông thường không làm được vì nhiều phiếu DA_TRA trên cùng bản sao là hợp lệ. Dùng unique index trên biểu thức CASE WHEN TRANG_THAI = 'DANG_MUON' THEN MA_BAN_SAO END. Khi phiếu đã trả, biểu thức là NULL và Oracle không coi các NULL là trùng.", first=0.75)

    H(doc, "1.5. Lược đồ quan hệ schema QL_THUVIEN", 2)
    code(doc, """THE_LOAI(MA_THE_LOAI, TEN_THE_LOAI, MO_TA)
NHA_XUAT_BAN(MA_NXB, TEN_NXB, DIEN_THOAI, DIA_CHI)
TAC_GIA(MA_TAC_GIA, HO_TEN, QUOC_TICH, NAM_SINH)
SACH(MA_SACH, TEN_SACH, MA_THE_LOAI, MA_NXB, MA_TAC_GIA,
     NAM_XUAT_BAN, SO_TRANG, GIA_BIA)
BAN_SAO(MA_BAN_SAO, MA_SACH, TINH_TRANG, TRANG_THAI, NGAY_NHAP)
DOC_GIA(MA_DOC_GIA, HO_TEN, CCCD, DIEN_THOAI, NGAY_HET_HAN, TRANG_THAI)
NHAN_VIEN(MA_NV, HO_TEN, CHUC_VU, DIEN_THOAI)
PHIEU_MUON(MA_PHIEU, MA_BAN_SAO, MA_DOC_GIA, MA_NV,
           NGAY_MUON, NGAY_HEN_TRA, NGAY_TRA, TIEN_PHAT, TRANG_THAI)""")
    P(doc, "Mọi bảng của đề tài thuộc schema QL_THUVIEN, tablespace TBS_THUVIEN_DATA. Tên đối tượng viết hoa không dấu để SQL*Plus và Data Pump không phụ thuộc NLS của từng máy.", first=0.75)
    H(doc, "CHƯƠNG 2. XÂY DỰNG CƠ SỞ DỮ LIỆU TRÊN ORACLE DATABASE", 1)
    H(doc, "2.1. Tablespace mới và user mới", 2)
    P(doc, "Lệnh chạy trong PDB đang mở, ví dụ FREEPDB1, bằng SQL*Plus. Không dùng SHUTDOWN ở root. Tablespace của đề tài là SMALLFILE vì Oracle 26ai mặc định BIGFILE, và BIGFILE không nhận thêm datafile thứ hai (ORA-32771). Kích thước ban đầu 100 MB, tự nới 10 MB, trần 500 MB, đủ cho dữ liệu bài tập.", first=0.75)
    code(doc, """ALTER SESSION SET CONTAINER = FREEPDB1;

CREATE SMALLFILE TABLESPACE TBS_THUVIEN_DATA
  DATAFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_THUVIEN_DATA01.DBF'
  SIZE 100M
  AUTOEXTEND ON NEXT 10M MAXSIZE 500M
  EXTENT MANAGEMENT LOCAL
  SEGMENT SPACE MANAGEMENT AUTO;

CREATE TEMPORARY TABLESPACE TBS_THUVIEN_TEMP
  TEMPFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_THUVIEN_TEMP01.DBF'
  SIZE 50M
  AUTOEXTEND ON NEXT 10M MAXSIZE 200M;

CREATE USER QL_THUVIEN IDENTIFIED BY "ThuVien#2026"
  DEFAULT TABLESPACE TBS_THUVIEN_DATA
  TEMPORARY TABLESPACE TBS_THUVIEN_TEMP
  QUOTA UNLIMITED ON TBS_THUVIEN_DATA;

GRANT CREATE SESSION, CREATE TABLE, CREATE VIEW, CREATE SEQUENCE,
      CREATE PROCEDURE, CREATE TRIGGER TO QL_THUVIEN;""")
    P(doc, "Đường dẫn datafile phải nằm dưới thư mục của PDB, đúng như các file USERS của FREEPDB1. Nếu ghi nhầm sang thư mục user Windows, Oracle service (NT SERVICE\\OracleServiceFREE) có thể không tạo được file. Mật khẩu đặt trong dấu ngoặc kép vì có ký tự #.", first=0.75)
    P(doc, "Sau khi tạo, kiểm tra bằng dictionary, vẫn trong PDB:", first=0.75)
    code(doc, """SELECT tablespace_name, status, contents, bigfile
FROM   dba_tablespaces
WHERE  tablespace_name LIKE 'TBS_THUVIEN%';

SELECT file_name, bytes/1024/1024 mb, autoextensible, maxbytes/1024/1024 max_mb
FROM   dba_data_files
WHERE  tablespace_name = 'TBS_THUVIEN_DATA';

SELECT username, default_tablespace, temporary_tablespace, account_status
FROM   dba_users
WHERE  username = 'QL_THUVIEN';""")
    P(doc, "Kết quả mong đợi: TBS_THUVIEN_DATA có CONTENTS = PERMANENT, BIGFILE = NO, STATUS = ONLINE. TBS_THUVIEN_TEMP có CONTENTS = TEMPORARY. User QL_THUVIEN ở trạng thái OPEN, default tablespace là TBS_THUVIEN_DATA.", first=0.75)

    H(doc, "2.2. Bảng, khóa chính, khóa ngoại và ràng buộc", 2)
    P(doc, "Đăng nhập QL_THUVIEN rồi tạo bảng theo thứ tự cha trước con sau. Nếu tạo PHIEU_MUON trước BAN_SAO, khóa ngoại báo lỗi vì bảng cha chưa có.", first=0.75)
    code(doc, """CONNECT QL_THUVIEN/"ThuVien#2026"@localhost:1521/FREEPDB1

CREATE TABLE THE_LOAI (
  MA_THE_LOAI  VARCHAR2(10)  CONSTRAINT PK_THE_LOAI PRIMARY KEY,
  TEN_THE_LOAI VARCHAR2(100) CONSTRAINT NN_TL_TEN NOT NULL,
  MO_TA        VARCHAR2(300),
  CONSTRAINT UQ_TEN_THE_LOAI UNIQUE (TEN_THE_LOAI)
);

CREATE TABLE NHA_XUAT_BAN (
  MA_NXB     VARCHAR2(10)  CONSTRAINT PK_NXB PRIMARY KEY,
  TEN_NXB    VARCHAR2(150) CONSTRAINT NN_NXB_TEN NOT NULL,
  DIEN_THOAI VARCHAR2(20),
  DIA_CHI    VARCHAR2(200)
);

CREATE TABLE TAC_GIA (
  MA_TAC_GIA VARCHAR2(10)  CONSTRAINT PK_TAC_GIA PRIMARY KEY,
  HO_TEN     VARCHAR2(100) CONSTRAINT NN_TG_TEN NOT NULL,
  QUOC_TICH  VARCHAR2(60),
  NAM_SINH   NUMBER(4),
  CONSTRAINT CK_TG_NAM CHECK (NAM_SINH IS NULL OR NAM_SINH BETWEEN 1700 AND 2100)
);

CREATE TABLE SACH (
  MA_SACH      VARCHAR2(10)  CONSTRAINT PK_SACH PRIMARY KEY,
  TEN_SACH     VARCHAR2(200) CONSTRAINT NN_SACH_TEN NOT NULL,
  MA_THE_LOAI  VARCHAR2(10)  CONSTRAINT NN_SACH_TL NOT NULL,
  MA_NXB       VARCHAR2(10)  CONSTRAINT NN_SACH_NXB NOT NULL,
  MA_TAC_GIA   VARCHAR2(10)  CONSTRAINT NN_SACH_TG NOT NULL,
  NAM_XUAT_BAN NUMBER(4),
  SO_TRANG     NUMBER(5),
  GIA_BIA      NUMBER(12,0),
  CONSTRAINT FK_SACH_TL FOREIGN KEY (MA_THE_LOAI) REFERENCES THE_LOAI(MA_THE_LOAI),
  CONSTRAINT FK_SACH_NXB FOREIGN KEY (MA_NXB) REFERENCES NHA_XUAT_BAN(MA_NXB),
  CONSTRAINT FK_SACH_TG FOREIGN KEY (MA_TAC_GIA) REFERENCES TAC_GIA(MA_TAC_GIA),
  CONSTRAINT CK_SACH_TRANG CHECK (SO_TRANG IS NULL OR SO_TRANG > 0),
  CONSTRAINT CK_SACH_GIA CHECK (GIA_BIA IS NULL OR GIA_BIA >= 0)
);""")
    code(doc, """CREATE TABLE BAN_SAO (
  MA_BAN_SAO VARCHAR2(12) CONSTRAINT PK_BAN_SAO PRIMARY KEY,
  MA_SACH    VARCHAR2(10) CONSTRAINT NN_BS_SACH NOT NULL,
  TINH_TRANG VARCHAR2(20) DEFAULT 'TOT' CONSTRAINT NN_BS_TT NOT NULL,
  TRANG_THAI VARCHAR2(20) DEFAULT 'SAN_SANG' CONSTRAINT NN_BS_TR NOT NULL,
  NGAY_NHAP  DATE DEFAULT SYSDATE,
  CONSTRAINT FK_BS_SACH FOREIGN KEY (MA_SACH) REFERENCES SACH(MA_SACH),
  CONSTRAINT CK_BS_TINH CHECK (TINH_TRANG IN ('TOT','HU_NHE','HONG')),
  CONSTRAINT CK_BS_TRANG CHECK (TRANG_THAI IN ('SAN_SANG','DANG_MUON'))
);

CREATE TABLE DOC_GIA (
  MA_DOC_GIA   VARCHAR2(10)  CONSTRAINT PK_DOC_GIA PRIMARY KEY,
  HO_TEN       VARCHAR2(100) CONSTRAINT NN_DG_TEN NOT NULL,
  CCCD         VARCHAR2(12),
  DIEN_THOAI   VARCHAR2(15),
  NGAY_HET_HAN DATE CONSTRAINT NN_DG_HAN NOT NULL,
  TRANG_THAI   VARCHAR2(20) DEFAULT 'CON_HAN' CONSTRAINT NN_DG_TR NOT NULL,
  CONSTRAINT UQ_DG_CCCD UNIQUE (CCCD),
  CONSTRAINT CK_DG_TRANG CHECK (TRANG_THAI IN ('CON_HAN','HET_HAN','KHOA'))
);

CREATE TABLE NHAN_VIEN (
  MA_NV      VARCHAR2(10)  CONSTRAINT PK_NV PRIMARY KEY,
  HO_TEN     VARCHAR2(100) CONSTRAINT NN_NV_TEN NOT NULL,
  CHUC_VU    VARCHAR2(50)  CONSTRAINT NN_NV_CV NOT NULL,
  DIEN_THOAI VARCHAR2(15)
);

CREATE TABLE PHIEU_MUON (
  MA_PHIEU     NUMBER        CONSTRAINT PK_PHIEU PRIMARY KEY,
  MA_BAN_SAO   VARCHAR2(12)  CONSTRAINT NN_PM_BS NOT NULL,
  MA_DOC_GIA   VARCHAR2(10)  CONSTRAINT NN_PM_DG NOT NULL,
  MA_NV        VARCHAR2(10)  CONSTRAINT NN_PM_NV NOT NULL,
  NGAY_MUON    DATE DEFAULT SYSDATE CONSTRAINT NN_PM_NM NOT NULL,
  NGAY_HEN_TRA DATE CONSTRAINT NN_PM_HEN NOT NULL,
  NGAY_TRA     DATE,
  TIEN_PHAT    NUMBER(10,0) DEFAULT 0 CONSTRAINT NN_PM_PHAT NOT NULL,
  TRANG_THAI   VARCHAR2(20) DEFAULT 'DANG_MUON' CONSTRAINT NN_PM_TR NOT NULL,
  CONSTRAINT FK_PM_BS FOREIGN KEY (MA_BAN_SAO) REFERENCES BAN_SAO(MA_BAN_SAO),
  CONSTRAINT FK_PM_DG FOREIGN KEY (MA_DOC_GIA) REFERENCES DOC_GIA(MA_DOC_GIA),
  CONSTRAINT FK_PM_NV FOREIGN KEY (MA_NV) REFERENCES NHAN_VIEN(MA_NV),
  CONSTRAINT CK_PM_NGAY CHECK (NGAY_HEN_TRA >= NGAY_MUON),
  CONSTRAINT CK_PM_PHAT CHECK (TIEN_PHAT >= 0),
  CONSTRAINT CK_PM_TRANG CHECK (TRANG_THAI IN ('DANG_MUON','DA_TRA'))
);

CREATE UNIQUE INDEX UQ_MOT_PHIEU_DANG_MUON
  ON PHIEU_MUON (
    CASE WHEN TRANG_THAI = 'DANG_MUON' THEN MA_BAN_SAO END
  );""")
    P(doc, "Tên ràng buộc đặt sẵn (PK_, FK_, CK_, UQ_, NN_) để thông báo lỗi của Oracle chỉ đúng chỗ sai, thay vì tên SYS_C do hệ thống tự sinh. Index UQ_MOT_PHIEU_DANG_MUON cho phép nhiều phiếu DA_TRA trên một bản sao và cấm phiếu DANG_MUON thứ hai.", first=0.75)
    H(doc, "2.3. Sequence và trigger", 2)
    P(doc, "MA_PHIEU không nhập tay. Sequence SEQ_PHIEU_MUON bắt đầu từ 1, bước 1. Trigger BEFORE INSERT điền số phiếu khi cột để NULL, và trigger BEFORE INSERT OR UPDATE tính phạt rồi đồng bộ BAN_SAO.", first=0.75)
    code(doc, """CREATE SEQUENCE SEQ_PHIEU_MUON START WITH 1 INCREMENT BY 1 NOCACHE;

CREATE OR REPLACE TRIGGER TRG_PHIEU_MUON
BEFORE INSERT OR UPDATE ON PHIEU_MUON
FOR EACH ROW
DECLARE
  v_phat NUMBER := 0;
BEGIN
  IF INSERTING AND :NEW.MA_PHIEU IS NULL THEN
    :NEW.MA_PHIEU := SEQ_PHIEU_MUON.NEXTVAL;
  END IF;

  IF :NEW.TRANG_THAI = 'DA_TRA' THEN
    IF :NEW.NGAY_TRA IS NULL THEN
      :NEW.NGAY_TRA := SYSDATE;
    END IF;
    IF :NEW.NGAY_TRA > :NEW.NGAY_HEN_TRA THEN
      v_phat := TRUNC(:NEW.NGAY_TRA) - TRUNC(:NEW.NGAY_HEN_TRA);
      :NEW.TIEN_PHAT := v_phat * 2000;
    ELSE
      :NEW.TIEN_PHAT := 0;
    END IF;
    UPDATE BAN_SAO
       SET TRANG_THAI = 'SAN_SANG'
     WHERE MA_BAN_SAO = :NEW.MA_BAN_SAO;
  ELSIF :NEW.TRANG_THAI = 'DANG_MUON' THEN
    :NEW.NGAY_TRA := NULL;
    :NEW.TIEN_PHAT := 0;
    UPDATE BAN_SAO
       SET TRANG_THAI = 'DANG_MUON'
     WHERE MA_BAN_SAO = :NEW.MA_BAN_SAO;
  END IF;
END;
/""")
    P(doc, "Mức phạt 2.000 đồng/ngày là quy ước của bài. TRUNC bỏ phần giờ để một phiếu trả trong cùng ngày hẹn không bị tính một ngày. Khi phiếu còn DANG_MUON, trigger xóa ngày trả và phạt về 0, tránh dòng vừa đang mượn vừa có tiền phạt.", first=0.75)
    P(doc, "Trigger có UPDATE bảng BAN_SAO. Bảng đó không có trigger đệ quy, nên không loop. Nếu sau này thêm trigger trên BAN_SAO mà trigger đó lại sửa PHIEU_MUON thì phải giới hạn điều kiện, nếu không Oracle báo mutating hoặc đệ quy.", first=0.75)

    H(doc, "2.4. Kiểm tra lược đồ trên data dictionary", 2)
    code(doc, """SELECT table_name FROM user_tables ORDER BY table_name;

SELECT constraint_name, constraint_type, table_name, status
FROM   user_constraints
WHERE  table_name IN
       ('THE_LOAI','NHA_XUAT_BAN','TAC_GIA','SACH',
        'BAN_SAO','DOC_GIA','NHAN_VIEN','PHIEU_MUON')
ORDER BY table_name, constraint_type;

SELECT sequence_name, min_value, increment_by FROM user_sequences;

SELECT trigger_name, table_name, status FROM user_triggers;

SELECT index_name, uniqueness FROM user_indexes
WHERE  index_name = 'UQ_MOT_PHIEU_DANG_MUON';""")
    P(doc, "USER_TABLES phải có đúng 8 bảng. USER_CONSTRAINTS có loại P (khóa chính), R (khóa ngoại), C (CHECK hoặc NOT NULL) và U (unique). Trigger TRG_PHIEU_MUON ở trạng thái ENABLED. Index UQ_MOT_PHIEU_DANG_MUON có UNIQUENESS = UNIQUE.", first=0.75)

    H(doc, "2.5. Dữ liệu mẫu", 2)
    P(doc, "Dữ liệu đủ để chương 3 có nhóm rỗng, phiếu quá hạn, phiếu trả đúng hạn, phiếu trả muộn và một tựa chưa ai mượn. Ngày dùng kiểu DATE 'YYYY-MM-DD'. Hôm nay của bài là 04/12/2026, nên phiếu hẹn trả 15/11/2026 đã quá hạn, phiếu hẹn 20/12/2026 thì chưa.", first=0.75)
    code(doc, """INSERT INTO THE_LOAI VALUES ('TL01','Văn học','Tiểu thuyết và truyện');
INSERT INTO THE_LOAI VALUES ('TL02','Tin học','Cơ sở dữ liệu và lập trình');
INSERT INTO THE_LOAI VALUES ('TL04','Lịch sử','Lịch sử Việt Nam');

INSERT INTO NHA_XUAT_BAN VALUES ('NXB01','NXB Trẻ','0283822432','TP. Hồ Chí Minh');
INSERT INTO NHA_XUAT_BAN VALUES ('NXB02','NXB Giáo dục','0243822081','Hà Nội');
INSERT INTO NHA_XUAT_BAN VALUES ('NXB03','NXB Kim Đồng','0243943473','Hà Nội');

INSERT INTO TAC_GIA VALUES ('TG01','Nam Cao','Việt Nam',1917);
INSERT INTO TAC_GIA VALUES ('TG02','Nguyễn Nhật Ánh','Việt Nam',1955);
INSERT INTO TAC_GIA VALUES ('TG03','Nguyễn Du','Việt Nam',1766);
INSERT INTO TAC_GIA VALUES ('TG04','Trần Trọng Kim','Việt Nam',1883);

INSERT INTO SACH VALUES ('S01','Chí Phèo','TL01','NXB02','TG01',2004,120,45000);
INSERT INTO SACH VALUES ('S02','Mắt biếc','TL01','NXB01','TG02',2019,280,89000);
INSERT INTO SACH VALUES ('S03','Nhập môn Oracle','TL02','NXB02','TG04',2024,360,120000);
INSERT INTO SACH VALUES ('S04','Truyện Kiều','TL01','NXB03','TG03',2018,220,65000);
INSERT INTO SACH VALUES ('S05','Lịch sử Việt Nam','TL04','NXB02','TG04',2020,400,98000);

INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS01','S01','TOT');
INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS02','S01','TOT');
INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS03','S02','HU_NHE');
INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS04','S03','TOT');
INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS05','S04','TOT');
INSERT INTO BAN_SAO (MA_BAN_SAO, MA_SACH, TINH_TRANG) VALUES ('BS06','S05','TOT');

INSERT INTO DOC_GIA VALUES ('DG01','Nguyễn Văn An','001090001111','0912000111', DATE '2027-06-30','CON_HAN');
INSERT INTO DOC_GIA VALUES ('DG02','Trần Thị Bình','001090002222','0912000222', DATE '2027-03-31','CON_HAN');
INSERT INTO DOC_GIA VALUES ('DG03','Lê Văn Cường','001090003333','0912000333', DATE '2026-01-31','HET_HAN');
INSERT INTO DOC_GIA VALUES ('DG04','Phạm Thu Hà','001090004444','0912000444', DATE '2027-12-31','CON_HAN');

INSERT INTO NHAN_VIEN VALUES ('NV01','Đỗ Thu Hà','Thủ thư','0903111222');
INSERT INTO NHAN_VIEN VALUES ('NV02','Ngô Minh Đức','Thủ kho','0903111333');

INSERT INTO PHIEU_MUON (MA_BAN_SAO, MA_DOC_GIA, MA_NV, NGAY_MUON, NGAY_HEN_TRA, TRANG_THAI)
VALUES ('BS01','DG01','NV01', DATE '2026-11-01', DATE '2026-11-15', 'DANG_MUON');

INSERT INTO PHIEU_MUON (MA_BAN_SAO, MA_DOC_GIA, MA_NV, NGAY_MUON, NGAY_HEN_TRA, NGAY_TRA, TRANG_THAI)
VALUES ('BS03','DG01','NV01', DATE '2026-10-01', DATE '2026-10-15', DATE '2026-10-20', 'DA_TRA');

INSERT INTO PHIEU_MUON (MA_BAN_SAO, MA_DOC_GIA, MA_NV, NGAY_MUON, NGAY_HEN_TRA, NGAY_TRA, TRANG_THAI)
VALUES ('BS05','DG02','NV02', DATE '2026-09-01', DATE '2026-09-15', DATE '2026-09-14', 'DA_TRA');

INSERT INTO PHIEU_MUON (MA_BAN_SAO, MA_DOC_GIA, MA_NV, NGAY_MUON, NGAY_HEN_TRA, TRANG_THAI)
VALUES ('BS06','DG04','NV01', DATE '2026-12-01', DATE '2026-12-20', 'DANG_MUON');

COMMIT;""")
    P(doc, "Sau COMMIT, trigger đã chạy trên từng INSERT. Trạng thái bản sao kỳ vọng:", first=0.75)
    table(doc, ["Bản sao", "Tựa", "Trạng thái", "Vì sao"], [
        ["BS01", "Chí Phèo", "DANG_MUON", "Phiếu DG01 còn mở, hẹn 15/11/2026"],
        ["BS02", "Chí Phèo", "SAN_SANG", "Chưa có phiếu"],
        ["BS03", "Mắt biếc", "SAN_SANG", "Đã trả 20/10, phạt 5 ngày = 10.000"],
        ["BS04", "Nhập môn Oracle", "SAN_SANG", "Chưa ai mượn"],
        ["BS05", "Truyện Kiều", "SAN_SANG", "Trả 14/09, trước hạn, phạt 0"],
        ["BS06", "Lịch sử Việt Nam", "DANG_MUON", "Phiếu DG04 còn mở, hẹn 20/12/2026"],
    ])
    P(doc, "Kiểm tra nhanh:", first=0.75, before=4)
    code(doc, """SELECT ma_ban_sao, trang_thai FROM ban_sao ORDER BY ma_ban_sao;

SELECT ma_phieu, ma_ban_sao, trang_thai, tien_phat
FROM   phieu_muon
ORDER BY ma_phieu;""")
    P(doc, "Phiếu BS03 phải có TIEN_PHAT = 10000. Phiếu BS05 có TIEN_PHAT = 0. Hai phiếu đang mượn có TIEN_PHAT = 0 và NGAY_TRA để trống. Thử mượn tiếp BS01 sẽ vướng unique index:", first=0.75)
    code(doc, """INSERT INTO PHIEU_MUON (MA_BAN_SAO, MA_DOC_GIA, MA_NV, NGAY_MUON, NGAY_HEN_TRA, TRANG_THAI)
VALUES ('BS01','DG02','NV01', DATE '2026-12-04', DATE '2026-12-18', 'DANG_MUON');""")
    P(doc, "Oracle báo ORA-00001 trên UQ_MOT_PHIEU_DANG_MUON. ROLLBACK câu lỗi đó. Đây là bằng chứng ràng buộc một bản sao chỉ một phiếu đang mở.", first=0.75)
    H(doc, "CHƯƠNG 3. TRUY VẤN SQL NGHIỆP VỤ VÀ THỐNG KÊ", 1)
    P(doc, "Mọi câu trong chương này chạy bởi QL_THUVIEN trên dữ liệu mục 2.5. Kết quả viết kèm từng câu để đối chiếu khi thực hành. Số liệu không đổi nếu chưa chạy phần UPDATE trả sách ở cuối chương.", first=0.75)

    H(doc, "3.1. Kết nối nhiều bảng", 2)
    P(doc, "Bản sao còn trên giá, kèm tên sách và thể loại. Quầy dùng câu này khi độc giả hỏi một tựa còn cuốn nào.", first=0.75)
    code(doc, """SELECT b.ma_ban_sao, s.ten_sach, t.ten_the_loai, b.tinh_trang
FROM   ban_sao b
JOIN   sach s ON s.ma_sach = b.ma_sach
JOIN   the_loai t ON t.ma_the_loai = s.ma_the_loai
WHERE  b.trang_thai = 'SAN_SANG'
ORDER BY s.ten_sach, b.ma_ban_sao;""")
    P(doc, "Kết quả 4 dòng: BS02 Chí Phèo, BS03 Mắt biếc, BS04 Nhập môn Oracle, BS05 Truyện Kiều. BS01 và BS06 không xuất hiện vì đang mượn.", first=0.75)
    P(doc, "Thẻ còn hạn, dùng khi lập phiếu:", first=0.75)
    code(doc, """SELECT ma_doc_gia, ho_ten, ngay_het_han
FROM   doc_gia
WHERE  trang_thai = 'CON_HAN'
AND    ngay_het_han >= TRUNC(SYSDATE)
ORDER BY ho_ten;""")
    P(doc, "DG01, DG02, DG04 còn hạn. DG03 có trạng thái HET_HAN nên bị loại, dù câu không cần so ngày.", first=0.75)
    P(doc, "Chi tiết phiếu, nối đủ độc giả, nhân viên, bản sao, tựa:", first=0.75)
    code(doc, """SELECT p.ma_phieu, d.ho_ten AS doc_gia, s.ten_sach, b.ma_ban_sao,
       n.ho_ten AS thu_thu, p.ngay_muon, p.ngay_hen_tra, p.ngay_tra,
       p.tien_phat, p.trang_thai
FROM   phieu_muon p
JOIN   doc_gia d   ON d.ma_doc_gia = p.ma_doc_gia
JOIN   nhan_vien n ON n.ma_nv = p.ma_nv
JOIN   ban_sao b   ON b.ma_ban_sao = p.ma_ban_sao
JOIN   sach s      ON s.ma_sach = b.ma_sach
ORDER BY p.ma_phieu;""")
    P(doc, "Bốn phiếu. Phiếu 2 (BS03) phạt 10000. Phiếu 3 (BS05) phạt 0 vì trả trước hạn một ngày. Hai phiếu đang mượn do NV01 lập, phiếu Truyện Kiều do NV02 lập.", first=0.75)

    H(doc, "3.2. Gom nhóm và ROLLUP", 2)
    P(doc, "Đếm lượt mượn theo thể loại. LEFT JOIN giữ thể loại chưa có phiếu.", first=0.75)
    code(doc, """SELECT t.ma_the_loai, t.ten_the_loai, COUNT(p.ma_phieu) AS luot_muon
FROM   the_loai t
LEFT JOIN sach s ON s.ma_the_loai = t.ma_the_loai
LEFT JOIN ban_sao b ON b.ma_sach = s.ma_sach
LEFT JOIN phieu_muon p ON p.ma_ban_sao = b.ma_ban_sao
GROUP BY t.ma_the_loai, t.ten_the_loai
ORDER BY t.ma_the_loai;""")
    P(doc, "Văn học (TL01) có 3 lượt: Chí Phèo (BS01), Mắt biếc (BS03) và Truyện Kiều (BS05). Lịch sử (TL04) có 1 lượt: Lịch sử Việt Nam (BS06). Tin học (TL02) là 0 vì Nhập môn Oracle chưa được mượn. Nếu dùng INNER JOIN, dòng Tin học biến mất và báo cáo cuối tháng sẽ tưởng thư viện không có thể loại đó.", first=0.75)
    P(doc, "Số bản và số bản đang mượn theo nhà xuất bản, kèm dòng tổng bằng ROLLUP:", first=0.75)
    code(doc, """SELECT n.ten_nxb,
       COUNT(b.ma_ban_sao) AS so_ban,
       SUM(CASE WHEN b.trang_thai = 'DANG_MUON' THEN 1 ELSE 0 END) AS dang_muon
FROM   nha_xuat_ban n
LEFT JOIN sach s ON s.ma_nxb = n.ma_nxb
LEFT JOIN ban_sao b ON b.ma_sach = s.ma_sach
GROUP BY ROLLUP (n.ten_nxb)
ORDER BY n.ten_nxb NULLS LAST;""")
    P(doc, "NXB Giáo dục: Chí Phèo 2 bản (1 đang mượn), Nhập môn Oracle 1 bản sẵn sàng, Lịch sử Việt Nam 1 bản đang mượn, cộng 4 bản và 2 đang mượn. NXB Trẻ: 1 bản Mắt biếc, 0 đang mượn. NXB Kim Đồng: 1 bản Truyện Kiều, 0 đang mượn. Dòng ROLLUP có TEN_NXB để trống, SO_BAN = 6, DANG_MUON = 2.", first=0.75)

    H(doc, "3.3. Truy vấn lồng và tương quan", 2)
    P(doc, "Độc giả có số phiếu cao hơn trung bình của những người đã từng mượn. Trung bình là 4 phiếu / 3 độc giả = 1,33. Chỉ DG01 (2 phiếu) vượt ngưỡng. DG03 không có phiếu nên không vào tập con.", first=0.75)
    code(doc, """SELECT d.ma_doc_gia, d.ho_ten, COUNT(*) AS so_phieu
FROM   doc_gia d
JOIN   phieu_muon p ON p.ma_doc_gia = d.ma_doc_gia
GROUP BY d.ma_doc_gia, d.ho_ten
HAVING COUNT(*) > (
  SELECT AVG(so_phieu) FROM (
    SELECT COUNT(*) AS so_phieu
    FROM   phieu_muon
    GROUP BY ma_doc_gia
  )
);""")
    P(doc, "Tựa chưa từng được mượn, kể cả khi tựa đã có bản sao trên giá:", first=0.75)
    code(doc, """SELECT s.ma_sach, s.ten_sach
FROM   sach s
WHERE  NOT EXISTS (
  SELECT 1
  FROM   ban_sao b
  JOIN   phieu_muon p ON p.ma_ban_sao = b.ma_ban_sao
  WHERE  b.ma_sach = s.ma_sach
);""")
    P(doc, "Chỉ S03 Nhập môn Oracle. Chí Phèo vẫn bị loại dù BS02 chưa mượn, vì BS01 đã có phiếu. NOT EXISTS so từng tựa với tập phiếu, không đếm số bản còn sẵn.", first=0.75)
    P(doc, "Số ngày quá hạn của phiếu đang mở. GREATEST giữ 0 khi chưa tới hạn, tránh số âm trên phiếu BS06.", first=0.75)
    code(doc, """SELECT p.ma_phieu, d.ho_ten, s.ten_sach, p.ngay_hen_tra,
       GREATEST(TRUNC(SYSDATE) - TRUNC(p.ngay_hen_tra), 0) AS ngay_qua_han
FROM   phieu_muon p
JOIN   doc_gia d ON d.ma_doc_gia = p.ma_doc_gia
JOIN   ban_sao b ON b.ma_ban_sao = p.ma_ban_sao
JOIN   sach s ON s.ma_sach = b.ma_sach
WHERE  p.trang_thai = 'DANG_MUON'
ORDER BY ngay_qua_han DESC;""")
    P(doc, "Với SYSDATE là 04/12/2026, BS01 quá hạn 19 ngày (từ 15/11 đến 04/12). BS06 hẹn 20/12 nên cột ngày quá hạn bằng 0. Tiền phạt của hai phiếu này vẫn là 0 cho đến khi trả, vì trigger chỉ tính phạt lúc chuyển sang DA_TRA.", first=0.75)

    H(doc, "3.4. CTE, cập nhật trả sách và view", 2)
    P(doc, "Phiếu giữ sách hơn 14 ngày, tính tới ngày trả hoặc tới hôm nay nếu chưa trả:", first=0.75)
    code(doc, """WITH so_ngay AS (
  SELECT p.ma_phieu, s.ten_sach, d.ho_ten,
         TRUNC(NVL(p.ngay_tra, SYSDATE)) - TRUNC(p.ngay_muon) AS so_ngay_giu
  FROM   phieu_muon p
  JOIN   doc_gia d ON d.ma_doc_gia = p.ma_doc_gia
  JOIN   ban_sao b ON b.ma_ban_sao = p.ma_ban_sao
  JOIN   sach s ON s.ma_sach = b.ma_sach
)
SELECT * FROM so_ngay
WHERE  so_ngay_giu > 14
ORDER BY so_ngay_giu DESC;""")
    P(doc, "BS01 giữ từ 01/11 đến 04/12 là 33 ngày. BS03 giữ từ 01/10 đến 20/10 là 19 ngày. BS05 giữ 13 ngày và BS06 giữ 3 ngày nên không vào kết quả.", first=0.75)
    P(doc, "Trả BS01 ngày 20/11/2026. Trigger đặt phạt (20/11 trừ 15/11) nhân 2.000 = 10.000 và đưa bản sao về SAN_SANG.", first=0.75)
    code(doc, """UPDATE phieu_muon
SET    trang_thai = 'DA_TRA',
       ngay_tra = DATE '2026-11-20'
WHERE  ma_ban_sao = 'BS01'
AND    trang_thai = 'DANG_MUON';

SELECT ma_ban_sao, trang_thai FROM ban_sao WHERE ma_ban_sao = 'BS01';
SELECT tien_phat, ngay_tra, trang_thai FROM phieu_muon WHERE ma_ban_sao = 'BS01';""")
    P(doc, "Nếu muốn giữ nguyên số liệu các câu thống kê phía trên cho lần chạy lại, dùng ROLLBACK thay vì COMMIT. Sau ROLLBACK, BS01 trở lại DANG_MUON. Nếu COMMIT, các câu đếm đang mượn giảm một và BS01 không còn trong danh sách quá hạn.", first=0.75)
    P(doc, "View V_QUA_HAN gom phiếu đang mở và đã quá ngày hẹn. Thủ thư chỉ cần SELECT * FROM view, không viết lại bốn bảng nối.", first=0.75)
    code(doc, """CREATE OR REPLACE VIEW V_QUA_HAN AS
SELECT p.ma_phieu, d.ho_ten, d.dien_thoai, s.ten_sach, b.ma_ban_sao,
       p.ngay_hen_tra,
       TRUNC(SYSDATE) - TRUNC(p.ngay_hen_tra) AS so_ngay,
       (TRUNC(SYSDATE) - TRUNC(p.ngay_hen_tra)) * 2000 AS phat_du_kien
FROM   phieu_muon p
JOIN   doc_gia d ON d.ma_doc_gia = p.ma_doc_gia
JOIN   ban_sao b ON b.ma_ban_sao = p.ma_ban_sao
JOIN   sach s ON s.ma_sach = b.ma_sach
WHERE  p.trang_thai = 'DANG_MUON'
AND    TRUNC(p.ngay_hen_tra) < TRUNC(SYSDATE);

SELECT * FROM v_qua_han;""")
    P(doc, "Trước khi trả BS01, view có một dòng Chí Phèo, 19 ngày, phạt dự kiến 38.000. BS06 không vào view vì chưa tới hạn. PHAT_DU_KIEN chỉ là số dự kiến trên view. Cột TIEN_PHAT của phiếu vẫn bằng 0 cho đến lúc trả.", first=0.75)
    H(doc, "CHƯƠNG 4. QUẢN TRỊ CƠ SỞ DỮ LIỆU ORACLE", 1)
    P(doc, "Chương này dùng SQL*Plus với Oracle AI Database 26ai Free, instance FREE, cổng 1521. Ứng dụng khác đang nối FREEPDB1 nên không SHUTDOWN instance, không ALTER SYSTEM ở root theo kiểu làm rơi session hiện có, và không đụng schema ứng dụng đang chạy. Các thao tác đóng mở, read only, restricted chỉ làm trên PDB thí nghiệm hoặc trên session xem thông số. Datafile thêm, đổi, xóa, di chuyển và phục hồi làm trên tablespace rỗng TBS_TV_DEMO, TBS_TV_MOVE, TBS_TV_REC, không đụng TBS_THUVIEN_DATA đang chứa 8 bảng.", first=0.75)
    P(doc, "Đăng nhập quản trị:", first=0.75)
    code(doc, """sqlplus / as sysdba
SHOW CON_NAME
SHOW USER
SELECT name, open_mode, database_role, log_mode FROM v$database;
SELECT con_id, name, open_mode, restricted FROM v$pdbs ORDER BY con_id;""")
    P(doc, "Instance FREE ở READ WRITE, LOG_MODE là NOARCHIVELOG. PDB$SEED ở READ ONLY. FREEPDB1 ở READ WRITE và RESTRICTED = NO. Mọi lệnh ALTER PLUGGABLE DATABASE phía dưới chỉ đích danh PDB thí nghiệm, không ghi FREEPDB1.", first=0.75)

    H(doc, "4.1. Quản lý instance", 2)
    H(doc, "4.1.1. Xem chế độ mở và tham số khởi động", 3)
    P(doc, "Trước khi đổi gì, ghi lại trạng thái. STARTUP ở root khi instance đã mở trả ORA-01081 và không khởi động lại. Đó là tín hiệu an toàn: lệnh STARTUP nhầm không làm rơi các connection đang có.", first=0.75)
    code(doc, """SELECT instance_name, status, database_status, logins, shutdown_pending
FROM   v$instance;

SELECT name, value, isdefault
FROM   v$parameter
WHERE  name IN ('db_name','spfile','processes','sessions','open_cursors','sga_target')
ORDER BY name;

STARTUP;""")
    P(doc, "Cột STATUS của instance là OPEN, LOGINS là ALLOWED. SPFILE trỏ tới file spfile của home 26ai. Lệnh STARTUP cuối cùng báo ORA-01081: cannot start already-running ORACLE. Không chạy SHUTDOWN IMMEDIATE, SHUTDOWN TRANSACTIONAL hay SHUTDOWN ABORT ở container CDB$ROOT.", first=0.75)
    P(doc, "SHUTDOWN NORMAL cũng không dùng. Session SQL*Plus hiện tại chính là một connection, nên NORMAL chờ chính nó và treo. Nếu cần đóng một PDB, dùng ALTER PLUGGABLE DATABASE ... CLOSE, không dùng SHUTDOWN khi session đang ở root.", first=0.75)

    H(doc, "4.1.2. Đóng và mở PDB thí nghiệm", 3)
    P(doc, "Tạo PDB G10_LAB từ seed nếu máy chưa có, rồi chỉ đóng mở PDB đó. FILE_NAME_CONVERT tách file khỏi pdbseed. Admin user của PDB nhận role DBA bên trong PDB, không phải SYS của cả instance.", first=0.75)
    code(doc, """CREATE PLUGGABLE DATABASE g10_lab
  ADMIN USER g10_admin IDENTIFIED BY "G10lab_2026"
  ROLES = (DBA)
  FILE_NAME_CONVERT = (
    'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\pdbseed\\',
    'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\G10_LAB\\'
  );

ALTER PLUGGABLE DATABASE g10_lab OPEN;
ALTER PLUGGABLE DATABASE g10_lab SAVE STATE;

ALTER SESSION SET CONTAINER = g10_lab;
ALTER PLUGGABLE DATABASE g10_lab CLOSE IMMEDIATE;
ALTER PLUGGABLE DATABASE g10_lab OPEN;
ALTER SESSION SET CONTAINER = CDB$ROOT;

SELECT name, open_mode FROM v$pdbs
WHERE  name IN ('FREEPDB1','G10_LAB');""")
    P(doc, "Thông báo khi CLOSE là Pluggable Database closed. FREEPDB1 vẫn READ WRITE. SAVE STATE giúp lần sau instance mở lại thì G10_LAB cũng mở, khỏi phải OPEN tay. Nếu PDB đã tồn tại, bỏ qua CREATE và chỉ chạy CLOSE / OPEN.", first=0.75)

    H(doc, "4.1.3. Mở PDB ở READ ONLY", 3)
    code(doc, """ALTER SESSION SET CONTAINER = g10_lab;
ALTER PLUGGABLE DATABASE g10_lab CLOSE IMMEDIATE;
ALTER PLUGGABLE DATABASE g10_lab OPEN READ ONLY;

CREATE TABLE tv_test (id NUMBER);
""")
    P(doc, "CREATE TABLE trong PDB read only báo ORA-16000: database or pluggable database open for read-only access. SELECT vẫn chạy. Sau kiểm tra, mở lại READ WRITE để các mục sau dùng được PDB:", first=0.75)
    code(doc, """ALTER PLUGGABLE DATABASE g10_lab CLOSE IMMEDIATE;
ALTER PLUGGABLE DATABASE g10_lab OPEN READ WRITE;
SELECT open_mode FROM v$pdbs WHERE name = 'G10_LAB';""")

    H(doc, "4.1.4. Restricted session trên PDB", 3)
    P(doc, "ENABLE RESTRICTED SESSION ở CDB$ROOT chặn cả đăng nhập mới vào FREEPDB1. Vì vậy chỉ bật restricted trong G10_LAB. User thường gặp ORA-01035. User có quyền RESTRICTED SESSION, hoặc SYS, vẫn vào được. sqlplus nên gọi với -L để hết quyền thì thoát, không nuốt các dòng lệnh phía sau thành username.", first=0.75)
    code(doc, """ALTER SESSION SET CONTAINER = g10_lab;
ALTER SYSTEM ENABLE RESTRICTED SESSION;
SELECT name, restricted FROM v$pdbs WHERE name = 'G10_LAB';

-- cửa sổ khác, user không có quyền RESTRICTED SESSION:
-- sqlplus -L tv_thuthu/"ThuThu#2026"@localhost:1521/g10_lab

ALTER SYSTEM DISABLE RESTRICTED SESSION;
ALTER PLUGGABLE DATABASE g10_lab SAVE STATE;""")
    P(doc, "Sau DISABLE, RESTRICTED trở lại NO. Không đổi MEMORY_TARGET hay PROCESSES trong bài này. Xem tham số là đủ. ALTER SYSTEM SET ... SCOPE=SPFILE rồi SHUTDOWN mới có hiệu lực với nhiều tham số tĩnh, mà SHUTDOWN instance là việc bài không làm.", first=0.75)

    H(doc, "4.2. Quản lý tablespace và datafile", 2)
    P(doc, "Các tablespace mục này tạo SMALLFILE, đặt tên TBS_TV_DEMO, TBS_TV_MOVE, TBS_TV_REC. Xóa chúng ở cuối mục không ảnh hưởng TBS_THUVIEN_DATA.", first=0.75)

    H(doc, "4.2.1. Tạo, thêm file, bật tắt AUTOEXTEND", 3)
    code(doc, """ALTER SESSION SET CONTAINER = FREEPDB1;

CREATE SMALLFILE TABLESPACE TBS_TV_DEMO
  DATAFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_DEMO01.DBF'
  SIZE 20M
  AUTOEXTEND ON NEXT 5M MAXSIZE 100M;

ALTER TABLESPACE TBS_TV_DEMO
  ADD DATAFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_DEMO02.DBF'
  SIZE 10M AUTOEXTEND OFF;

ALTER DATABASE DATAFILE
  'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_DEMO01.DBF'
  AUTOEXTEND OFF;

ALTER DATABASE DATAFILE
  'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_DEMO01.DBF'
  AUTOEXTEND ON NEXT 5M MAXSIZE 100M;

SELECT file_name, bytes/1024/1024 mb, autoextensible
FROM   dba_data_files
WHERE  tablespace_name = 'TBS_TV_DEMO'
ORDER BY file_id;""")
    P(doc, "Hai dòng datafile. File 01 AUTOEXTENSIBLE = YES sau lệnh bật lại. File 02 là NO. Nếu bỏ SMALLFILE, CREATE mặc định BIGFILE và lệnh ADD DATAFILE báo ORA-32771.", first=0.75)

    H(doc, "4.2.2. Đổi tên tablespace và sửa kích thước file", 3)
    code(doc, """ALTER TABLESPACE TBS_TV_DEMO RENAME TO TBS_TV_WORK;
ALTER DATABASE DATAFILE
  'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_DEMO02.DBF'
  RESIZE 15M;
ALTER TABLESPACE TBS_TV_WORK RENAME TO TBS_TV_DEMO;

SELECT tablespace_name, file_name, bytes/1024/1024 mb
FROM   dba_data_files
WHERE  tablespace_name = 'TBS_TV_DEMO';""")
    P(doc, "RENAME chỉ đổi tên logic trong dictionary, không đổi tên file .dbf. RESIZE 15M lớn hơn SIZE 10M ban đầu nên hợp lệ. Thu nhỏ dưới dung lượng đã dùng sẽ báo lỗi, bài không thu nhỏ.", first=0.75)

    H(doc, "4.2.3. Di chuyển datafile", 3)
    P(doc, "Đưa file sang cùng thư mục với tên mới. OFFLINE trước, đổi tên bằng lệnh hệ điều hành, RENAME DATAFILE trong Oracle, rồi ONLINE. Không xóa file cũ trước khi ONLINE thành công.", first=0.75)
    code(doc, """CREATE SMALLFILE TABLESPACE TBS_TV_MOVE
  DATAFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_MOVE01.DBF'
  SIZE 10M AUTOEXTEND OFF;

ALTER TABLESPACE TBS_TV_MOVE OFFLINE NORMAL;
HOST MOVE C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_MOVE01.DBF C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_MOVE_NEW.DBF
ALTER TABLESPACE TBS_TV_MOVE
  RENAME DATAFILE
  'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_MOVE01.DBF'
  TO
  'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_MOVE_NEW.DBF';
ALTER TABLESPACE TBS_TV_MOVE ONLINE;

SELECT file_name, status FROM dba_data_files
WHERE  tablespace_name = 'TBS_TV_MOVE';""")
    P(doc, "FILE_NAME trong dictionary phải trùng file vừa MOVE. Nếu RENAME trỏ sai đường dẫn, ONLINE báo không thấy file. Lúc đó MOVE ngược lại hoặc RENAME đúng đường dẫn thật, chưa DROP TABLESPACE.", first=0.75)

    H(doc, "4.2.4. Mất datafile và phục hồi offline", 3)
    P(doc, "Database ở NOARCHIVELOG nên không dùng RMAN để recover full theo redo. Cách của bài là OFFLINE NORMAL, chép file ra chỗ backup, xóa file, chứng minh ONLINE thất bại, chép file trở lại, ONLINE. OFFLINE NORMAL đòi hỏi checkpoint đã ghi, phù hợp file không có giao dịch dang dở. Không áp dụng các bước này lên datafile của FREEPDB1 đang chứa dữ liệu ứng dụng.", first=0.75)
    code(doc, """CREATE SMALLFILE TABLESPACE TBS_TV_REC
  DATAFILE 'C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.DBF'
  SIZE 10M AUTOEXTEND OFF;

ALTER TABLESPACE TBS_TV_REC OFFLINE NORMAL;
HOST COPY C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.DBF C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.BAK
HOST DEL C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.DBF
ALTER TABLESPACE TBS_TV_REC ONLINE;
""")
    P(doc, "ONLINE khi file đã mất báo ORA-01157 và ORA-01110: không mở được datafile. Tablespace vẫn OFFLINE. Chép bản .BAK về đúng tên cũ rồi ONLINE lại:", first=0.75)
    code(doc, """HOST COPY C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.BAK C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.DBF
ALTER TABLESPACE TBS_TV_REC ONLINE;
SELECT tablespace_name, status FROM dba_tablespaces
WHERE  tablespace_name = 'TBS_TV_REC';""")
    P(doc, "STATUS về ONLINE. Dọn tablespace thí nghiệm, gồm cả file vật lý. TBS_THUVIEN_DATA không nằm trong danh sách DROP.", first=0.75)
    code(doc, """DROP TABLESPACE TBS_TV_REC INCLUDING CONTENTS AND DATAFILES;
DROP TABLESPACE TBS_TV_MOVE INCLUDING CONTENTS AND DATAFILES;
DROP TABLESPACE TBS_TV_DEMO INCLUDING CONTENTS AND DATAFILES;
HOST DEL C:\\APP\\DUCMI\\PRODUCT\\26AI\\ORADATA\\FREE\\FREEPDB1\\TBS_TV_REC01.BAK""")

    H(doc, "4.3. Người dùng, phân quyền, chức danh", 2)
    H(doc, "4.3.1. Profile và role thủ thư", 3)
    P(doc, "Profile giới hạn phiên của tài khoản quầy. Role gom quyền để khỏi GRANT lẻ từng user. Tài khoản TV_THUTHU không được quota trên tablespace dữ liệu, nên không tạo bảng được dù có CREATE SESSION.", first=0.75)
    code(doc, """ALTER SESSION SET CONTAINER = FREEPDB1;

CREATE PROFILE PF_THUVIEN LIMIT
  SESSIONS_PER_USER 3
  FAILED_LOGIN_ATTEMPTS 5
  PASSWORD_LIFE_TIME 180
  IDLE_TIME 30;

CREATE ROLE R_THU_THU;

GRANT CREATE SESSION TO R_THU_THU;
GRANT SELECT, INSERT, UPDATE ON QL_THUVIEN.PHIEU_MUON TO R_THU_THU;
GRANT SELECT, UPDATE ON QL_THUVIEN.BAN_SAO TO R_THU_THU;
GRANT SELECT ON QL_THUVIEN.SACH TO R_THU_THU;
GRANT SELECT ON QL_THUVIEN.DOC_GIA TO R_THU_THU;
GRANT SELECT ON QL_THUVIEN.V_QUA_HAN TO R_THU_THU;

CREATE USER TV_THUTHU IDENTIFIED BY "ThuThu#2026"
  DEFAULT TABLESPACE TBS_THUVIEN_DATA
  TEMPORARY TABLESPACE TBS_THUVIEN_TEMP
  PROFILE PF_THUVIEN
  QUOTA 0 ON TBS_THUVIEN_DATA;

GRANT R_THU_THU TO TV_THUTHU;""")
    P(doc, "QUOTA 0 khác với không khai báo quota: user có default tablespace nhưng không được chiếm dung lượng. SELECT không cần quota. INSERT vào bảng của QL_THUVIEN ghi segment của chủ bảng, nên vẫn chạy khi đã có quyền INSERT trên bảng đó.", first=0.75)

    H(doc, "4.3.2. Kiểm tra quyền và thu hồi UPDATE", 3)
    code(doc, """CONNECT TV_THUTHU/"ThuThu#2026"@localhost:1521/FREEPDB1
SELECT * FROM ql_thuvien.v_qua_han;
UPDATE ql_thuvien.phieu_muon SET tien_phat = 0 WHERE ma_ban_sao = 'BS03';
ROLLBACK;

CREATE TABLE tv_rieng (id NUMBER);
""")
    P(doc, "SELECT view chạy được. UPDATE phiếu chạy được vì role đang có UPDATE. CREATE TABLE báo ORA-01031 (không đủ quyền) hoặc ORA-01950 (hết quota) tùy quyền CREATE TABLE đã cấp chưa. Bài không GRANT CREATE TABLE cho R_THU_THU, nên lỗi là ORA-01031.", first=0.75)
    P(doc, "Thu hồi sửa phiếu. Thủ thư vẫn xem và vẫn INSERT phiếu mới, nhưng không sửa tiền phạt tay. Trigger mới là chỗ ghi TIEN_PHAT.", first=0.75)
    code(doc, """CONNECT / AS SYSDBA
ALTER SESSION SET CONTAINER = FREEPDB1;
REVOKE UPDATE ON QL_THUVIEN.PHIEU_MUON FROM R_THU_THU;

CONNECT TV_THUTHU/"ThuThu#2026"@localhost:1521/FREEPDB1
UPDATE ql_thuvien.phieu_muon SET tien_phat = 0 WHERE ma_ban_sao = 'BS03';
""")
    P(doc, "UPDATE sau REVOKE báo ORA-01031. REVOKE trên role có hiệu lực với mọi user đang giữ role, không phải chỉ với TV_THUTHU. Quyền SELECT trên V_QUA_HAN vẫn còn.", first=0.75)
    code(doc, """SELECT granted_role FROM user_role_privs WHERE granted_role = 'R_THU_THU';
SELECT table_name, privilege
FROM   role_tab_privs
WHERE  role = 'R_THU_THU'
ORDER BY table_name, privilege;""")

    H(doc, "4.4. Import và export schema", 2)
    P(doc, "Data Pump ghi file dưới thư mục admin của instance, vì tài khoản Windows của service OracleServiceFREE đọc ghi được chỗ đó. Directory trỏ vào thư mục hồ sơ người dùng thường gặp ORA-29283. Export bằng chính chủ schema thì file dump không có lệnh CREATE USER. Export bằng user có DATAPUMP_EXP_FULL_DATABASE mới kèm định nghĩa user. Import sau khi DROP USER cần bản export có metadata user, hoặc phải CREATE USER trước.", first=0.75)
    P(doc, "Tạo directory và cấp quyền. Mật khẩu Data Pump không ghi vào báo cáo. Khi chạy, truyền bằng tham số trên dòng lệnh của chính máy thực hành.", first=0.75)
    code(doc, """CONNECT / AS SYSDBA
ALTER SESSION SET CONTAINER = FREEPDB1;

CREATE OR REPLACE DIRECTORY DIR_THUVIEN AS
  'C:\\app\\ducmi\\product\\26ai\\admin\\FREE\\dpdump';
GRANT READ, WRITE ON DIRECTORY DIR_THUVIEN TO SYSTEM;
GRANT READ, WRITE ON DIRECTORY DIR_THUVIEN TO QL_THUVIEN;

SELECT directory_name, directory_path FROM dba_directories
WHERE  directory_name = 'DIR_THUVIEN';""")
    P(doc, "Export schema, chạy trong cmd, không chạy trong SQL*Plus. Loại STATISTICS để khỏi phụ thuộc package thống kê. Job Data Pump có thể dừng ở hàng đợi vài phút rồi vẫn hoàn thành.", first=0.75)
    code(doc, """expdp SYSTEM@localhost:1521/FREEPDB1 ^
  schemas=QL_THUVIEN ^
  directory=DIR_THUVIEN ^
  dumpfile=QL_THUVIEN.DMP ^
  logfile=QL_THUVIEN_EXP.LOG ^
  exclude=STATISTICS""")
    P(doc, "File QL_THUVIEN.DMP xuất hiện trong dpdump. Log ghi exported schema QL_THUVIEN. Vì người export là SYSTEM, dump có metadata user. Không xóa user thật của bài chỉ để thử import. Cách an toàn là import vào schema nháp bằng REMAP_SCHEMA, sau đó đối chiếu số bảng rồi xóa schema nháp.", first=0.75)
    code(doc, """impdp SYSTEM@localhost:1521/FREEPDB1 ^
  schemas=QL_THUVIEN ^
  remap_schema=QL_THUVIEN:QL_THUVIEN_NAP ^
  directory=DIR_THUVIEN ^
  dumpfile=QL_THUVIEN.DMP ^
  logfile=QL_THUVIEN_IMP.LOG

sqlplus / as sysdba
ALTER SESSION SET CONTAINER = FREEPDB1;
SELECT owner, COUNT(*) FROM dba_tables
WHERE  owner IN ('QL_THUVIEN','QL_THUVIEN_NAP')
GROUP BY owner;
DROP USER QL_THUVIEN_NAP CASCADE;""")
    P(doc, "Hai owner cùng số bảng (8) thì bản dump dùng được. DROP USER chỉ nhắm QL_THUVIEN_NAP. Nếu import đè lên chính QL_THUVIEN khi user đã mất, và dump lại do chủ schema tự export, impdp báo ORA-01918 vì không có CREATE USER trong dump. Bài tránh tình huống đó bằng remap và bằng export của SYSTEM.", first=0.75)
    P(doc, "Master table của Data Pump cần quota trên tablespace của user chạy job. Nếu SYSTEM hết quota và báo ORA-01950, cấp quota tạm trên một tablespace rồi thu hồi sau job, không để SYSTEM làm chủ dữ liệu thư viện.", first=0.75)

    H(doc, "KẾT LUẬN", 1)
    P(doc, "Bài xây dựng được cơ sở dữ liệu quản lý thư viện trên Oracle gồm tám bảng đạt 3NF: danh mục thể loại, nhà xuất bản, tác giả, tựa sách, bản sao, độc giả, nhân viên và phiếu mượn. Tựa tách khỏi bản sao nên hai cuốn Chí Phèo là hai mã vạch. Phiếu chỉ trỏ bản sao. Unique index trên biểu thức CASE bảo đảm một bản sao chỉ một phiếu đang mượn, trong khi vẫn giữ nhiều phiếu đã trả.", first=0.75)
    P(doc, "Tablespace TBS_THUVIEN_DATA và user QL_THUVIEN được tạo riêng. Sequence cấp số phiếu. Trigger TRG_PHIEU_MUON tính phạt 2.000 đồng mỗi ngày quá hạn và đồng bộ trạng thái bản sao. Dữ liệu mẫu cho đủ các tình huống của chương 3: Văn học 3 lượt, Lịch sử 1 lượt, Tin học 0 lượt, sáu bản trong đó hai bản đang mượn, độc giả Nguyễn Văn An mượn trên mức trung bình, tựa Nhập môn Oracle chưa ai mượn, và view V_QUA_HAN liệt kê phiếu quá hạn tại ngày 04/12/2026.", first=0.75)
    P(doc, "Phần quản trị giữ instance FREE và PDB ứng dụng ở READ WRITE. Đóng mở, read only và restricted session làm trên PDB G10_LAB. Vòng đời datafile làm trên tablespace rỗng rồi DROP INCLUDING DATAFILES. Vì database NOARCHIVELOG, mất file được xử lý bằng OFFLINE NORMAL, bản sao hệ điều hành và ONLINE, kèm lỗi ORA-01157 khi file chưa được chép lại. Role R_THU_THU gom quyền quầy. Sau REVOKE UPDATE, thủ thư không sửa tiền phạt. Export schema qua directory DIR_THUVIEN trong thư mục dpdump của instance, import kiểm tra bằng schema nháp QL_THUVIEN_NAP rồi xóa schema nháp.", first=0.75)
    P(doc, "Báo cáo dừng ở cơ sở dữ liệu và quản trị. Không xây dựng ứng dụng web, không dùng APEX và không viết chương giao diện.", first=0.75)

    try:
        doc.save(OUT)
        print(OUT)
    except PermissionError:
        alt = OUT.replace(".docx", "_day_du.docx")
        doc.save(alt)
        print(alt)


if __name__ == "__main__":
    build()








