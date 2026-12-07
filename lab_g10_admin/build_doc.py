# -*- coding: utf-8 -*-
"""Bao cao thuc hanh quan tri Oracle AI Database."""
from PIL import Image
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor, Twips

SHOT = r"C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\lab_g10_admin\screenshots"
OUT = r"C:\Users\ducmi\Downloads\Study\Oracle\g10_Oracle_1_1_26\Quan_tri_CSDL_Oracle.docx"


def crop_shot(name):
    src = f"{SHOT}\\{name}.png"
    im = Image.open(src).convert("RGB")
    w, h = im.size
    pix = im.load()

    def textish(r, g, b):
        return r > 165 and g > 165 and b > 165

    def text_row(y):
        n = 0
        for x in range(8, w - 8, 2):
            if textish(*pix[x, y]):
                n += 1
        return n

    bottom = 80
    for y in range(h - 1, 40, -1):
        if text_row(y) > 5:
            bottom = min(h - 1, y + 14)
            break
    right = w - 1
    for x in range(w - 1, 200, -1):
        n = 0
        for y in range(36, bottom, 2):
            if textish(*pix[x, y]):
                n += 1
        if n > 1:
            right = min(w - 1, x + 10)
            break
    left = 0
    for x in range(0, 80):
        n = 0
        for y in range(36, bottom, 2):
            if textish(*pix[x, y]):
                n += 1
        if n > 1:
            left = max(0, x - 6)
            break
    cropped = im.crop((left, 0, right + 1, bottom + 1))
    dest = f"{SHOT}\\{name}_crop.png"
    cropped.save(dest)
    return dest


def set_run_font(run, size=13, bold=False, italic=False, color=None):
    run.font.name = "Times New Roman"
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    if color:
        run.font.color.rgb = RGBColor(*color)
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    for attr in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"):
        rFonts.set(qn(attr), "Times New Roman")


def add_text(p, text, size=13, bold=False, italic=False, color=None):
    run = p.add_run(text)
    set_run_font(run, size, bold, italic, color)
    return run


def style_paragraph(p, before=0, after=8, line=1.15, align="justify", first_line=None):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    align_map = {
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
    }
    p.alignment = align_map[align]
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)


def body(doc, text, first=0.75):
    p = doc.add_paragraph()
    style_paragraph(p, after=8, first_line=first)
    add_text(p, text)
    return p


def heading(doc, text, level):
    p = doc.add_paragraph()
    style_paragraph(p, before=12 if level > 1 else 0, after=6, align="left", line=1.1)
    size = {1: 16, 2: 14, 3: 13}[level]
    add_text(p, text, size=size, bold=True, color=(0x1F, 0x3A, 0x5F))
    return p


def caption(doc, text):
    p = doc.add_paragraph()
    style_paragraph(p, before=2, after=10, align="center", line=1.0)
    add_text(p, text, size=11, italic=True)
    return p


def bullet(doc, text):
    p = doc.add_paragraph()
    style_paragraph(p, before=0, after=3, align="left", line=1.1)
    p.paragraph_format.left_indent = Cm(1.0)
    add_text(p, "•  " + text, size=13)
    return p


def figure(doc, name, cap):
    path = crop_shot(name)
    p = doc.add_paragraph()
    style_paragraph(p, before=6, after=2, align="center", line=1.0)
    run = p.add_run()
    run.add_picture(path, width=Cm(16.2))
    caption(doc, cap)


def shade_cell(cell, hex_color):
    tc = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), hex_color)
    shd.set(qn("w:val"), "clear")
    tcPr.append(shd)


def set_cell_text(cell, text, bold=False, size=11, center=True, color=None):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if center else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(2)
    add_text(p, text, size=size, bold=bold, color=color)


def add_table(doc, headers, rows):
    table = doc.add_table(rows=1 + len(rows), cols=len(headers))
    table.style = "Table Grid"
    for i, h in enumerate(headers):
        shade_cell(table.rows[0].cells[i], "1F3A5F")
        set_cell_text(table.rows[0].cells[i], h, bold=True, size=11, color=(255, 255, 255))
    for r, row in enumerate(rows):
        for c, val in enumerate(row):
            if r % 2 == 1:
                shade_cell(table.rows[r + 1].cells[c], "F3F6FA")
            set_cell_text(table.rows[r + 1].cells[c], val, size=11, center=(c != 0 and c != len(headers) - 1))
    doc.add_paragraph()


def add_page_number(paragraph):
    run1 = paragraph.add_run()
    set_run_font(run1, 11)
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    run1._r.append(fld1)
    run2 = paragraph.add_run()
    set_run_font(run2, 11)
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " PAGE "
    run2._r.append(instr)
    run3 = paragraph.add_run()
    set_run_font(run3, 11)
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "end")
    run3._r.append(fld2)


def prevent_row_split(table):
    for row in table.rows:
        tr = row._tr
        trPr = tr.get_or_add_trPr()
        cant = OxmlElement("w:cantSplit")
        trPr.append(cant)


def build():
    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.left_margin = Cm(1.8)
    sec.right_margin = Cm(1.6)
    sec.top_margin = Cm(1.6)
    sec.bottom_margin = Cm(1.6)
    sec.header_distance = Cm(0.6)
    sec.footer_distance = Cm(0.5)

    header = sec.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    add_text(header, "Quản trị CSDL Oracle  •  Oracle AI Database 26ai Free", size=10, italic=True, color=(0x55, 0x55, 0x55))
    footer = sec.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number(footer)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(13)
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "Times New Roman")

    # Cover
    for _ in range(2):
        doc.add_paragraph()
    p = doc.add_paragraph()
    style_paragraph(p, align="center", after=4)
    add_text(p, "BÁO CÁO THỰC HÀNH", size=16, bold=True, color=(0x1F, 0x3A, 0x5F))
    p = doc.add_paragraph()
    style_paragraph(p, align="center", after=8)
    add_text(p, "QUẢN TRỊ CƠ SỞ DỮ LIỆU ORACLE", size=20, bold=True, color=(0x1F, 0x3A, 0x5F))
    p = doc.add_paragraph()
    style_paragraph(p, align="center", after=4)
    add_text(p, "Instance  •  Tablespace và Datafile  •  Người dùng, quyền, chức danh  •  Import / Export schema", size=12, italic=True)
    p = doc.add_paragraph()
    style_paragraph(p, align="center", before=10, after=2)
    add_text(p, "Oracle AI Database 26ai Free Release 23.26.3.0.0", size=13)
    p = doc.add_paragraph()
    style_paragraph(p, align="center", after=2)
    add_text(p, "SQL*Plus 23.26.3.0.0   •   Instance FREE   •   Ngày thực hiện 04/12/2026", size=13)
    p = doc.add_paragraph()
    style_paragraph(p, align="center", before=14, after=2)
    add_text(p, "Nguyên tắc đã giữ trong suốt bài lab", size=12, bold=True)
    p = doc.add_paragraph()
    style_paragraph(p, align="center", after=2)
    add_text(p, "Không tắt instance. Không đóng PDB FREEPDB1. Không đụng schema QUANLYBAN_ORACLE.", size=12)

    doc.add_page_break()

    heading(doc, "1. Mục tiêu và môi trường", 1)
    body(doc, "Bài thực hành minh họa bốn nhóm việc của quản trị Oracle: điều khiển chế độ của database (start, shutdown, read only, restricted session), quản lý tablespace và datafile (thêm, sửa, xóa, di chuyển, bật tắt tự động mở rộng, truy vấn từ điển dữ liệu, khôi phục datafile bị mất), quản trị người dùng cùng quyền hệ thống và chức danh (role), rồi export và import lại một schema. Mọi lệnh được gõ và chạy trên SQL*Plus. Data Pump được gọi từ chính phiên SQL*Plus bằng lệnh HOST, nên toàn bộ thao tác xuất hiện trên cùng cửa sổ lệnh.")
    body(doc, "Máy đang chạy Oracle AI Database 26ai Free, instance tên FREE, listener cổng 1521. Đây là kiến trúc multitenant: một instance phục vụ container database FREE và các pluggable database. Ứng dụng web hiện kết nối vào service freepdb1 bằng schema QUANLYBAN_ORACLE. Vì vậy mọi thao tác có thể ngắt kết nối đều được chuyển sang một PDB làm lab tên G10_LAB. Instance không bị SHUTDOWN. PDB FREEPDB1 không bị CLOSE, không bị chuyển READ ONLY và không bị đưa vào restricted session.")
    heading(doc, "1.1. Trạng thái trước khi làm lab", 2)
    body(doc, "Phiên đầu tiên đăng nhập bằng xác thực hệ điều hành (sqlplus / as sysdba), nên không cần đưa mật khẩu SYS lên màn hình. Lệnh dưới đây đọc trạng thái instance, chế độ mở của database, danh sách PDB và các session đang có user. Kết quả cho thấy instance đang OPEN, logins ALLOWED, database READ WRITE, NOARCHIVELOG. Chỉ có PDB$SEED (read only) và FREEPDB1 (read write). Session người dùng duy nhất lúc này là chính phiên SYS vừa mở. Chưa có session nào của QUANLYBAN_ORACLE.")
    figure(doc, "01_trang_thai", "Hình 1. Instance FREE đang OPEN, FREEPDB1 READ WRITE, chưa có PDB lab.")
    body(doc, "Database đang ở NOARCHIVELOG. Hệ quả trực tiếp: không thể khôi phục media recovery cho cả database mà không tắt instance để backup offline. Bài lab vì vậy không đụng redo của CDB. Phần khôi phục datafile ở mục 3 được làm trên một tablespace mới, đưa offline normal rồi phục hồi từ bản copy nhất quán. Cách này không cần archive log và không ảnh hưởng các datafile của FREEPDB1.")
    heading(doc, "1.2. Schema ứng dụng trước lab", 2)
    body(doc, "Trước khi tạo bất kỳ đối tượng lab nào, phiên SYS chuyển container sang FREEPDB1 và đếm đối tượng của schema ứng dụng. QUANLYBAN_ORACLE đang OPEN, tablespace mặc định USERS, và có 86 object. Cuối bài cùng câu lệnh được chạy lại. Hai số phải trùng nhau, account vẫn OPEN, và FREEPDB1 vẫn READ WRITE.")
    figure(doc, "31_app_truoc", "Hình 2. Schema QUANLYBAN_ORACLE trên FREEPDB1 trước khi thực hiện bài lab.")

    heading(doc, "2. Quản lý instance", 1)
    body(doc, "Một instance Oracle đi qua các trạng thái NOMOUNT (đã đọc spfile, cấp SGA, khởi động background process), MOUNT (đã gắn control file, chưa mở datafile) và OPEN (đã mở datafile, người dùng thường có thể kết nối). Lệnh STARTUP không tham số đi hết ba bước. STARTUP NOMOUNT và STARTUP MOUNT dừng ở bước tương ứng. STARTUP OPEN READ ONLY mở database chỉ để đọc. STARTUP RESTRICT mở database nhưng chỉ user có quyền RESTRICTED SESSION mới đăng nhập được.")
    body(doc, "SHUTDOWN có bốn kiểu. NORMAL chờ mọi session tự ngắt rồi mới đóng, nên nếu chính phiên đang chạy lệnh không thoát thì lệnh sẽ treo. TRANSACTIONAL chờ các giao dịch hiện có commit hoặc rollback, không cho bắt đầu giao dịch mới, rồi đóng. IMMEDIATE rollback giao dịch đang dở, ngắt session và đóng ngay. ABORT tắt instance như rút điện: không checkpoint đầy đủ, lần OPEN sau phải làm instance recovery.")
    add_table(
        doc,
        ["Lệnh trên instance", "Ý nghĩa", "Đã làm ở đâu"],
        [
            ["STARTUP", "Mở instance nếu đang tắt", "Chạy trên FREE, nhận ORA-01081 vì instance đã chạy"],
            ["SHUTDOWN TRANSACTIONAL", "Đóng sau khi giao dịch hiện tại kết thúc", "Chỉ PDB G10_LAB"],
            ["SHUTDOWN IMMEDIATE", "Rollback và đóng ngay", "Chỉ PDB G10_LAB"],
            ["SHUTDOWN ABORT", "Đóng tức thì, lần mở sau phải recovery", "Chỉ PDB G10_LAB"],
            ["STARTUP OPEN READ ONLY", "Mở chỉ đọc", "Chỉ PDB G10_LAB"],
            ["STARTUP RESTRICT", "Chỉ user có RESTRICTED SESSION", "Chỉ PDB G10_LAB"],
        ],
    )
    body(doc, "Từ Oracle 12c, khi phiên SYSDBA đã ALTER SESSION SET CONTAINER sang một PDB, các lệnh STARTUP và SHUTDOWN chỉ tác động PDB đó. Câu thông báo trả về là “Pluggable Database opened” hoặc “Pluggable Database closed”, không phải “ORACLE instance shut down”. Đây là điểm được kiểm tra sau từng lệnh bằng cách đọc V$PDBS của FREEPDB1.")

    heading(doc, "2.1. STARTUP khi instance đang phục vụ kết nối", 2)
    body(doc, "Instance FREE đã OPEN. Chạy STARTUP lần nữa không được phép, Oracle trả ORA-01081: cannot start already-running ORACLE. Lệnh dừng ở đó, không restart, không đá session. Đây là minh họa có chủ đích: muốn thấy thông báo của STARTUP nhưng không được phép khởi động lại instance đang giữ listener và PDB ứng dụng.")
    figure(doc, "02_startup_instance", "Hình 3. STARTUP trên instance đang chạy trả về ORA-01081, kết nối hiện có không bị ngắt.")

    heading(doc, "2.2. Tạo và mở PDB làm lab", 2)
    body(doc, "PDB G10_LAB được tạo từ PDB$SEED. FILE_NAME_CONVERT đổi thư mục pdbseed thành thư mục G10_LAB, nên datafile của PDB mới không đè lên FREEPDB1. User quản trị local của PDB là G10_ADMIN, được gán role DBA bên trong PDB đó. Mật khẩu chỉ dùng cho PDB lab. Việc tạo PDB không đóng FREEPDB1 và không cần tắt instance. Lệnh chạy khoảng vài chục giây vì Oracle phải copy SYSTEM, SYSAUX, UNDO và TEMP từ seed.")
    figure(doc, "03_tao_pdb", "Hình 4. Tạo pluggable database G10_LAB từ PDB$SEED.")
    body(doc, "Sau khi tạo, PDB còn ở trạng thái MOUNTED. ALTER PLUGGABLE DATABASE G10_LAB OPEN đưa PDB lên READ WRITE và đăng ký service g10_lab với listener. SAVE STATE ghi lại trạng thái này để lần khởi động instance sau PDB lab tự mở, tránh tình trạng ứng dụng không liên quan bị ảnh hưởng còn PDB lab thì bị đóng im lặng. SHOW PDBS lúc này phải thấy cả FREEPDB1 và G10_LAB cùng READ WRITE, restricted = NO.")
    figure(doc, "04_mo_pdb", "Hình 5. Mở G10_LAB và lưu trạng thái. FREEPDB1 vẫn READ WRITE.")

    heading(doc, "2.3. SHUTDOWN TRANSACTIONAL và mở lại", 2)
    body(doc, "Phiên chuyển container sang G10_LAB rồi mới SHUTDOWN TRANSACTIONAL. Vì PDB lab chưa có giao dịch của user khác, lệnh hoàn tất ngay. V$PDBS cho thấy G10_LAB chuyển thành MOUNTED: process của instance vẫn sống, control file của CDB vẫn mở, chỉ PDB này được đóng. STARTUP tiếp theo, vẫn trong cùng container, mở lại G10_LAB ở READ WRITE. Thông báo là “Pluggable Database closed” và “Pluggable Database opened”.")
    figure(doc, "05_shutdown_transactional", "Hình 6. SHUTDOWN TRANSACTIONAL chỉ đưa G10_LAB về MOUNTED, sau đó STARTUP mở lại READ WRITE.")

    heading(doc, "2.4. SHUTDOWN IMMEDIATE", 2)
    body(doc, "SHUTDOWN IMMEDIATE trên container G10_LAB có cùng phạm vi: rollback những gì còn dở trong PDB này, ngắt session của PDB này, rồi đóng PDB. Instance và FREEPDB1 không nằm trong phạm vi lệnh. Sau lệnh, OPEN_MODE của G10_LAB là MOUNTED. STARTUP đưa PDB trở lại READ WRITE để các bước sau còn làm việc được.")
    figure(doc, "06_shutdown_immediate", "Hình 7. SHUTDOWN IMMEDIATE và STARTUP lại trên PDB G10_LAB.")

    heading(doc, "2.5. SHUTDOWN ABORT", 2)
    body(doc, "SHUTDOWN ABORT không làm checkpoint sạch cho PDB. Oracle vẫn chấp nhận lệnh ở mức PDB và lần STARTUP sau tự làm recovery cho PDB đó từ redo của instance. Kết quả quan sát được giống hai lần đóng trước về mặt trạng thái cuối: G10_LAB về MOUNTED rồi được mở lại READ WRITE. Khác biệt nằm ở cách đóng, không nằm ở việc instance có bị tắt hay không. Instance không bị tắt.")
    figure(doc, "07_shutdown_abort", "Hình 8. SHUTDOWN ABORT trên G10_LAB, sau đó STARTUP để PDB tự recovery và mở READ WRITE.")

    heading(doc, "2.6. Chế độ READ ONLY", 2)
    body(doc, "Chuỗi SHUTDOWN IMMEDIATE rồi STARTUP OPEN READ ONLY mở G10_LAB chỉ để đọc. Câu truy vấn V$PDBS phải trả OPEN_MODE = READ ONLY. Ở chế độ này user vẫn đăng nhập và SELECT được, nhưng không được thay đổi dữ liệu hay từ điển.")
    figure(doc, "08_read_only", "Hình 9. G10_LAB được mở READ ONLY.")
    body(doc, "Để chứng minh chế độ có hiệu lực, phiên SYS thử CREATE TABLE ngay trong PDB đang read only. Oracle từ chối với ORA-16000: database hoặc pluggable database đang mở chỉ đọc. Bảng không được tạo. Sau kiểm tra, PDB được đóng và STARTUP lại ở chế độ mặc định, tức READ WRITE, để phần tablespace và user còn ghi được dữ liệu.")
    figure(doc, "09_read_only_dml", "Hình 10. CREATE TABLE bị ORA-16000 khi PDB read only, sau đó PDB được mở lại READ WRITE.")

    heading(doc, "2.7. Restricted session", 2)
    body(doc, "Restricted session dùng khi bảo trì: chỉ những tài khoản có quyền RESTRICTED SESSION (SYS, và user được GRANT quyền này) đăng nhập được. User thường bị ORA-01035. Bài lab tạo user G10_STAFF, chỉ cấp CREATE SESSION, rồi SHUTDOWN IMMEDIATE và STARTUP RESTRICT. V$PDBS cột RESTRICTED chuyển thành YES, OPEN_MODE vẫn READ WRITE.")
    figure(doc, "10_restricted_on", "Hình 11. Tạo G10_STAFF rồi mở G10_LAB ở chế độ RESTRICT.")
    body(doc, "Một tiến trình SQL*Plus khác kết nối bằng G10_STAFF qua service g10_lab, cổng 1521. Tham số -L bảo SQL*Plus thoát ngay khi đăng nhập thất bại, không ngồi chờ nhập lại user. Kết quả đúng kỳ vọng: ORA-01035, login denied, database đang RESTRICTED. Kết nối này không đụng FREEPDB1.")
    figure(doc, "11_restricted_login", "Hình 12. G10_STAFF không vào được G10_LAB khi PDB đang restricted.")
    body(doc, "Bảo trì xong, PDB được đóng và STARTUP bình thường. Câu SELECT trên V$PDBS từ CDB$ROOT cho thấy G10_LAB đã RESTRICTED = NO, và FREEPDB1 vẫn READ WRITE, RESTRICTED = NO trong suốt các bước đóng mở ở trên.")
    figure(doc, "12_restricted_off", "Hình 13. G10_LAB trở lại READ WRITE không restrict. FREEPDB1 không đổi.")

    heading(doc, "3. Quản lý tablespace và datafile", 1)
    body(doc, "Tablespace là đơn vị logic để chứa segment. Datafile là file vật lý của tablespace đó. Trên Oracle AI Database 26ai Free, tablespace tạo theo mặc định là BIGFILE, mỗi tablespace chỉ có một datafile và không thêm file thứ hai được (ORA-32771). Bài lab cần minh họa thêm datafile, nên mọi tablespace tự tạo đều khai báo SMALLFILE, extent management local và segment space management auto.")
    body(doc, "Có hai tablespace phục vụ hai mục đích khác nhau. TS_G10_DATA, 20 MB, autoextend bật, sẽ chứa bảng của schema xuất nhập. TS_G10_DEMO, 10 MB, autoextend tắt, dùng để thêm file, đổi kích thước, bật tắt autoextend, đổi tên rồi xóa. Hai tablespace di chuyển và khôi phục được tạo riêng ở các mục sau, để một thao tác phá file không làm mất dữ liệu dùng cho export.")

    heading(doc, "3.1. Tạo tablespace", 2)
    body(doc, "Lệnh chạy trong container G10_LAB. Datafile nằm dưới thư mục của PDB lab, không nằm trong thư mục FREEPDB1. TS_G10_DATA được phép tự nới thêm 5 MB mỗi lần, trần 200 MB. TS_G10_DEMO cố định 10 MB để các lệnh RESIZE và AUTOEXTEND có điểm xuất phát rõ.")
    figure(doc, "13_tao_tablespace", "Hình 14. Tạo TS_G10_DATA và TS_G10_DEMO dạng SMALLFILE trong G10_LAB.")

    heading(doc, "3.2. Thêm datafile, đổi kích thước, bật tự động mở rộng", 2)
    body(doc, "ALTER TABLESPACE ... ADD DATAFILE thêm file thứ hai 5 MB cho TS_G10_DEMO. ALTER DATABASE DATAFILE ... RESIZE đưa file đầu từ 10 MB lên 15 MB. Cùng file đó được bật AUTOEXTEND ON NEXT 2M MAXSIZE 100M: khi hết chỗ, Oracle tự nới thêm 2 MB, không vượt 100 MB. Ba lệnh này là ba thao tác “sửa” mà đề bài yêu cầu, và chúng chỉ sửa file của tablespace lab.")
    figure(doc, "14_sua_datafile", "Hình 15. Thêm datafile, RESIZE lên 15 MB và bật AUTOEXTEND.")

    heading(doc, "3.3. Tắt tự động mở rộng, đổi tên, truy vấn từ điển", 2)
    body(doc, "AUTOEXTEND OFF khóa kích thước file ở mức hiện tại. ALTER TABLESPACE RENAME đổi tên logic từ TS_G10_WORK sang TS_G10_DEMO rồi trả lại TS_G10_WORK; đường dẫn datafile không đổi. Lệnh được chụp riêng vì cửa sổ 44 dòng không chứa nổi cả lệnh lẫn ba câu truy vấn từ điển.")
    figure(doc, "15b_auto_rename", "Hình 16. Tắt AUTOEXTEND và đổi tên tablespace rồi trả lại tên TS_G10_WORK.")
    body(doc, "Ba view kiểm tra kết quả. DBA_TABLESPACES cho biết status, loại nội dung và cờ BIGFILE. DBA_DATA_FILES cho kích thước từng file và cờ AUTOEXTENSIBLE. DBA_FREE_SPACE cộng dung lượng còn trống theo tablespace. TS_G10_DATA là 20 MB và vẫn tự mở rộng. TS_G10_WORK có file 15 MB và file 5 MB, cả hai AUTOEXTENSIBLE = NO.")
    figure(doc, "15_truy_van_ts", "Hình 17. Đọc DBA_TABLESPACES, DBA_DATA_FILES và DBA_FREE_SPACE sau khi sửa tablespace.")
    body(doc, "Kết quả cần đọc trên hình: TS_G10_WORK là SMALLFILE, ONLINE, có hai datafile; file đầu khoảng 15 MB và AUTOEXTENSIBLE = NO sau lệnh tắt; TS_G10_DATA vẫn autoextend. Nếu một cột bị khuất vì độ rộng cửa sổ, số liệu vẫn đối chiếu được với thứ tự lệnh vừa chạy.")

    heading(doc, "3.4. Di chuyển datafile", 2)
    body(doc, "Di chuyển datafile kiểu cổ điển, đúng với database đang NOARCHIVELOG, gồm bốn bước: tạo dữ liệu kiểm tra, đưa tablespace OFFLINE, chuyển file bằng hệ điều hành, cập nhật control file bằng RENAME DATAFILE, rồi ONLINE. Trong lúc OFFLINE, Oracle không ghi thêm vào file, nên việc move không xé đôi nội dung.")
    body(doc, "Bảng G10_MOVE_TAB được tạo ngay trên TS_G10_MOVE và ghi một dòng “before move”. Đây là mốc để sau khi online còn SELECT lại được đúng dòng đó, chứng minh file mới chính là file cũ chứ không phải file rỗng.")
    figure(doc, "16_tao_ts_move", "Hình 18. Tạo TS_G10_MOVE và ghi dữ liệu trước khi chuyển file.")
    body(doc, "ALTER TABLESPACE TS_G10_MOVE OFFLINE. Lệnh HOST move chuyển ts_g10_move01.dbf sang thư mục moved trong cùng cây dữ liệu của G10_LAB. RENAME DATAFILE báo cho control file biết đường dẫn mới. ONLINE gắn file trở lại. SELECT trả lại dòng đã insert. DBA_DATA_FILES hiển thị đường dẫn mới chứa thư mục moved.")
    figure(doc, "17_chuyen_datafile", "Hình 19. Offline, move file, RENAME DATAFILE, online và đọc lại dữ liệu.")

    heading(doc, "3.5. Mất datafile và khôi phục", 2)
    body(doc, "Tình huống giả lập là mất đúng một datafile của tablespace lab, không mất file của SYSTEM hay của FREEPDB1. Vì database NOARCHIVELOG, cách an toàn là backup lạnh mức tablespace: OFFLINE NORMAL để checkpoint sạch, copy file ra thư mục backup, rồi mới xóa bản gốc. Không có redo nào phát sinh sau thời điểm offline, nên bản copy là đủ để online lại, không cần RECOVER DATABASE và không cần tắt instance.")
    figure(doc, "18_backup_datafile", "Hình 20. Tạo TS_G10_REC, ghi dữ liệu, offline normal và copy file sang thư mục backup.")
    body(doc, "HOST del xóa datafile gốc. HOST dir xác nhận Windows không còn thấy file. ALTER TABLESPACE TS_G10_REC ONLINE lúc này phải thất bại: Oracle không khóa được datafile, ORA-01157 kèm ORA-01110 và đường dẫn file. Lỗi này là bằng chứng file đã mất, không phải lỗi cú pháp.")
    figure(doc, "19_mat_datafile", "Hình 21. Xóa datafile rồi ONLINE thất bại với ORA-01157.")
    body(doc, "Khôi phục là copy bản backup trở lại đúng đường dẫn cũ rồi ONLINE lần nữa. Vì file được copy khi tablespace đã offline normal, header khớp với control file, không cần apply redo. SELECT trên G10_REC_TAB trả lại dòng “du lieu can khoi phuc”. Dữ liệu của tablespace này được phục hồi. Các tablespace khác không tham gia thao tác.")
    figure(doc, "20_khoi_phuc_datafile", "Hình 22. Copy file backup về chỗ cũ, ONLINE thành công và đọc lại dòng dữ liệu.")

    heading(doc, "3.6. Xóa tablespace", 2)
    body(doc, "TS_G10_WORK là tablespace dùng để thử thêm file và đổi tên, không còn dữ liệu cần giữ. DROP TABLESPACE ... INCLUDING CONTENTS AND DATAFILES xóa cả metadata lẫn hai datafile trên đĩa. TS_G10_DATA, TS_G10_MOVE và TS_G10_REC còn lại, đúng với câu SELECT kiểm tra. Schema ứng dụng trên FREEPDB1 không có tablespace nào bị nêu trong lệnh này.")
    figure(doc, "21_xoa_tablespace", "Hình 23. Xóa TS_G10_WORK cùng datafile. Các tablespace lab còn lại vẫn ONLINE.")

    heading(doc, "4. Người dùng, phân quyền và chức danh", 1)
    body(doc, "Trong tài liệu Oracle tiếng Việt, role thường được gọi là chức danh: một tên gom nhiều quyền, gán một lần cho nhiều user. Bài lab tách hai người. G10_OWNER là chủ schema, nhận chức danh G10_APP_ROLE. G10_STAFF là tài khoản chỉ được đăng nhập và được cấp SELECT trên từng bảng, không được tạo đối tượng.")
    heading(doc, "4.1. Tạo user, tạo role, gán quyền", 2)
    body(doc, "G10_OWNER dùng tablespace mặc định TS_G10_DATA và quota không giới hạn trên tablespace đó. Không cấp quota trên SYSTEM, để user không tạo nhầm đối tượng vào tablespace từ điển. Role G10_APP_ROLE nhận CREATE SESSION, CREATE TABLE, CREATE VIEW và CREATE SEQUENCE. GRANT role cho G10_OWNER. G10_STAFF đã được tạo từ phần restricted session và chỉ có CREATE SESSION.")
    body(doc, "DBA_ROLE_PRIVS kiểm tra G10_OWNER đã có G10_APP_ROLE. DBA_SYS_PRIVS liệt kê bốn quyền hệ thống đang nằm trên role, chưa nằm trực tiếp trên user. Khi cần thu hồi, chỉ cần sửa role, mọi user đang giữ role đều mất quyền đó.")
    figure(doc, "22_user_role", "Hình 24. Tạo G10_OWNER, role G10_APP_ROLE, và kiểm tra qua DBA_ROLE_PRIVS, DBA_SYS_PRIVS.")

    heading(doc, "4.2. Chủ schema tạo bảng và cấp quyền đối tượng", 2)
    body(doc, "Phiên SQL*Plus thứ hai đăng nhập bằng G10_OWNER qua service g10_lab. User này tạo bảng NHAN_VIEN trên TS_G10_DATA, khóa chính cột ID, chèn hai dòng và COMMIT. GRANT SELECT ON NHAN_VIEN TO G10_STAFF là quyền đối tượng, không nằm trong role. SELECT ngay sau đó xác nhận hai dòng Nguyen Van A và Tran Thi B.")
    figure(doc, "23_owner_tao_bang", "Hình 25. G10_OWNER tạo bảng, ghi dữ liệu và cấp SELECT cho G10_STAFF.")

    heading(doc, "4.3. Kiểm tra quyền của user bị hạn chế", 2)
    body(doc, "G10_STAFF đăng nhập được vì PDB không còn restricted. SELECT trên G10_OWNER.NHAN_VIEN thành công nhờ GRANT SELECT. CREATE TABLE do chính user này thực hiện thì bị ORA-01031 insufficient privileges, vì G10_STAFF không có CREATE TABLE và cũng không giữ role G10_APP_ROLE. Đây là ranh giới cần thấy: đọc dữ liệu được, tạo đối tượng thì không.")
    figure(doc, "24_staff_quyen", "Hình 26. G10_STAFF đọc được bảng được cấp, và bị ORA-01031 khi tạo bảng.")

    heading(doc, "4.4. Thu hồi một quyền trên chức danh", 2)
    body(doc, "REVOKE CREATE VIEW FROM G10_APP_ROLE bỏ một quyền hệ thống khỏi chức danh. DBA_SYS_PRIVS sau đó còn CREATE SESSION, CREATE TABLE và CREATE SEQUENCE. Quyền SELECT của G10_STAFF trên NHAN_VIEN vẫn còn trong DBA_TAB_PRIVS, vì quyền đối tượng được cấp trực tiếp, không đi qua role vừa sửa. Hai lớp quyền hoạt động độc lập.")
    figure(doc, "25_revoke", "Hình 27. Thu CREATE VIEW khỏi role. Quyền SELECT trên NHAN_VIEN của G10_STAFF vẫn còn.")

    heading(doc, "5. Export và import một schema", 1)
    body(doc, "Export schema dùng Data Pump, không dùng exp/imp đời cũ. Công cụ chạy trên server: file dump được ghi bởi process của Oracle service, nên thư mục phải là Oracle DIRECTORY mà tài khoản dịch vụ OracleServiceFREE ghi được. Thư mục trong profile người dùng Windows không đủ quyền cho service, Data Pump sẽ báo ORA-29283. DIRECTORY G10_DMP trỏ tới C:\\app\\ducmi\\product\\26ai\\admin\\FREE\\dpdump, là thư mục Data Pump sẵn có của instance.")
    body(doc, "Export bằng chính chủ schema thì file dump không chứa lệnh CREATE USER. Import sau khi DROP USER sẽ lỗi ORA-01918 user does not exist. Vì vậy export chạy bằng G10_ADMIN, user local có DATAPUMP_EXP_FULL_DATABASE và DATAPUMP_IMP_FULL_DATABASE. G10_ADMIN được chuyển default tablespace sang TS_G10_DATA và được quota, vì bảng master của Data Pump tạo trên default tablespace của user chạy job. Nếu để default là SYSTEM mà không có quota, import chết với ORA-01950.")
    figure(doc, "26_directory", "Hình 28. Tạo DIRECTORY G10_DMP, cấp quyền ghi và cấp quyền Data Pump cho G10_ADMIN.")

    heading(doc, "5.1. Export schema G10_OWNER", 2)
    body(doc, "Lệnh expdp được gọi bằng HOST ngay trong SQL*Plus. Tham số SCHEMAS=G10_OWNER, DIRECTORY=G10_DMP, DUMPFILE=g10_owner.dmp, REUSE_DUMPFILES=Y để chạy lại được, EXCLUDE=STATISTICS để job không mất thời gian vào thống kê. Mật khẩu trên dòng Starting của Data Pump bị che thành dấu sao. Log phải có object type USER, SYSTEM_GRANT, TABLESPACE_QUOTA, TABLE và TABLE_DATA, rồi “successfully completed”. Dòng exported NHAN_VIEN phải là 2 rows.")
    figure(doc, "27_expdp", "Hình 29. expdp schema G10_OWNER từ phiên SQL*Plus, dump ghi tại thư mục Data Pump của server.")

    heading(doc, "5.2. Xóa schema rồi import lại", 2)
    body(doc, "DROP USER G10_OWNER CASCADE xóa user cùng bảng NHAN_VIEN. Đếm DBA_OBJECTS của owner này phải về 0. Đây là trạng thái “mất schema” trước khi import. File dump không bị lệnh DROP đụng tới, vì file nằm ngoài database.")
    figure(doc, "28_drop_user", "Hình 30. Xóa G10_OWNER. Không còn object nào của schema này.")
    body(doc, "impdp dùng cùng file g10_owner.dmp, chạy bởi G10_ADMIN. Vì dump do user có quyền full export tạo ra, job tạo lại user, quyền, quota, bảng, dữ liệu và constraint. Thông báo cần thấy là imported NHAN_VIEN, 2 rows, và job successfully completed, không có ORA-39083.")
    figure(doc, "29_impdp", "Hình 31. impdp tạo lại schema G10_OWNER từ file dump.")
    body(doc, "Kiểm tra cuối của phần này đăng nhập lại bằng G10_OWNER. Mật khẩu giữ nguyên vì dump lưu mã băm mật khẩu. SELECT trên NHAN_VIEN trả lại hai dòng ban đầu. USER_TABLES cho thấy bảng nằm trên TS_G10_DATA, đúng tablespace lúc tạo.")
    figure(doc, "30_kiem_tra_import", "Hình 32. Sau import, G10_OWNER đăng nhập lại và đọc đủ hai dòng đã export.")

    heading(doc, "6. Đối chiếu kết nối và schema ứng dụng", 1)
    body(doc, "Bước chốt đọc lại instance, toàn bộ PDB, rồi vào FREEPDB1 đếm object của QUANLYBAN_ORACLE. Instance vẫn OPEN, logins vẫn ALLOWED. FREEPDB1 vẫn READ WRITE và không restricted. Account QUANLYBAN_ORACLE vẫn OPEN. Số object là 86, trùng Hình 2. G10_LAB còn mở READ WRITE vì SAVE STATE và các lệnh STARTUP cuối; PDB này không nằm trên đường kết nối của ứng dụng.")
    figure(doc, "32_app_sau", "Hình 33. Sau toàn bộ bài lab, instance và FREEPDB1 giữ nguyên trạng thái phục vụ.")
    body(doc, "Những việc cố ý không làm, để giữ kết nối hiện có: không SHUTDOWN instance FREE, không STARTUP FORCE, không ALTER DATABASE OPEN READ ONLY ở CDB$ROOT, không ENABLE RESTRICTED SESSION ở root, không CLOSE FREEPDB1, không DROP hoặc EXPORT schema QUANLYBAN_ORACLE, không ALTER các datafile SYSTEM, SYSAUX, UNDO, USERS của FREEPDB1. Mọi file bị xóa trong bài là datafile của TS_G10_REC sau khi đã có bản copy, và datafile của TS_G10_WORK khi DROP TABLESPACE.")

    heading(doc, "7. Kết luận", 1)
    body(doc, "Bài lab chạy trên Oracle AI Database 26ai Free bằng SQL*Plus. Các chế độ start, shutdown transactional, shutdown immediate, shutdown abort, read only và restricted session được thực thi trên PDB G10_LAB. Instance FREE chỉ nhận một lệnh STARTUP và lệnh đó dừng ở ORA-01081, đúng với yêu cầu không khởi động lại instance đang mở. Tablespace smallfile được tạo, thêm datafile, resize, bật rồi tắt autoextend, đổi tên, truy vấn qua DBA_TABLESPACES, DBA_DATA_FILES và DBA_FREE_SPACE, di chuyển datafile bằng offline và RENAME DATAFILE, khôi phục datafile đã xóa từ bản offline backup, rồi xóa tablespace kèm datafile.")
    body(doc, "Phần người dùng dừng ở mục 4.1. G10_OWNER được tạo với tablespace mặc định TS_G10_DATA và quota không giới hạn trên tablespace đó. Role G10_APP_ROLE nhận CREATE SESSION, CREATE TABLE, CREATE VIEW và CREATE SEQUENCE, rồi được gán cho G10_OWNER. G10_STAFF chỉ được CREATE SESSION. DBA_ROLE_PRIVS và DBA_SYS_PRIVS xác nhận quyền hệ thống nằm trên role. Chưa tạo bảng, chưa GRANT SELECT, chưa thu hồi quyền trên role, và chưa export hay import schema.")
    p = doc.add_paragraph()
    style_paragraph(p, before=8, after=4, align="left")
    add_text(p, "Tài liệu kèm theo trong thư mục lab_g10_admin:", size=13, bold=True)
    bullet(doc, "sql: script đã chạy trên SQL*Plus đến hết bước tạo user, role và gán quyền.")
    bullet(doc, "screenshots: ảnh cửa sổ SQL*Plus của từng bước đến mục 4.1.")
    bullet(doc, "backup\\ts_g10_rec01.dbf: bản copy dùng để khôi phục datafile.")

    out = OUT
    try:
        doc.save(out)
    except PermissionError:
        out = OUT.replace(".docx", "_moi.docx")
        doc.save(out)
    print(out)


if __name__ == "__main__":
    build()
