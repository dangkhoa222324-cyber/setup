import os
import docx
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BASE_DIR = r"C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat"
FIG_DIR = os.path.join(BASE_DIR, "figures")
OUT_PATH = os.path.join(BASE_DIR, "Chuyen_de_CVS_trong_cat_tui_mat_CK1_Ngoai_Gan_Mat.docx")

NAVY = RGBColor(15, 41, 66)       # #0F2942
TEAL = RGBColor(13, 148, 136)     # #0D9488
DARK = RGBColor(30, 41, 59)       # #1E293B
MUTED = RGBColor(100, 116, 139)   # #64748B
RED = RGBColor(185, 28, 28)       # #B91C1C
AMBER = RGBColor(180, 83, 9)      # #B45309
WHITE = RGBColor(255, 255, 255)

FONT_NAME = "Times New Roman"


def set_cell_shading(cell, fill_hex):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in [("top", top), ("bottom", bottom), ("left", left), ("right", right)]:
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, border_color="CBD5E1"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="6" w:space="0" w:color="{border_color}"/>'
        f'<w:bottom w:val="single" w:sz="8" w:space="0" w:color="0F2942"/>'
        f'<w:insideH w:val="single" w:sz="4" w:space="0" w:color="{border_color}"/>'
        f'<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_numpages_to_run(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls("w"))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> NUMPAGES </w:instrText>' % nsdecls("w"))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls("w"))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls("w"))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def style_run(run, size=13, bold=False, italic=False, color=DARK):
    run.font.name = FONT_NAME
    run._element.rPr.rFonts.set(qn("w:eastAsia"), FONT_NAME)
    run.font.size = Pt(size)
    run.bold = bold
    run.italic = italic
    run.font.color.rgb = color


def add_para(doc, text="", size=13, bold=False, italic=False, color=DARK,
             align=WD_ALIGN_PARAGRAPH.JUSTIFY, space_before=0, space_after=6, line_spacing=1.25):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = line_spacing
    if text:
        r = p.add_run(text)
        style_run(r, size=size, bold=bold, italic=italic, color=color)
    return p


def add_bullet(doc, lead_bold, text, size=12.5):
    p = doc.add_paragraph(style="List Bullet")
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.2
    if lead_bold:
        r1 = p.add_run(lead_bold)
        style_run(r1, size=size, bold=True, color=NAVY)
    r2 = p.add_run(text)
    style_run(r2, size=size, bold=False, color=DARK)
    return p


def add_h1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(16)
    p.paragraph_format.space_after = Pt(6)
    p.paragraph_format.keep_with_next = True
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="12" w:space="4" w:color="0D9488"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    style_run(r, size=15.5, bold=True, color=NAVY)
    return p


def add_h2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(11)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    style_run(r, size=13.5, bold=True, color=TEAL)
    return p


def add_callout(doc, title, body_lines, fill_hex="F0FDFA", border_hex="0D9488", title_color=NAVY):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Inches(6.5)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=140, bottom=140, left=200, right=180)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="E2E8F0"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    r_title = p.add_run(title)
    style_run(r_title, size=12.5, bold=True, color=title_color)
    for idx, line in enumerate(body_lines):
        p2 = cell.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p2.paragraph_format.space_before = Pt(1)
        p2.paragraph_format.space_after = Pt(2 if idx < len(body_lines) - 1 else 0)
        p2.paragraph_format.line_spacing = 1.2
        r = p2.add_run(line)
        style_run(r, size=12, color=DARK)
    add_para(doc, "", space_before=0, space_after=4)


def add_styled_table(doc, headers, rows, col_widths_cm):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header
    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(parse_xml(f'<w:tblHeader {nsdecls("w")}/>'))
    for j, h_text in enumerate(headers):
        cell = hdr_row.cells[j]
        cell.width = Cm(col_widths_cm[j])
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "0F2942")
        set_cell_margins(cell, top=110, bottom=110, left=120, right=120)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h_text)
        style_run(r, size=11.5, bold=True, color=WHITE)

    # Body rows
    for i, row_data in enumerate(rows):
        row = tbl.rows[i + 1]
        trPr = row._tr.get_or_add_trPr()
        trPr.append(parse_xml(f'<w:cantSplit {nsdecls("w")}/>'))
        bg = "F8FAFC" if i % 2 == 1 else "FFFFFF"
        for j, val in enumerate(row_data):
            cell = row.cells[j]
            cell.width = Cm(col_widths_cm[j])
            cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=90, bottom=90, left=120, right=120)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.15
            r = p.add_run(val)
            style_run(r, size=11.5, bold=(j == 0), color=NAVY if j == 0 else DARK)

    add_para(doc, "", space_before=0, space_after=4)


def add_figure(doc, filename, caption, width_in=6.3):
    path = os.path.join(FIG_DIR, filename)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(path, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(8)
    r = p_cap.add_run(caption)
    style_run(r, size=11, italic=True, color=MUTED)


def build_doc():
    doc = Document()

    # Page setup: A4
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.0)
    sec.bottom_margin = Cm(2.0)
    sec.left_margin = Cm(2.4)
    sec.right_margin = Cm(2.0)
    sec.different_first_page_header_footer = True

    # Running Header & Footer (from page 2)
    hdr = sec.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_hdr = hdr.add_run("CHUYÊN ĐỀ CK1 NGOẠI GAN MẬT TỤY  |  CRITICAL VIEW OF SAFETY (CVS) TRONG CẮT TÚI MẬT")
    style_run(r_hdr, size=9.5, italic=True, color=MUTED)

    ftr = sec.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_f1 = ftr.add_run("Trang ")
    style_run(r_f1, size=9.5, color=MUTED)
    r_pg = ftr.add_run()
    style_run(r_pg, size=9.5, bold=True, color=NAVY)
    add_page_number_to_run(r_pg)
    r_f2 = ftr.add_run(" / ")
    style_run(r_f2, size=9.5, color=MUTED)
    r_np = ftr.add_run()
    style_run(r_np, size=9.5, color=MUTED)
    add_numpages_to_run(r_np)

    # ==================== COVER PAGE ====================
    add_para(doc, "CHƯƠNG TRÌNH ĐÀO TẠO BÁC SĨ CHUYÊN KHOA CẤP I", size=14, bold=True,
             color=TEAL, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=18, space_after=4)
    add_para(doc, "CHUYÊN NGÀNH: NGOẠI GAN MẬT TỤY", size=15, bold=True,
             color=NAVY, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=0, space_after=36)

    # Cover Box
    cov_tbl = doc.add_table(rows=1, cols=1)
    cov_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = cov_tbl.cell(0, 0)
    c.width = Inches(6.4)
    set_cell_shading(c, "0F2942")
    set_cell_margins(c, top=320, bottom=320, left=260, right=260)
    p_cov1 = c.paragraphs[0]
    p_cov1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov1.paragraph_format.space_after = Pt(8)
    r = p_cov1.add_run("CHUYÊN ĐỀ HỌC THUẬT")
    style_run(r, size=13, bold=True, color=RGBColor(94, 234, 212))

    p_cov2 = c.add_paragraph()
    p_cov2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov2.paragraph_format.space_after = Pt(10)
    r2 = p_cov2.add_run("PHẪU TRƯỜNG AN TOÀN\n(CRITICAL VIEW OF SAFETY – CVS)\nTRONG PHẪU THUẬT CẮT TÚI MẬT NỘI SOI")
    style_run(r2, size=20, bold=True, color=WHITE)

    p_cov3 = c.add_paragraph()
    p_cov3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cov3.paragraph_format.space_after = Pt(0)
    r3 = p_cov3.add_run("Cơ sở giải phẫu – Tiêu chuẩn Strasberg – Định hướng B-SAFE – Chứng cứ PubMed & Hướng dẫn TG18 / SAGES")
    style_run(r3, size=11.5, italic=True, color=RGBColor(226, 232, 240))

    add_para(doc, "", space_after=28)

    add_callout(
        doc,
        "MỤC TIÊU HỌC TẬP CHUYÊN KHOA I NGOẠI GAN MẬT",
        [
            "1. Trình bày được dịch tễ học, cơ chế tâm lý thị giác gây tổn thương đường mật (BDI) và bảng phân loại Strasberg (1995).",
            "2. Phân biệt rạch ròi Tam giác Calot kinh điển, Tam giác Gan–Túi mật, Tấm túi mật và áp dụng các mốc B-SAFE / đường R4U.",
            "3. Thực hành và thẩm định đúng 3 tiêu chuẩn bắt buộc của Critical View of Safety (CVS), thang điểm Doublet (Sanford–Strasberg) và quy tắc Time-out.",
            "4. Vận dụng các chiến lược cứu nguy (Bail-out) theo Tokyo Guidelines 2018 (TG18) và SAGES 2020 khi không thể đạt được CVS."
        ],
        fill_hex="F0FDFA", border_hex="0D9488"
    )

    add_para(doc, "Nguồn tổng hợp: Blumgart's Surgery of the Liver, Biliary Tract and Pancreas; Sabiston Textbook of Surgery; "
                  "Giáo trình Ngoại Gan Mật Tụy (Sau đại học); Hướng dẫn SAGES Safe Cholecystectomy, Tokyo Guidelines 2018 và PubMed.",
             size=11, italic=True, color=MUTED, align=WD_ALIGN_PARAGRAPH.CENTER, space_before=24, space_after=0)

    doc.add_page_break()

    # ==================== SECTION 1 ====================
    add_h1(doc, "1. ĐẶT VẤN ĐỀ & DỊCH TỄ HỌC TỔN THƯƠNG ĐƯỜNG MẬT (BDI)")
    add_para(
        doc,
        "Phẫu thuật cắt túi mật nội soi (Laparoscopic Cholecystectomy – LC) là một trong những phẫu thuật tiêu hóa phổ biến nhất trên toàn cầu và là tiêu chuẩn vàng trong điều trị sỏi túi mật có triệu chứng cũng như viêm túi mật cấp. Tuy nhiên, khi chuyển từ mổ mở sang phẫu thuật nội soi vào đầu thập niên 1990, tỷ lệ tổn thương đường mật do thầy thuốc (Iatrogenic Bile Duct Injury – BDI) đã gia tăng đáng kể so với kỷ nguyên mổ mở (tăng từ khoảng 0,1–0,2% lên 0,3–1,8%, trong đó tỷ lệ BDI nặng vào khoảng 0,3–0,5%)."
    )
    add_para(
        doc,
        "Đối với bác sĩ Chuyên khoa I Ngoại Gan Mật, BDI không chỉ là một tai biến kỹ thuật đơn thuần mà là biến chứng thảm khốc: làm tăng tỷ lệ tử vong chu phẫu, đòi hỏi phẫu thuật tái tạo đường mật phức tạp (như nối mật–ruột kiểu Roux-en-Y), nguy cơ hẹp miệng nối tái phát, xơ gan mật thứ phát, suy giảm chất lượng sống kéo dài và phát sinh tranh chấp pháp lý y khoa."
    )

    add_h2(doc, "1.1. Cơ chế tâm lý thị giác (Visual Perceptual Illusion) và Sai lầm của Kỹ thuật Phễu")
    add_para(
        doc,
        "Trong công trình kinh điển năm 1995 (J Am Coll Surg, PMID: 8000648), GS. Steven M. Strasberg đã phân tích nguyên nhân gốc rễ của tổn thương đường mật kinh điển (classic injury). Sai lầm phổ biến nhất không xuất phát từ sự cẩu thả mà từ một ảo giác nhận thức thị giác (visual perceptual illusion):"
    )
    add_bullet(doc, "Hạn chế của Kỹ thuật Phễu (Infundibular Technique): ",
               "Phẫu thuật viên chỉ bóc tách ngay tại cổ túi mật cho đến khi thấy một cấu trúc dạng ống loe ra như hình phễu nối vào túi mật và ngộ nhận đó là ống túi mật.")
    add_bullet(doc, "Cơ chế nhầm lẫn kinh điển: ",
               "Khi túi mật viêm xơ dính (ống túi mật ngắn hoặc bị kéo sát vào ống mật chủ) hoặc khi lực kéo phễu túi mật hướng lên trên/vào trong không đúng trục, ống mật chủ (CBD) bị kéo thẳng hàng với cổ túi mật. Phẫu thuật viên nhìn thấy ảo giác 'hình phễu' và kẹp cắt nhầm ống mật chủ, sau đó tiếp tục bóc lên trên lại cắt đứt tiếp ống gan chung/ngã ba đường mật.")
    add_bullet(doc, "Tổn thương ống gan phân thùy phải lạc chỗ: ",
               "Khi không bộc lộ sạch toàn bộ tam giác gan–túi mật và mặt dưới tấm túi mật, ống gan phân thùy sau phải đổ thấp vào ống túi mật hoặc cổ túi mật rất dễ bị nhầm là ống túi mật để kẹp cắt.")

    add_h2(doc, "1.2. Phân loại Tổn thương Đường mật theo Strasberg (1995)")
    add_para(
        doc,
        "Phân loại Strasberg mở rộng từ phân loại Bismuth nhằm bao quát cả các tổn thương rò mật nhỏ (Type A) và tổn thương các nhánh đường mật lạc chỗ (Type B, C) vốn đặc trưng cho kỷ nguyên nội soi:"
    )

    add_styled_table(
        doc,
        ["Phân loại", "Đặc điểm giải phẫu bệnh học", "Hướng xử trí chuẩn CK1 Ngoại Gan Mật"],
        [
            ["Type A", "Rò mật từ mỏm ống túi mật hoặc các ống mật nhỏ giường gan (ống Luschka). Đường mật chính còn nguyên vẹn liên tục.", "Nội soi mật tụy ngược dòng (ERCP) cắt cơ vòng Oddi + đặt stent đường mật giảm áp; dẫn lưu ổ tụ dịch mật (biloma) qua da nếu có."],
            ["Type B", "Tắc (kẹp clip hoặc thắt nhầm) một phần cây đường mật, hầu như luôn là ống gan phân thùy phải lạc chỗ.", "Theo dõi nếu teo thùy gan không triệu chứng; nếu viêm đường mật tái diễn hoặc ứ mật khu trú: can thiệp qua da (PTC nong/đặt stent) hoặc nối mật ruột / cắt phân thùy gan."],
            ["Type C", "Cắt đứt nhưng không thắt (gây rò mật) ống gan phân thùy phải lạc chỗ, mất liên thông với đường mật chính.", "Dẫn lưu dịch mật kiểm soát nhiễm trùng, chụp đường mật qua da (PTC) xác định giải phẫu; nối mật ruột nhánh lạc chỗ hoặc nút mạch chọn lọc/can thiệp chuyên sâu."],
            ["Type D", "Tổn thương thành bên đường mật chính (ống gan chung hoặc OMC) không mất liên tục chu vi (< 50% chu vi).", "Nếu phát hiện trong mổ và mép lành: khâu phục hồi trực tiếp (chỉ tan nhỏ) trên ống dẫn lưu Kehr (T-tube) hoặc stent; nếu muộn: ERCP đặt stent."],
            ["Type E1", "Cắt đứt hoặc hẹp hoàn toàn chu vi ống gan chung, còn đoạn mỏm lành cách ngã ba đường mật > 2 cm (Bismuth I).", "Tái tạo lưu thông mật–ruột bằng phẫu thuật nối ống gan chung – hỗng tràng kiểu Roux-en-Y (Hepaticojejunostomy)."],
            ["Type E2", "Tổn thương hoàn toàn chu vi ống gan chung, đoạn mỏm lành còn lại cách ngã ba đường mật < 2 cm (Bismuth II).", "Nối ống gan chung – hỗng tràng Roux-en-Y mở rộng lên ống gan trái (kỹ thuật Hepp-Couinaud)."],
            ["Type E3", "Tổn thương ngay tại ngã ba đường mật (hội lưu ống gan phải–trái), nhưng trần hội lưu còn thông nối (Bismuth III).", "Nối miệng nối rộng vùng hội lưu – hỗng tràng kiểu Roux-en-Y (Hepp-Couinaud)."],
            ["Type E4", "Phá hủy hoàn toàn ngã ba đường mật, tách rời ống gan phải và ống gan trái (Bismuth IV).", "Tái tạo phức tạp: nối riêng biệt từng ống gan (hoặc tạo hình hợp lưu) với quai hỗng tràng Roux-en-Y."],
            ["Type E5", "Tổn thương đường mật chính (mức E1–E4) phối hợp đồng thời với tổn thương ống gan phân thùy phải lạc chỗ (Bismuth V).", "Phối hợp tạo hình/nối mật–ruột cho cả đường mật chính và ống gan phải lạc chỗ vào quai hỗng tràng Roux-en-Y."]
        ],
        [2.2, 6.8, 7.6]
    )

    # ==================== SECTION 2 ====================
    add_h1(doc, "2. GIẢI PHẪU PHẪU THUẬT & CÁC MỐC ĐỊNH HƯỚNG AN TOÀN")
    add_para(
        doc,
        "Nắm vững giải phẫu vùng rốn gan và các biến thể là nền tảng tiên quyết trong chương trình Ngoại Gan Mật Tụy. Trong thực hành nội soi hiện đại, phẫu thuật viên cần phân biệt chính xác giữa Tam giác Calot kinh điển và Tam giác Gan–Túi mật:"
    )

    add_styled_table(
        doc,
        ["Tiêu chí so sánh", "Tam giác Calot kinh điển (1891)", "Tam giác Gan – Túi mật (Hepatocystic Triangle)"],
        [
            ["Cạnh trên", "Động mạch túi mật (Cystic artery)", "Bờ dưới của gan (Giường gan / Phân thùy IV–V)"],
            ["Cạnh trong", "Ống gan chung (Common hepatic duct)", "Ống gan chung (Common hepatic duct)"],
            ["Cạnh ngoài", "Ống túi mật (Cystic duct)", "Ống túi mật và cổ túi mật"],
            ["Ý nghĩa trong CVS", "Là phần dưới của tam giác gan–túi mật; chứa hạch Mascagni (hạch túi mật) và mô mỡ.", "Là toàn bộ không gian cần làm sạch mô mỡ/xơ để đạt Tiêu chuẩn 1 của CVS."]
        ],
        [4.0, 6.2, 6.4]
    )

    add_figure(doc, "fig1_calot_vs_cvs.png",
               "Hình 1: So sánh Tam giác Calot kinh điển với Tam giác Gan–Túi mật (A) và mô hình 3 tiêu chuẩn đạt Phẫu trường an toàn CVS theo Strasberg 1995 (B).",
               width_in=6.4)

    add_h2(doc, "2.1. Định hướng không gian B-SAFE và Đường ranh giới R4U")
    add_para(
        doc,
        "Trong tình huống viêm cấp hoặc dính biến dạng, bản đồ nhận thức (cognitive map) của phẫu thuật viên rất dễ bị lệch hướng xuống dưới và vào trong. Để giữ phẫu trường luôn nằm trong 'vùng an toàn', SAGES và các chuyên gia gan mật khuyến cáo sử dụng bộ 5 mốc cố định B-SAFE kết hợp đường ranh giới R4U (nối từ Rãnh Rouvière qua đáy phân thùy IV tới rãnh dây chằng tròn):"
    )
    add_bullet(doc, "B – Bile duct / Base of Segment 4 (Đường mật chính / Đáy phân thùy IV): ",
               "Mặt dưới phân thùy IV nằm ngay phía trên vùng cổ túi mật–rốn gan; mọi thao tác bóc tách phải nằm phía trên và ngoài mặt phẳng này.")
    add_bullet(doc, "S – Sulcus of Rouvière (Rãnh Rouvière): ",
               "Là khe giải phẫu nằm ở mặt dưới thùy phải gan (hiện diện ở ~70–85% người), chạy chếch về phía rốn gan và chứa cuống Glisson phân thùy sau phải. Rãnh Rouvière là mốc cố định cực kỳ giá trị: ống túi mật và động mạch túi mật luôn nằm PHÍA TRÊN bình diện rãnh Rouvière, còn ống mật chủ nằm phía dưới.")
    add_bullet(doc, "A – Hepatic Artery (Động mạch gan): ",
               "Nhận diện nhịp đập của động mạch gan chung/riêng ở bờ trái dây chằng gan–tá tràng để tránh đi lệch vào trong.")
    add_bullet(doc, "F – Umbilical Fissure (Rãnh dây chằng tròn): ",
               "Mốc giải phẫu bền vững giúp định vị ranh giới phân thùy IV và xác định trục ngang của đường R4U.")
    add_bullet(doc, "E – Enteric / Duodenum (Tá tràng): ",
               "Bờ trên tá tràng đánh dấu giới hạn dưới; tránh bóc tách sâu xuống sát tá tràng nơi ống mật chủ đi vào sau tá tràng.")

    add_figure(doc, "fig2_bsafe_landmarks.png",
               "Hình 2: Sơ đồ định vị 5 mốc B-SAFE và đường ranh giới an toàn R4U (chỉ phẫu tích phía trên đường nối rãnh Rouvière – đáy phân thùy IV – rãnh dây chằng tròn).",
               width_in=6.2)

    add_h2(doc, "2.2. Các biến thể giải phẫu nguy hiểm cần cảnh giác (CK1 Ngoại Gan Mật)")
    add_bullet(doc, "Ống gan phân thùy phải lạc chỗ (Aberrant Right Hepatic Duct): ",
               "Gặp ở khoảng 2–5% dân số; thường là ống phân thùy sau phải đổ trực tiếp vào ống gan chung, ngã ba, hoặc đổ vào chính ống túi mật/cổ túi mật. Nếu không tách 1/3 dưới túi mật khỏi tấm túi mật, rất dễ cắt nhầm gây BDI Strasberg Type B hoặc C.")
    add_bullet(doc, "Biến thể ống túi mật (18–23%): ",
               "Ống túi mật ngắn hoặc không có ống túi mật (hội chứng Mirizzi); ống túi mật đổ thấp sát đầu tụy hoặc chạy song song dính chặt vào ống gan chung (bọc chung bao phúc mạc); ống túi mật đổ vào ống gan phải.")
    add_bullet(doc, "Bướu Moynihan (Moynihan's hump / Caterpillar hump): ",
               "Động mạch gan phải uốn cong thành vòng lớn sát cổ túi mật trước khi cho nhánh động mạch túi mật ngắn. Dễ bị nhầm là động mạch túi mật và kẹp cắt nhầm, gây thiếu máu nhu mô gan phải hoặc hoại tử đường mật.")

    # ==================== SECTION 3 ====================
    add_h1(doc, "3. CRITICAL VIEW OF SAFETY (CVS): KHÁI NIỆM & KỸ THUẬT THỰC HÀNH")
    add_para(
        doc,
        "Được GS. Steven M. Strasberg, M. Michael Hertl và Nathan J. Soper đề xuất năm 1995 (J Am Coll Surg, PMID: 8000648), Critical View of Safety (CVS) không phải là một kỹ thuật phẫu tích đơn lẻ mà là một 'đích đến nhận thức thị giác' (target of anatomical identification) bắt buộc phải đạt được trước khi đặt bất kỳ clip hay nhát cắt nào."
    )

    add_callout(
        doc,
        "3 TIÊU CHUẨN BẮT BUỘC CỦA CRITICAL VIEW OF SAFETY (STRASBERG 1995)",
        [
            "• Tiêu chuẩn 1 – Làm sạch tam giác gan–túi mật: Toàn bộ mô mỡ, mô xơ và hạch nhỏ trong tam giác gan–túi mật phải được bóc tách sạch sẽ. Lưu ý: KHÔNG yêu cầu và KHÔNG khuyến khích bóc lộ trực tiếp ống gan chung hay ống mật chủ (vì dễ gây thiếu máu nuôi hoặc tổn thương nhiệt thành ống mật).",
            "• Tiêu chuẩn 2 – Giải phóng phần dưới túi mật khỏi tấm túi mật (Cystic plate): Phải bóc tách 1/3 dưới (ít nhất phần phễu/thân dưới) của túi mật tách hoàn toàn khỏi giường gan, làm lộ rõ bề mặt xơ trắng của tấm túi mật. Đây là bước quan trọng nhất để loại trừ khả năng có ống gan lạc chỗ hoặc đường mật chính dính vào giường túi mật.",
            "• Tiêu chuẩn 3 – Duy nhất hai cấu trúc đi vào túi mật: Phải quan sát rõ ràng, không chút nghi ngờ rằng chỉ có HAI và DUY NHẤT HAI cấu trúc dạng ống đi vào túi mật (ống túi mật và động mạch túi mật), với khoảng trống thông thoáng hoàn toàn phía sau (tạo thành 'hai cửa sổ' tách biệt)."
        ],
        fill_hex="EFF6FF", border_hex="2563EB", title_color=NAVY
    )

    add_h2(doc, "3.1. Nguyên tắc kỹ thuật phẫu tích trong phòng mổ để đạt CVS")
    add_bullet(doc, "Hướng kéo phễu túi mật chuẩn (Retraction): ",
               "Đáy túi mật được đẩy lên trên và ra ngoài (về phía vai phải bệnh nhân); phễu (infundibulum) được kéo xuống dưới và ra ngoài (lateral–caudal) để mở rộng góc giữa ống túi mật và ống gan chung, tuyệt đối tránh kéo phễu lên trên làm ống túi mật thẳng trục với ống mật chủ.")
    add_bullet(doc, "Rạch thanh mạc cao, bám sát thành túi mật: ",
               "Rạch lá phúc mạc mặt trước và mặt sau ngay sát ranh giới phễu–cổ túi mật (cao hơn rãnh Rouvière), bóc tách theo nguyên tắc 'túi mật là mốc dẫn đường' chứ không đi tìm ống mật chủ.")
    add_bullet(doc, "Kiểm soát năng lượng nhiệt (Thermal Safety): ",
               "Hạn chế dùng dao đốt điện đơn cực gần ngã ba ống túi mật – ống mật chủ; ưu tiên bóc tách tù (blunt dissection) bằng kẹp Maryland hoặc đầu hút, sử dụng mức năng lượng thấp (< 25–30W) với thời gian chạm ngắn hoặc dao siêu âm/lưỡng cực ở vùng nhạy cảm để tránh hoại tử nhiệt muộn gây rò/hẹp đường mật.")
    add_bullet(doc, "Kiểm tra cả hai mặt (Anterior & Posterior Views): ",
               "Bắt buộc lật phễu túi mật lên trên và vào trong để kiểm tra toàn bộ mặt sau tam giác gan–túi mật, bảo đảm không có nhánh động mạch sau hay ống gan lạc chỗ ẩn khuất.")

    # ==================== SECTION 4 ====================
    add_h1(doc, "4. THẨM ĐỊNH CVS: DOUBLET PHOTOGRAPHY, VIDEO & BẰNG CHỨNG PUBMED")
    add_h2(doc, "4.1. Phương pháp chụp ảnh hai mặt Sanford – Strasberg (Doublet Photography, 2014)")
    add_para(
        doc,
        "Trong nghiên cứu công bố trên Journal of the American College of Surgeons năm 2014 (Sanford DE, Strasberg SM, PMID: 24440064), tác giả nhận thấy một tấm ảnh tĩnh đơn lẻ hoặc ghi chép 'đạt CVS' trong tường trình phẫu thuật thường không phản ánh đủ độ tin cậy và thiếu bằng chứng kiểm chứng mặt sau. Do đó, phương pháp 'Doublet Photography' ra đời với quy trình chụp 2 ảnh bắt buộc (mặt trước và mặt sau) và chấm điểm khách quan theo thang 6 điểm:"
    )

    add_styled_table(
        doc,
        ["Tiêu chuẩn đánh giá CVS", "0 điểm", "1 điểm", "2 điểm (Đạt chuẩn)"],
        [
            ["1. Làm sạch tam giác gan–túi mật", "Không thấy rõ cấu trúc hoặc còn nhiều mô mỡ/xơ che lấp.", "Làm sạch một phần, vẫn còn mô xơ/mỡ che khuất ranh giới.", "Làm sạch hoàn toàn mô mỡ/xơ; thấy rõ cửa sổ thông thoáng."],
            ["2. Tách 1/3 dưới túi mật khỏi tấm túi mật", "Chưa tách hoặc tách không đáng kể khỏi giường gan.", "Tách được phần nhỏ nhưng chưa lộ rõ 1/3 dưới tấm túi mật.", "1/3 dưới túi mật tách rời hoàn toàn; lộ rõ nền trắng tấm túi mật."],
            ["3. Chỉ còn 2 cấu trúc đi vào túi mật", "Không phân biệt được hoặc thấy > 2 cấu trúc / cấu trúc không rõ.", "Thấy 2 cấu trúc nhưng chưa tách biệt rõ hoặc chưa kiểm chứng đủ 2 mặt.", "Thấy chắc chắn duy nhất 2 cấu trúc (ống & ĐM túi mật) đi vào túi mật ở cả 2 mặt."]
        ],
        [4.5, 4.0, 4.0, 4.1]
    )
    add_para(
        doc,
        "Điểm tối đa là 6 điểm (mỗi tiêu chuẩn 0–2 điểm); kết hợp đánh giá cả ảnh mặt trước và mặt sau (Doublet). Một CVS đạt chất lượng thuyết phục khi đạt ≥ 5/6 điểm và thấy rõ toàn bộ 3 tiêu chí ở cả hai góc nhìn."
    )

    add_h2(doc, "4.2. Chuẩn hóa video, Time-out 5 giây và Trí tuệ nhân tạo (AI)")
    add_para(
        doc,
        "Tiếp nối Sanford & Strasberg, nhóm nghiên cứu của Pietro Mascagni và cộng sự (Surgical Endoscopy 2020, PMID: 31583466) đã chuẩn hóa quy trình ghi hình video ngắn đánh giá CVS kết hợp với quy tắc 'Intraoperative Time-out' (tạm dừng 5 giây trước khi kẹp cắt): toàn bộ kíp mổ (phẫu thuật viên chính, phụ mổ và người cầm camera) cùng xác nhận đạt 3/3 tiêu chuẩn CVS trên màn hình trước khi bấm clip. Tập dữ liệu video chuẩn hóa này đã trở thành nền tảng cho các mô hình AI thị giác máy tính (DeepCVS / EndoVis) tự động nhận diện và chấm điểm CVS theo thời gian thực trong phòng mổ."
    )

    add_h2(doc, "4.3. Bằng chứng thực nghiệm từ các Tổng quan hệ thống & Hướng dẫn Quốc tế")
    add_bullet(doc, "Phân tích gộp so sánh CVS và Kỹ thuật phễu (Aburayya et al., Updates Surg 2025, PMID: 39527352): ",
               "Tổng hợp dữ liệu lâm sàng cho thấy áp dụng chiến lược CVS giúp giảm có ý nghĩa thống kê tỷ lệ tổn thương đường mật chung với Risk Ratio RR = 0,36 (KTC 95%: 0,18–0,71; giảm ~64% nguy cơ) và đặc biệt giảm mạnh tỷ lệ tổn thương đường mật nặng (Major BDI) với RR = 0,28 (KTC 95%: 0,13–0,63; giảm ~72% nguy cơ) so với kỹ thuật phễu.")
    add_bullet(doc, "Đồng thuận đa hiệp hội SAGES (Brunt et al., Ann Surg 2020, PMID: 32453186): ",
               "Khẳng định CVS là phương pháp nhận diện cấu trúc ưu tiên hàng đầu trong cắt túi mật nội soi, nhưng nhấn mạnh cần kết hợp với đào tạo văn hóa an toàn, dừng đúng lúc và sử dụng phương tiện hỗ trợ khi giải phẫu khó.")
    add_bullet(doc, "Quan điểm chuẩn mực (Strasberg & Brunt, Ann Surg 2017, PMID: 27763898): ",
               "CVS là tiêu chuẩn vàng khi điều kiện cho phép, nhưng KHÔNG phải là phương pháp duy nhất hợp chuẩn (standard of care). Trong những ca viêm dính cực nặng không thể đạt CVS an toàn, ép buộc bóc tách tìm CVS lại là sai lầm; lúc này, nhận diện đúng thời điểm để dùng IOC hoặc chuyển sang chiến lược cứu nguy (bail-out) mới là chuẩn mực cao nhất của an toàn người bệnh.")

    add_figure(doc, "fig4_bdi_meta_strasberg.png",
               "Hình 4: Hiệu quả giảm nguy cơ BDI của CVS so với kỹ thuật phễu theo phân tích gộp PubMed 2025 (A) và tóm tắt phân loại Strasberg 1995 (B).",
               width_in=6.4)

    # ==================== SECTION 5 ====================
    add_h1(doc, "5. CHIẾN LƯỢC AN TOÀN SAGES & PHẪU THUẬT CỨU NGUY (BAIL-OUT – TG18)")
    add_h2(doc, "5.1. Sáu chiến lược cắt túi mật an toàn của SAGES")
    add_bullet(doc, "1. Sử dụng CVS ", "làm phương pháp nhận diện cấu trúc chính trước khi kẹp/cắt.")
    add_bullet(doc, "2. Thực hiện 'Time-out' trong mổ ", "để xác nhận lại giải phẫu trước bước không thể đảo ngược.")
    add_bullet(doc, "3. Hiểu và cảnh giác với các biến thể giải phẫu ", "(ống gan phải lạc chỗ, Bướu Moynihan, ống túi mật bất thường).")
    add_bullet(doc, "4. Sử dụng chẩn đoán hình ảnh trong mổ ", "như chụp đường mật trong mổ (IOC) hoặc huỳnh quang cận hồng ngoại với ICG (Indocyanine Green) khi giải phẫu nghi ngờ.")
    add_bullet(doc, "5. Nhận diện sớm các tình huống nguy cơ cao ", "(viêm túi mật cấp độ II–III theo TG18, xơ teo tam giác Calot, hội chứng Mirizzi, xơ gan tăng áp cửa).")
    add_bullet(doc, "6. Biết khi nào nên dừng (Stopping rules) & thực hiện Bail-out ", "hoặc mời đồng nghiệp/chuyên gia gan mật hội chẩn trực tiếp trong mổ.")

    add_h2(doc, "5.2. Quy tắc dừng & Lưu đồ xử trí theo Tokyo Guidelines 2018 (Wakabayashi et al., PMID: 29095575)")
    add_para(
        doc,
        "Theo Tokyo Guidelines 2018 (TG18), nếu sau khi phẫu tích hợp lý (ví dụ 20–30 phút hoặc khi gặp 'tam giác Calot đông cứng' – frozen Calot's triangle) mà không thể bóc tách rõ ràng an toàn hoặc nghi ngờ hội chứng Mirizzi, phẫu thuật viên phải kích hoạt quy tắc dừng và chuyển sang một trong các kỹ thuật cứu nguy (Bail-out procedures):"
    )

    add_figure(doc, "fig3_bailout_algorithm.png",
               "Hình 3: Lưu đồ phẫu thuật cắt túi mật an toàn và lựa chọn chiến lược cứu nguy (Bail-out) theo Tokyo Guidelines 2018 & SAGES 2020.",
               width_in=6.3)

    add_styled_table(
        doc,
        ["Kỹ thuật Bail-out", "Mô tả kỹ thuật", "Ưu điểm & Nhược điểm (So sánh lâm sàng)"],
        [
            ["Cắt túi mật bán phần MỞ\n(Fenestrating Subtotal Cholecystectomy)", "Mở mặt trước túi mật, lấy sạch toàn bộ sỏi (kể cả sỏi kẹt cổ túi mật), cắt bỏ phần lớn thành tự do túi mật, ĐỂ HỞ phần phễu/cổ gắn trên giường gan (có thể khâu lỗ ống túi mật từ bên trong hoặc không), đặt dẫn lưu.", "• Ưu điểm: Tỷ lệ tổn thương đường mật chính thấp nhất; tránh tạo 'túi mật mới' tái lập sỏi.\n• Nhược điểm: Tỷ lệ rò mật sau mổ cao hơn (~10–18%), đa số tự đóng hoặc xử trí qua ERCP."],
            ["Cắt túi mật bán phần ĐÓNG\n(Reconstituting Subtotal Cholecystectomy)", "Cắt phần lớn thân/đáy túi mật sau khi lấy sạch sỏi, sau đó khâu hoặc bấm stapler đóng kín miệng mỏm túi mật còn lại.", "• Ưu điểm: Giảm nguy cơ rò mật sau mổ ngay lập tức.\n• Nhược điểm: Có nguy cơ tái phát sỏi hoặc viêm mỏm túi mật còn lại về lâu dài (khoảng 2–5%), cần theo dõi hoặc mổ lại sau này."],
            ["Mở túi mật lấy sỏi + Dẫn lưu\n(Tube Cholecystostomy)", "Không cắt túi mật; chỉ mở đáy túi mật hút mủ, lấy sỏi và đặt ống dẫn lưu túi mật ra da.", "• Ưu điểm: Nhanh, tối thiểu xâm lấn cho bệnh nhân sốc nhiễm trùng nặng hoặc nguy cơ phẫu thuật quá cao.\n• Nhược điểm: Cần phẫu thuật cắt túi mật trì hoãn sau khi ổn định hoặc xử lý sỏi qua đường hầm."],
            ["Chuyển mổ mở\n(Conversion to Open)", "Chuyển sang đường mở bụng (dưới sườn phải Kocher hoặc đường giữa trên rốn) khi cần kiểm soát chảy máu ồ ạt, rò mật – ruột hoặc dính quá phức tạp.", "• Ưu điểm: Có cảm giác tay trực tiếp 3D, kiểm soát chảy máu tĩnh mạch cửa/động mạch gan tốt.\n• Nhược điểm: Lưu ý chuyển mổ mở KHÔNG tự động đảm bảo hết khó khăn của tam giác Calot; vẫn có thể phải làm cắt bán phần sau khi mở bụng."]
        ],
        [4.5, 5.8, 6.3]
    )

    # ==================== SECTION 6 ====================
    add_h1(doc, "6. CA LÂM SÀNG THẢO LUẬN & CÂU HỎI LƯỢNG GIÁ CHUYÊN KHOA I")

    add_callout(
        doc,
        "CA LÂM SÀNG 1: VIÊM TÚI MẬT CẤP TG18 ĐỘ II – TAM GIÁC CALOT ĐÔNG CỨNG",
        [
            "• Bệnh nhân nam, 64 tuổi, nhập viện vì đau hạ sườn phải 5 ngày, sốt 38,8°C, bạch cầu 17,5 G/L, CRP 160 mg/L. Siêu âm & CT bụng: túi mật căng to, thành dày 7 mm, thâm nhiễm mỡ quanh túi mật, có sỏi lớn 22 mm kẹt vùng cổ/túi Hartmann, chưa giãn đường mật trong và ngoài gan.",
            "• Diễn biến trong mổ nội soi: Thành túi mật phù nề hoại tử từng mảng; vùng tam giác gan–túi mật xơ dày dính chặt vào tá tràng và rốn gan, không nhìn thấy rãnh Rouvière rõ do thâm nhiễm, cố gắng bóc tách 25 phút vẫn không tạo được cửa sổ phía sau cổ túi mật.",
            "• Phân tích xử trí chuẩn CK1: Đây là tình huống kinh điển KHÔNG đạt được CVS. Nếu cố bóc tách sâu vào vùng xơ cứng rất dễ gây rách thành bên OMC (Strasberg D) hoặc cắt nhầm OMC (Type E) hoặc chảy máu ĐM gan phải. Hướng xử trí tối ưu theo TG18/SAGES: Kích hoạt quy tắc dừng → Hút dịch mủ giảm căng đáy túi mật → Thực hiện cắt túi mật bán phần kiểu Fenestrating (lấy viên sỏi 22 mm kẹt cổ từ bên trong lòng túi mật, đốt niêm mạc phần thành để lại trên giường gan, đặt dẫn lưu dưới gan) hoặc chuyển mổ mở nếu không kiểm soát được phẫu trường."
        ],
        fill_hex="FEF3C7", border_hex="D97706", title_color=AMBER
    )

    add_callout(
        doc,
        "CA LÂM SÀNG 2: BẪY TÂM LÝ THỊ GIÁC KHI ÁP DỤNG KỸ THUẬT PHỄU",
        [
            "• Bệnh nhân nữ, 42 tuổi, sỏi túi mật nhiều viên nhỏ, mổ nội soi chương trình. Khi kéo phễu túi mật lên trên về phía đầu bệnh nhân, phẫu thuật viên thấy một cấu trúc dạng ống đi thẳng lên cổ túi mật trông giống hình phễu, bóc tách vòng quanh thấy có thể luồn kẹp và định kẹp clip.",
            "• Bẫy giải phẫu & cách tránh: Động tác kéo phễu lên trên thay vì kéo ra ngoài–xuống dưới đã làm ống túi mật gập sát và kéo ống mật chủ thẳng hàng với cổ túi mật. Nếu kẹp cắt theo kỹ thuật phễu sẽ gây tổn thương Strasberg E1/E2. Khi áp dụng bắt buộc CVS: phẫu thuật viên phải kéo phễu ra ngoài–xuống dưới, bóc tách 1/3 dưới túi mật khỏi tấm túi mật và làm sạch toàn bộ tam giác gan–túi mật; lúc này sẽ phát hiện cấu trúc kia đi tiếp lên rốn gan chứ không kết thúc tại túi mật."
        ],
        fill_hex="FEE2E2", border_hex="DC2626", title_color=RED
    )

    add_h2(doc, "6.1. Câu hỏi trắc nghiệm lượng giá kiến thức (Mức độ Chuyên khoa I)")
    mcqs = [
        ("Câu 1: Theo định nghĩa gốc của Strasberg (1995), tiêu chuẩn nào KHÔNG thuộc 3 tiêu chuẩn bắt buộc của Critical View of Safety (CVS)?",
         "A. Làm sạch mô mỡ và mô xơ trong tam giác gan–túi mật.\n"
         "B. Bóc lộ rõ toàn bộ đoạn hợp lưu giữa ống túi mật và ống gan chung (ống mật chủ).\n"
         "C. Tách rời 1/3 dưới của túi mật khỏi tấm túi mật để lộ giường gan.\n"
         "D. Chỉ còn duy nhất 2 cấu trúc đi vào túi mật.\n"
         "→ Đáp án đúng: B. CVS không yêu cầu và không khuyến khích bóc lộ ống gan chung/ống mật chủ vì có nguy cơ gây thiếu máu nuôi và tổn thương nhiệt thành ống mật."),
        ("Câu 2: Trong bộ mốc giải phẫu an toàn B-SAFE, chữ 'S' là viết tắt của cấu trúc nào và có ý nghĩa gì?",
         "A. Spleen (Lách) – định hướng bên trái.\n"
         "B. Superior mesenteric vein – tránh tổn thương tĩnh mạch.\n"
         "C. Sulcus of Rouvière (Rãnh Rouvière) – ống túi mật và ĐM túi mật luôn nằm phía trên bình diện rãnh này.\n"
         "D. Segment 2 – định vị thùy trái gan.\n"
         "→ Đáp án đúng: C. Rãnh Rouvière là mốc cố định nằm phía trên bình diện OMC; phẫu tích phía trên đường nối Rãnh Rouvière – Đáy phân thùy IV (đường R4U) giúp tránh đi vào vùng nguy hiểm."),
        ("Câu 3: Trong một ca mổ nội soi, phẫu thuật viên cắt nhầm nhưng không thắt một ống gan phân thùy phải lạc chỗ (đổ vào ống túi mật) gây rò mật sau mổ, trong khi đường mật chính còn nguyên vẹn. Theo Strasberg (1995), đây là tổn thương loại nào?",
         "A. Type A     B. Type B     C. Type C     D. Type D\n"
         "→ Đáp án đúng: C. Type B là tắc (kẹp clip) nhánh lạc chỗ, còn Type C là cắt đứt (không thắt) nhánh lạc chỗ gây rò mật; Type A là rò từ mỏm ống túi mật hoặc ống Luschka."),
        ("Câu 4: Theo phương pháp Doublet Photography của Sanford & Strasberg (2014), đặc điểm cốt lõi để ghi nhận CVS tin cậy là gì?",
         "A. Chụp 1 ảnh sau khi đã kẹp clip cắt ống túi mật.\n"
         "B. Chụp 2 ảnh gồm mặt trước và mặt sau tam giác gan–túi mật trước khi kẹp cắt, đạt ≥ 5/6 điểm.\n"
         "C. Bắt buộc chụp phim đường mật trong mổ thay cho chụp ảnh.\n"
         "D. Chỉ cần ghi vào tường trình mổ 'đạt CVS'.\n"
         "→ Đáp án đúng: B. Chụp ảnh 2 mặt trước–sau (Doublet) trước khi cắt cho phép kiểm chứng toàn bộ 3 tiêu chuẩn CVS ở cả hai góc nhìn."),
        ("Câu 5: Khi gặp tam giác Calot đông cứng không đạt được CVS, lựa chọn Cắt túi mật bán phần kiểu Fenestrating có ưu điểm nổi bật nào so với kiểu Reconstituting?",
         "A. Không bao giờ gây rò mật sau mổ.\n"
         "B. Thời gian mổ luôn ngắn hơn 10 phút.\n"
         "C. Tránh nguy cơ tái phát sỏi và viêm mỏm túi mật còn lại về lâu dài, dù tỷ lệ rò mật sau mổ cao hơn.\n"
         "D. Không cần đặt dẫn lưu ổ bụng.\n"
         "→ Đáp án đúng: C. Fenestrating (để mở mỏm) hạn chế tái phát sỏi/viêm mỏm nhưng tỷ lệ rò mật cao hơn Reconstituting (khâu đóng mỏm).")
    ]
    for q, body in mcqs:
        add_para(doc, q, size=12.5, bold=True, color=NAVY, space_before=6, space_after=2)
        add_para(doc, body, size=12, color=DARK, space_before=0, space_after=6)

    # ==================== REFERENCES ====================
    add_h1(doc, "7. TÀI LIỆU THAM KHẢO (PUBMED & SÁCH GIÁO KHOA)")
    refs = [
        "1. Strasberg SM, Hertl M, Soper NJ. An analysis of the problem of biliary injury during laparoscopic cholecystectomy. J Am Coll Surg. 1995;180(1):101-125. [PMID: 8000648]",
        "2. Sanford DE, Strasberg SM. A simple effective method for generation of a permanent record of the Critical View of Safety during laparoscopic cholecystectomy by intraoperative 'doublet' photography. J Am Coll Surg. 2014;218(2):170-178. [PMID: 24440064]",
        "3. Strasberg SM, Brunt LM. The critical view of safety: why it is not the only method of ductal identification within the standard of care in laparoscopic cholecystectomy. Ann Surg. 2017;265(3):464-465. [PMID: 27763898]",
        "4. Wakabayashi G, Iwashita Y, Hibi T, Takada T, Strasberg SM, Asbun HJ, et al. Tokyo Guidelines 2018: surgical management of acute cholecystitis: safe steps in laparoscopic cholecystectomy for acute cholecystitis (with videos). J Hepatobiliary Pancreat Sci. 2018;25(1):73-86. [PMID: 29095575]",
        "5. Brunt LM, Deziel DJ, Telem DA, et al. Safe Cholecystectomy Multi-society Practice Guideline and State of the Art Consensus Conference on Prevention of Bile Duct Injury During Cholecystectomy. Ann Surg. 2020;272(1):3-23. [PMID: 32453186]",
        "6. Mascagni P, Fiorillo C, Urade T, et al. Formalizing video documentation of the Critical View of Safety in laparoscopic cholecystectomy: a step towards artificial intelligence assistance to improve surgical safety. Surg Endosc. 2020;34(6):2709-2714. [PMID: 31583466]",
        "7. Aburayya BI, Al-Hayk AK, Toubasi AA, Ali A, Shahait AD. Critical view of safety approach vs. infundibular technique in laparoscopic cholecystectomy, which one is safer? A systematic review and meta-analysis. Updates Surg. 2025. doi:10.1007/s13304-024-02029-5. [PMID: 39527352]",
        "8. Jarnagin WR, et al. Blumgart's Surgery of the Liver, Biliary Tract and Pancreas (6th/7th ed.). Elsevier — Chương: Cholelithiasis, Cholecystitis & Laparoscopic Bile Duct Injuries.",
        "9. Townsend CM, et al. Sabiston Textbook of Surgery (21st ed.). Elsevier — Chương: Biliary System.",
        "10. Giáo trình Sau đại học Ngoại Gan Mật Tụy (ĐH Y Dược TP.HCM / ĐH Y Hà Nội) — Bài: Phẫu thuật cắt túi mật nội soi và Tai biến tổn thương đường mật."
    ]
    for r in refs:
        add_para(doc, r, size=11.5, color=DARK, align=WD_ALIGN_PARAGRAPH.LEFT, space_before=1, space_after=3, line_spacing=1.15)

    doc.save(OUT_PATH)
    print("Saved Word:", OUT_PATH)


if __name__ == "__main__":
    build_doc()
