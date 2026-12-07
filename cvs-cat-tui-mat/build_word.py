import os
from docx import Document
from docx.shared import Inches, Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BASE_DIR = r'C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat-sdh'
ASSET_DIR = os.path.join(BASE_DIR, 'assets')
OUT_DOCX = os.path.join(BASE_DIR, 'Chuyen_de_CVS_cat_tui_mat_SDH_NgoaiKhoa.docx')

NAVY = RGBColor(15, 41, 66)      # #0F2942
TEAL = RGBColor(13, 148, 136)    # #0D9488
RED = RGBColor(192, 57, 43)      # #C0392B
SLATE = RGBColor(51, 65, 85)     # #334155
MUTED = RGBColor(100, 116, 139)  # #64748B


def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_cell_margins(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement('w:tcMar')
    for m, val in [('top', top), ('bottom', bottom), ('left', left), ('right', right)]:
        node = OxmlElement(f'w:{m}')
        node.set(qn('w:w'), str(val))
        node.set(qn('w:type'), 'dxa')
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="CBD5E1", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'<w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'</w:tblBorders>'
    )
    tblPr.append(borders)


def add_page_number(run):
    fldChar1 = parse_xml(r'<w:fldChar %s w:fldCharType="begin"/>' % nsdecls('w'))
    instrText = parse_xml(r'<w:instrText %s xml:space="preserve"> PAGE </w:instrText>' % nsdecls('w'))
    fldChar2 = parse_xml(r'<w:fldChar %s w:fldCharType="separate"/>' % nsdecls('w'))
    fldChar3 = parse_xml(r'<w:fldChar %s w:fldCharType="end"/>' % nsdecls('w'))
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def add_heading_1(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    # Bottom border accent
    pPr = p._p.get_or_add_pPr()
    pBdr = parse_xml(f'<w:pBdr {nsdecls("w")}><w:bottom w:val="single" w:sz="10" w:space="3" w:color="0D9488"/></w:pBdr>')
    pPr.append(pBdr)
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(13.5)
    r.font.bold = True
    r.font.color.rgb = NAVY
    return p


def add_heading_2(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(12)
    r.font.bold = True
    r.font.color.rgb = TEAL
    return p


def add_body(doc, text, bold_prefix=None, space_after=5, align=WD_ALIGN_PARAGRAPH.JUSTIFY):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.15
    if bold_prefix:
        rb = p.add_run(bold_prefix)
        rb.font.name = 'Times New Roman'
        rb.font.size = Pt(11.5)
        rb.font.bold = True
        rb.font.color.rgb = NAVY
    r = p.add_run(text)
    r.font.name = 'Times New Roman'
    r.font.size = Pt(11.5)
    r.font.color.rgb = SLATE
    return p


def add_bullet(doc, lead, body):
    p = doc.add_paragraph(style='List Bullet')
    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.line_spacing = 1.15
    r1 = p.add_run(lead + " ")
    r1.font.name = 'Times New Roman'
    r1.font.size = Pt(11.5)
    r1.font.bold = True
    r1.font.color.rgb = NAVY
    r2 = p.add_run(body)
    r2.font.name = 'Times New Roman'
    r2.font.size = Pt(11.5)
    r2.font.color.rgb = SLATE
    return p


def add_callout(doc, title, body_lines, fill_hex="F0FDFA", border_hex="0D9488", title_color=TEAL):
    tbl = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    cell.width = Cm(16.5)
    set_cell_shading(cell, fill_hex)
    set_cell_margins(cell, top=100, bottom=100, left=160, right=140)
    tcPr = cell._tc.get_or_add_tcPr()
    borders = parse_xml(
        f'<w:tcBorders {nsdecls("w")}>'
        f'<w:top w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:bottom w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'<w:left w:val="single" w:sz="24" w:space="0" w:color="{border_hex}"/>'
        f'<w:right w:val="single" w:sz="4" w:space="0" w:color="{border_hex}"/>'
        f'</w:tcBorders>'
    )
    tcPr.append(borders)

    p = cell.paragraphs[0]
    p.paragraph_format.space_after = Pt(3)
    rt = p.add_run(title)
    rt.font.name = 'Times New Roman'
    rt.font.size = Pt(11.5)
    rt.font.bold = True
    rt.font.color.rgb = title_color

    for line in body_lines:
        pl = cell.add_paragraph()
        pl.paragraph_format.space_before = Pt(0)
        pl.paragraph_format.space_after = Pt(2)
        pl.paragraph_format.line_spacing = 1.12
        rl = pl.add_run(line)
        rl.font.name = 'Times New Roman'
        rl.font.size = Pt(11)
        rl.font.color.rgb = SLATE

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure(doc, img_path, caption, width_cm=15.8):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.keep_with_next = True
    run = p.add_run()
    run.add_picture(img_path, width=Cm(width_cm))

    cp = doc.add_paragraph()
    cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cp.paragraph_format.space_before = Pt(0)
    cp.paragraph_format.space_after = Pt(6)
    rc = cp.add_run(caption)
    rc.font.name = 'Times New Roman'
    rc.font.size = Pt(10)
    rc.font.italic = True
    rc.font.color.rgb = MUTED


def add_styled_table(doc, headers, rows, col_widths_cm):
    tbl = doc.add_table(rows=len(rows) + 1, cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.width = Cm(col_widths_cm[c_idx])
        cell.vertical_anchor = WD_ALIGN_VERTICAL.CENTER
        set_cell_shading(cell, "0F2942")
        set_cell_margins(cell, top=80, bottom=80, left=100, right=100)
        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(0)
        r = p.add_run(h)
        r.font.name = 'Times New Roman'
        r.font.size = Pt(10.5)
        r.font.bold = True
        r.font.color.rgb = RGBColor(255, 255, 255)

    for r_idx, row in enumerate(rows):
        bg = "FFFFFF" if r_idx % 2 == 0 else "F8FAFC"
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.width = Cm(col_widths_cm[c_idx])
            cell.vertical_anchor = WD_ALIGN_VERTICAL.CENTER
            set_cell_shading(cell, bg)
            set_cell_margins(cell, top=70, bottom=70, left=100, right=100)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            r = p.add_run(val)
            r.font.name = 'Times New Roman'
            r.font.size = Pt(10.5)
            r.font.bold = (c_idx == 0)
            r.font.color.rgb = NAVY if c_idx == 0 else SLATE

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def build_word():
    doc = Document()

    # Page setup A4
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.8)
    section.bottom_margin = Cm(1.8)
    section.left_margin = Cm(2.3)
    section.right_margin = Cm(1.8)
    section.different_first_page_header_footer = True

    # Running Header & Footer (from page 2)
    hdr = section.header.paragraphs[0]
    hdr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rh = hdr.add_run("Chuyên đề Sau đại học Ngoại Tổng quát  |  Góc nhìn an toàn (CVS) trong cắt túi mật nội soi")
    rh.font.name = 'Times New Roman'
    rh.font.size = Pt(9.5)
    rh.font.italic = True
    rh.font.color.rgb = MUTED

    ftr = section.footer.paragraphs[0]
    ftr.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rf1 = ftr.add_run("Trang ")
    rf1.font.name = 'Times New Roman'
    rf1.font.size = Pt(9.5)
    rf1.font.color.rgb = MUTED
    rf_pg = ftr.add_run()
    rf_pg.font.name = 'Times New Roman'
    rf_pg.font.size = Pt(9.5)
    rf_pg.font.color.rgb = NAVY
    add_page_number(rf_pg)

    # ---------------------------------------------------------
    # Academic Banner / Title Header (Concise 5-7 page format)
    # ---------------------------------------------------------
    banner = doc.add_table(rows=1, cols=1)
    banner.alignment = WD_TABLE_ALIGNMENT.CENTER
    bcell = banner.cell(0, 0)
    bcell.width = Cm(16.9)
    set_cell_shading(bcell, "0F2942")
    set_cell_margins(bcell, top=140, bottom=140, left=180, right=180)

    bp1 = bcell.paragraphs[0]
    bp1.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp1.paragraph_format.space_after = Pt(4)
    r_sub = bp1.add_run("CHUYÊN ĐỀ TỔNG QUAN SAU ĐẠI HỌC NGOẠI KHOA (CKI / THẠC SĨ / BÁC SĨ NỘI TRÚ)")
    r_sub.font.name = 'Times New Roman'
    r_sub.font.size = Pt(10)
    r_sub.font.bold = True
    r_sub.font.color.rgb = RGBColor(153, 246, 228)

    bp2 = bcell.add_paragraph()
    bp2.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp2.paragraph_format.space_after = Pt(4)
    r_title = bp2.add_run("GÓC NHÌN AN TOÀN (CRITICAL VIEW OF SAFETY – CVS)\nTRONG PHẪU THUẬT NỘI SOI CẮT TÚI MẬT")
    r_title.font.name = 'Times New Roman'
    r_title.font.size = Pt(15)
    r_title.font.bold = True
    r_title.font.color.rgb = RGBColor(255, 255, 255)

    bp3 = bcell.add_paragraph()
    bp3.alignment = WD_ALIGN_PARAGRAPH.CENTER
    bp3.paragraph_format.space_after = Pt(0)
    r_meta = bp3.add_run("Học viên: [Họ và tên]   |   Giảng viên hướng dẫn: [Họ và tên]   |   Đơn vị: [Bộ môn Ngoại / Khoa Ngoại]")
    r_meta.font.name = 'Times New Roman'
    r_meta.font.size = Pt(10)
    r_meta.font.italic = True
    r_meta.font.color.rgb = RGBColor(226, 232, 240)

    sp0 = doc.add_paragraph()
    sp0.paragraph_format.space_after = Pt(4)

    # Abstract Box
    add_callout(
        doc,
        "TÓM TẮT CHUYÊN ĐỀ",
        [
            "Phẫu thuật nội soi cắt túi mật (Laparoscopic Cholecystectomy – LC) là tiêu chuẩn vàng điều trị bệnh lý sỏi túi mật có triệu chứng và viêm túi mật cấp, song vẫn tồn tại nguy cơ tổn thương đường mật chính (Bile Duct Injury – BDI) với tỷ lệ 0,15%–0,5% (lên tới 1,8% trong trường hợp viêm phức tạp). Chuyên đề này tổng hợp hệ thống cơ sở giải phẫu ứng dụng (tam giác gan-mật, mốc B-SAFE, đường giới hạn an toàn R4U), 3 tiêu chuẩn vàng Góc nhìn an toàn (Critical View of Safety – CVS) của Strasberg (1995), kỹ thuật ghi hình ảnh kép trước–sau (Doublet Photography), chiến lược thoát hiểm (Bail-out) theo Tokyo Guidelines 2018 (TG18), WSES 2020 và đồng thuận đa hiệp hội SAGES (Brunt 2020), đồng thời cập nhật dữ liệu lâm sàng tại Việt Nam và ứng dụng trí tuệ nhân tạo (AI) trong kiểm chứng CVS.",
            "Từ khóa: Góc nhìn an toàn (Critical View of Safety), cắt túi mật nội soi, tổn thương đường mật, B-SAFE, đường R4U, phẫu thuật thoát hiểm (bail-out)."
        ],
        fill_hex="F8FAFC", border_hex="0F2942", title_color=NAVY
    )

    # ---------------------------------------------------------
    # Section 1
    # ---------------------------------------------------------
    add_heading_1(doc, "1. ĐẶT VẤN ĐỀ VÀ DỊCH TỄ HỌC TỔN THƯƠNG ĐƯỜNG MẬT")
    add_body(doc,
        "Cắt túi mật nội soi là một trong những phẫu thuật tiêu hóa phổ biến nhất trên thế giới cũng như tại Việt Nam. Tuy nhiên, tai biến đáng ngại nhất của phẫu thuật này là tổn thương đường mật chính (BDI), với tỷ lệ ghi nhận khoảng 0,15%–0,5% ở các loạt ca chung và có thể tăng lên đến 1,8% trong viêm túi mật cấp nặng hoặc xơ dính vùng cuống gan [1,6,12]. Hậu quả của BDI không chỉ bao gồm rò mật, viêm phúc mạc mật, hẹp đường mật tái phát, xơ gan mật thứ phát và tăng tử vong chu phẫu, mà còn thường phối hợp với tổn thương mạch máu vùng rốn gan (vasculo-biliary injury – VBI), đặc biệt là động mạch gan phải [2,6]."
    )
    add_body(doc,
        "Phân tích nguyên nhân cho thấy đại đa số các ca cắt nhầm ống mật chủ không bắt nguồn từ sự vụng về kỹ thuật tay nghề, mà xuất phát từ sai lầm nhận thức thị giác (cognitive/perceptual error) khiến phẫu thuật viên nhận định nhầm ống mật chủ (CBD) hoặc ống gan chung (CHD) là ống túi mật [1,2]. Để khắc phục triệt để cơ chế sai sót này, khái niệm Góc nhìn an toàn (Critical View of Safety – CVS) được Steven Strasberg đề xuất năm 1995 đã trở thành chuẩn mực bắt buộc trong các giáo trình Ngoại khoa Sau đại học và hướng dẫn thực hành quốc tế [1,4,6,7,13]."
    )

    # ---------------------------------------------------------
    # Section 2
    # ---------------------------------------------------------
    add_heading_1(doc, "2. CƠ SỞ GIẢI PHẪU ỨNG DỤNG VÀ BẪY SAI SÓT NHẬN THỨC")
    add_heading_2(doc, "2.1. Tam giác Gan-Mật, Quy tắc định vị B-SAFE và Đường R4U")
    add_body(doc,
        "Trong giáo trình Ngoại Gan-Mật-Tụy hiện đại, phẫu thuật viên cần phân biệt rõ giữa Tam giác Calot kinh điển (giới hạn bởi ống túi mật, ống gan chung và động mạch túi mật) với Tam giác Gan-Mật (Hepatocystic triangle: giới hạn bởi bờ dưới gan, ống gan chung và ống túi mật/cổ túi mật) [8,13]. Thực hành nội soi ưu tiên bộc lộ Tam giác Gan-Mật nhằm tạo trường nhìn rộng rãi hơn trước khi kẹp mạch máu hay ống dẫn."
    )
    add_body(doc,
        "Khi viêm túi mật cấp hoặc xơ teo làm biến dạng giải phẫu vùng cổ túi mật, Tokyo Guidelines 2018 (TG18) và Gupta & Jain (2019) khuyến cáo sử dụng 5 mốc giải phẫu cố định theo quy tắc B-SAFE và đường giới hạn R4U để tái định hướng không gian trong mổ [4,8]:"
    )
    add_bullet(doc, "B (Bile duct):", "Định vị trục ống mật chủ / ống gan chung trước khi bóc tách.")
    add_bullet(doc, "S (Sulcus of Rouvière & Segment IV):", "Rãnh Rouvière (hiện diện ở ~80% người bệnh, nằm bên phải rốn gan, chứa cuống Glisson phân thùy sau) và mặt dưới hạ phân thùy IV.")
    add_bullet(doc, "A (Hepatic Artery):", "Quan sát nhịp đập động mạch gan riêng / động mạch gan phải.")
    add_bullet(doc, "F (Umbilical Fissure):", "Khe rốn giữa hạ phân thùy III và IV.")
    add_bullet(doc, "E (Enteric structures):", "Mối liên quan với tá tràng, môn vị và đại tràng góc gan.")
    add_body(doc,
        "Từ các mốc này, đường thẳng tưởng tượng R4U nối từ Rãnh Rouvière (R) đi ngang qua đáy hạ phân thùy IV (4) đến Khe rốn (U) chia vùng rốn gan thành hai khu vực: mọi phẫu tích tạo CVS phải được thực hiện phía trên (cephalad) đường R4U (vùng an toàn); khu vực phía dưới (caudal) đường R4U là vùng nguy hiểm chứa ống mật chủ và động mạch gan phải [8]."
    )
    add_figure(doc, os.path.join(ASSET_DIR, 'fig1_anatomy_bsafe_r4u.png'),
               "Hình 1. Mốc định vị B-SAFE, đường giới hạn an toàn R4U và ranh giới Tam giác Gan-Mật trong cắt túi mật nội soi.")

    add_heading_2(doc, "2.2. Bẫy sai sót của Kỹ thuật Phễu (Infundibular Technique Error Trap)")
    add_body(doc,
        "Trước khi CVS ra đời, kỹ thuật phổ biến là 'kỹ thuật phễu' (nhận diện ống túi mật dựa trên hình ảnh phễu thu hẹp từ cổ túi mật). Strasberg (2008) chứng minh đây là một 'bẫy sai sót' (error trap): khi tình trạng viêm dính nặng làm ngắn hoặc che lấp ống túi mật (hội chứng ống túi mật ẩn – Hidden Cystic Duct), thành ống mật chủ bị kéo thẳng hàng vào cổ túi mật tạo nên một 'phễu giả' (false infundibulum) [2]. Nếu phẫu thuật viên không bóc tách sạch phía sau cổ túi mật mà vội kẹp cắt phần ống thuôn, hậu quả là cắt đứt ngang ống mật chủ kèm tổn thương động mạch gan phải [2]."
    )
    add_figure(doc, os.path.join(ASSET_DIR, 'fig3_error_trap_infundibular.png'),
               "Hình 2. Cơ chế bẫy sai sót nhận thức của kỹ thuật phễu (Hidden Cystic Duct) dẫn đến cắt nhầm ống mật chủ [2].")

    # ---------------------------------------------------------
    # Section 3
    # ---------------------------------------------------------
    add_heading_1(doc, "3. GÓC NHÌN AN TOÀN (CVS): TIÊU CHUẨN, KỸ THUẬT VÀ KIỂM CHỨNG")
    add_heading_2(doc, "3.1. Ba tiêu chuẩn vàng của Strasberg (1995)")
    add_body(doc,
        "CVS không phải là kỹ thuật phẫu tích mà là tiêu chí nhận diện giải phẫu đạt được sau khi phẫu tích. Để tuyên bố đạt CVS trước khi kẹp clip bất kỳ cấu trúc dạng ống nào, phải thỏa mãn đồng thời 3 tiêu chuẩn [1,6,13]:"
    )
    add_bullet(doc, "Tiêu chuẩn 1:", "Tam giác gan-mật được làm sạch hoàn toàn mô mỡ và mô xơ. Cần nhấn mạnh: CVS KHÔNG yêu cầu bóc lộ trực tiếp ống mật chủ hay ống gan chung vì việc cố gắng bóc lộ CBD trong mô viêm làm tăng nguy cơ tổn thương nhiệt và thiếu máu đường mật [1,13].")
    add_bullet(doc, "Tiêu chuẩn 2:", "Phần 1/3 dưới của túi mật phải được tách rời khỏi giường gan để bộc lộ rõ bề mặt trắng ngà của tấm túi mật (cystic plate).")
    add_bullet(doc, "Tiêu chuẩn 3:", "Chỉ còn duy nhất hai cấu trúc dạng ống đi trực tiếp vào túi mật (ống túi mật và động mạch túi mật), tạo thành một 'cửa sổ thông thoáng' nhìn xuyên qua phía sau.")

    add_heading_2(doc, "3.2. Góc nhìn kép (Doublet Photography) và Thang điểm đánh giá CVS")
    add_body(doc,
        "Nhằm khắc phục tính chủ quan khi tự đánh giá CVS, Sanford và Strasberg (2014) đề xuất kỹ thuật chụp ảnh kép (Doublet View) ghi lại cả góc nhìn trước (anterior view) và góc nhìn sau (posterior view – lật phễu túi mật vào trong để quan sát mặt sau tấm túi mật) [3]. Mỗi tiêu chuẩn trong 3 tiêu chí được chấm 0, 1 hoặc 2 điểm (tổng điểm tối đa 6/6; đạt chuẩn khách quan khi ≥ 5/6 điểm) [3]. Việc quan sát từ mặt sau giúp loại trừ hoàn toàn cấu trúc thứ 3 (ống mật phải phụ hoặc động mạch gan phải 'hình bướu sâu bướm') ẩn khuất phía lưng trước khi kẹp clip [3,8]."
    )
    add_figure(doc, os.path.join(ASSET_DIR, 'fig2_cvs_3_criteria.png'),
               "Hình 3. Minh họa 3 tiêu chuẩn vàng CVS trên góc nhìn trước và góc nhìn sau (Doublet View) theo Strasberg & Sanford [1,3].")

    # ---------------------------------------------------------
    # Section 4
    # ---------------------------------------------------------
    add_heading_1(doc, "4. CHIẾN LƯỢC AN TOÀN VÀ XỬ TRÍ KHI KHÔNG ĐẠT CVS (TG18 & WSES 2020)")
    add_heading_2(doc, "4.1. Sáu chiến lược SAGES & 'Intraoperative Time-Out'")
    add_body(doc,
        "Đồng thuận đa hiệp hội do Brunt và cs. công bố trên Annals of Surgery (2020) thiết lập văn hóa an toàn gồm 6 trụ cột: (1) áp dụng CVS thường quy; (2) hiểu rõ các biến thể giải phẫu (ống mật phụ, ống Luschka, ống túi mật đổ song song, động mạch gan phải bất thường); (3) sử dụng rộng rãi chụp đường mật trong mổ (IOC) hoặc huỳnh quang ICG-NIR khi giải phẫu chưa rõ; (4) thực hiện tạm dừng trong mổ ('Intraoperative Time-Out') 30 giây ngay trước khi kẹp clip để cả kíp kiểm tra lại CVS; (5) nhận diện sớm ca nguy cơ cao; và (6) hội chẩn hoặc chuyển phẫu thuật thoát hiểm (Bail-out) kịp thời [6]."
    )

    add_heading_2(doc, "4.2. Quy tắc Dừng và Lựa chọn Phẫu thuật Thoát hiểm (Bail-out Procedures)")
    add_body(doc,
        "Cả Tokyo Guidelines 2018 và Hướng dẫn WSES 2020 về viêm túi mật cấp đều khẳng định: khi vùng tam giác gan-mật bị 'đông cứng' do xơ dính, chảy máu che lấp phẫu trường hoặc không thể đạt CVS sau nỗ lực phẫu tích hợp lý (thường sau 20–30 phút không tiến triển), phẫu thuật viên phải tuân thủ quy tắc dừng ('Stopping rule') và chuyển sang Bail-out [4,5,7]."
    )
    add_figure(doc, os.path.join(ASSET_DIR, 'fig4_tg18_wses_bailout_flowchart.png'),
               "Hình 4. Lưu đồ quyết định trong mổ và các phương án thoát hiểm (Bail-out) khi không đạt CVS theo TG18 và WSES 2020 [4,5,7].")

    add_styled_table(
        doc,
        ["Kỹ thuật Bail-out", "Mô tả kỹ thuật chính", "Ưu điểm lâm sàng", "Hạn chế & Lưu ý thực hành"],
        [
            ["Cắt túi mật bán phần mở cửa sổ (Fenestrating)",
             "Cắt phần tự do túi mật, lấy sạch sỏi, đốt hủy niêm mạc phần phễu lưu lại, khâu lỗ ống túi mật từ bên trong hoặc dẫn lưu.",
             "Tránh tuyệt đối vùng xơ dính cuống gan; giảm tối đa nguy cơ tổn thương BDI.",
             "Tỷ lệ rò mật sau mổ cao hơn (đa số tự lành hoặc xử lý qua ERCP); ít sỏi tái phát hơn."],
            ["Cắt túi mật bán phần tái tạo (Reconstituting)",
             "Cắt phần thân/đáy, lấy sạch sỏi, khâu kín hoặc đóng bằng stapler phần phễu còn lại.",
             "Giảm rõ rệt tỷ lệ rò mật sau mổ so với kỹ thuật mở cửa sổ.",
             "Có nguy cơ hình thành sỏi tái phát trong phần mỏm túi mật còn lại về lâu dài."],
            ["Cắt từ đáy xuống (Fundus-first)",
             "Phẫu tích tách túi mật từ đáy về phía cổ dọc theo giường gan.",
             "Hữu ích khi cổ túi mật dính nhiều giúp tái định hướng mặt phẳng giải phẫu.",
             "Không kéo căng quá mức hoặc bóc sâu xuống dưới đường R4U gây rách mạch/mật cuống gan."],
            ["Chuyển mổ mở / Dẫn lưu túi mật",
             "Mở bụng kiểm soát chảy máu/tổn thương nghi ngờ; hoặc dẫn lưu túi mật (cholecystostomy) ở BN sốc/ASA cao.",
             "Mở rộng không gian cầm máu (mổ mở) hoặc giải áp nhiễm trùng cấp chờ mổ thì hai.",
             "Chuyển mổ mở không đồng nghĩa tự động an toàn nếu vùng rốn gan xơ dính nặng; cân nhắc Subtotal."],
        ],
        [3.6, 4.9, 4.0, 4.4]
    )

    # ---------------------------------------------------------
    # Section 5
    # ---------------------------------------------------------
    add_heading_1(doc, "5. CẬP NHẬT Y VĂN (PUBMED, DỮ LIỆU VIỆT NAM) & CÔNG NGHỆ MỚI")
    add_body(doc,
        "Nghiên cứu đánh giá video kinh điển của Nijssen và cs. (World J Surg, 2015) chỉ ra một khoảng cách đáng báo động giữa nhận thức và thực hành: trong số các ca cắt túi mật có biến chứng, phẫu thuật viên ghi nhận đạt CVS ở 80,0% hồ sơ phẫu thuật, nhưng hội đồng thẩm định video độc lập xác nhận CVS chỉ thực sự đạt trong 10,8% trường hợp, và không một ca nào bị tổn thương đường mật nặng đạt chuẩn CVS (0,0%) [9]."
    )
    add_body(doc,
        "Tại Việt Nam, dữ liệu lâm sàng phản ánh rõ sự phụ thuộc của tỷ lệ đạt CVS vào mức độ viêm cấp: nghiên cứu của Đặng Thanh Sơn và cs. (Tạp chí Y học Việt Nam, 2025) trên 58 ca cắt túi mật nội soi chung ghi nhận tỷ lệ đạt CVS lên tới 96,6% với kết quả tốt đạt 96,6% [12]; trong khi đó, nghiên cứu hồi cứu của Trần Quế Sơn và cs. (Tạp chí Nghiên cứu Y học, 2024) trên 198 bệnh nhân viêm túi mật cấp tại Bệnh viện Bạch Mai cho thấy tỷ lệ đạt CVS là 68,1% (135/198 ca), đồng thời chứng minh hiệu quả của ống hút nội soi trong hỗ trợ bóc tách cùn mô phù nề [11]. Như vậy, gần 1/3 trường hợp viêm túi mật cấp nặng không thể đạt CVS chuẩn và đòi hỏi chỉ định Bail-out hợp lý."
    )
    add_figure(doc, os.path.join(ASSET_DIR, 'fig5_evidence_charts.png'),
               "Hình 5. Khoảng cách giữa ghi nhận hồ sơ và thẩm định video CVS (Nijssen 2015) cùng tỷ lệ đạt CVS trong nghiên cứu Việt Nam [9,11,12].")

    add_body(doc,
        "Về công nghệ hỗ trợ (2022–2025), bên cạnh IOC và huỳnh quang đường mật ICG-NIR [6], trí tuệ nhân tạo (AI) và thị giác máy tính đang mở ra bước tiến mới trong kiểm chứng CVS. Nghiên cứu tiên phong DeepCVS của Mascagni và cs. (Annals of Surgery, 2022) chứng minh mạng học sâu có thể phân đoạn chính xác các cấu trúc giải phẫu tam giác gan-mật và tự động đánh giá 3 tiêu chuẩn CVS [10]. Gần đây, việc công bố bộ dữ liệu chuẩn mở Endoscapes2023 (201 video gán nhãn chi tiết) tiếp tục thúc đẩy các hệ thống cảnh báo vùng an toàn thời gian thực, đặc biệt hữu ích trong đào tạo bác sĩ nội trú Ngoại khoa [10]."
    )

    # Placeholder box for real hospital case
    add_callout(
        doc,
        "KHUNG BỔ SUNG CA LÂM SÀNG THỰC TẾ (DÀNH CHO HỌC VIÊN CHÈN ẢNH NỘI SOI TẠI BỆNH VIỆN)",
        [
            "• Thông tin ca bệnh: [Họ tên viết tắt, tuổi/giới, chẩn đoán theo phân độ TG18, độ khó Parkland trong mổ].",
            "• Ảnh 1 (Chèn tại đây): Góc nhìn ban đầu khi xác định mốc B-SAFE / đường R4U.",
            "• Ảnh 2 (Chèn tại đây): Ảnh Doublet chứng minh đạt CVS (6/6 điểm) hoặc kỹ thuật Bail-out (Subtotal Cholecystectomy) đã thực hiện."
        ],
        fill_hex="F1F5F9", border_hex="D97706", title_color=RGBColor(180, 83, 9)
    )

    # ---------------------------------------------------------
    # Section 6
    # ---------------------------------------------------------
    add_heading_1(doc, "6. KẾT LUẬN VÀ KIẾN NGHỊ THỰC HÀNH SAU ĐẠI HỌC")
    add_bullet(doc, "1. Tuân thủ nghiêm ngặt 3 tiêu chuẩn CVS và góc nhìn kép (Doublet View):", "Là hàng rào bảo vệ hiệu quả nhất trước bẫy sai sót của kỹ thuật phễu và hội chứng ống túi mật ẩn.")
    add_bullet(doc, "2. Định vị B-SAFE và giữ phẫu tích trên đường R4U:", "Tuyệt đối phẫu tích sát thành túi mật và không cố bóc lộ ống mật chủ.")
    add_bullet(doc, "3. Thực hiện 'Intraoperative Time-Out' trước mỗi nhát kẹp clip:", "Kết hợp kiểm chứng ảnh/video để thu hẹp khoảng cách giữa tự đánh giá chủ quan và chuẩn mực thực tế.")
    add_bullet(doc, "4. Chủ động Bail-out khi không đạt CVS:", "Cắt túi mật bán phần (Fenestrating/Reconstituting) hoặc chuyển mổ mở/dẫn lưu kịp thời theo TG18 và WSES 2020 là quyết định an toàn, không phải thất bại phẫu thuật.")

    # ---------------------------------------------------------
    # References (Vancouver)
    # ---------------------------------------------------------
    add_heading_1(doc, "TÀI LIỆU THAM KHẢO (CHUẨN VANCOUVER)")
    refs = [
        "1. Strasberg SM, Hertl M, Soper NJ. An analysis of the problem of biliary injury during laparoscopic cholecystectomy. J Am Coll Surg. 1995;180(1):101-125. PMID: 8000648.",
        "2. Strasberg SM. Error traps and vasculo-biliary injury in laparoscopic and open cholecystectomy. J Hepatobiliary Pancreat Surg. 2008;15(3):284-292. doi:10.1007/s00534-007-1267-9. PMID: 18535766.",
        "3. Sanford DE, Strasberg SM. A simple effective method for generation of a permanent record of the Critical View of Safety during laparoscopic cholecystectomy by intraoperative \"doublet\" photography. J Am Coll Surg. 2014;218(2):170-178. doi:10.1016/j.jamcollsurg.2013.11.003. PMID: 24440064.",
        "4. Wakabayashi G, Iwashita Y, Hibi T, et al. Tokyo Guidelines 2018: surgical management of acute cholecystitis: safe steps in laparoscopic cholecystectomy for acute cholecystitis (with videos). J Hepatobiliary Pancreat Sci. 2018;25(1):73-86. PMID: 29392885.",
        "5. Okamoto K, Suzuki K, Takada T, et al. Tokyo Guidelines 2018: flowchart for the management of acute cholecystitis. J Hepatobiliary Pancreat Sci. 2018;25(1):55-72. PMID: 29392884.",
        "6. Brunt LM, Deziel DJ, Telem DA, et al. Safe Cholecystectomy Multi-society Practice Guideline and State of the Art Consensus Conference on Prevention of Bile Duct Injury During Cholecystectomy. Ann Surg. 2020;272(1):3-23. PMID: 32404658.",
        "7. Pisano M, Allievi N, Gurusamy K, et al. 2020 World Society of Emergency Surgery updated guidelines for the diagnosis and treatment of acute calculus cholecystitis. World J Emerg Surg. 2020;15(1):61. PMID: 33153497; PMCID: PMC7643471.",
        "8. Gupta V, Jain G. Safe laparoscopic cholecystectomy: Adoption of universal culture of safety in cholecystectomy. World J Gastrointest Surg. 2019;11(2):62-84. doi:10.4240/wjgs.v11.i2.62. PMID: 30842813.",
        "9. Nijssen MAJ, Schreinemakers JMJ, Meyer Z, van der Schelling GP, Crolla RMPH, Rijken AM. Complications After Laparoscopic Cholecystectomy: A Video Evaluation Study of Whether the Critical View of Safety was Reached. World J Surg. 2015;39(7):1798-1803. doi:10.1007/s00268-015-2993-9. PMID: 25711485.",
        "10. Mascagni P, Vardazaryan A, Alapatt D, et al. Artificial Intelligence for Surgical Safety: Automatic Assessment of the Critical View of Safety in Laparoscopic Cholecystectomy Using Deep Learning. Ann Surg. 2022;275(5):955-961. doi:10.1097/SLA.0000000000004351. PMID: 33201104.",
        "11. Trần Quế Sơn, Nguyễn Ngọc Hùng, Trần Hiếu Học, Vũ Thị Phương Anh, Lường Văn Quý, Trần Thu Hương. Kết quả phẫu thuật nội soi cắt túi mật do viêm túi mật cấp có sử dụng ống hút nội soi để phẫu tích: Hồi cứu 198 ca bệnh tại Bệnh viện Bạch Mai. Tạp chí Nghiên cứu Y học. 2024;178(5):204-215.",
        "12. Đặng Thanh Sơn, Lương Ngọc Cương, Nguyễn Văn Chung, Dương Hoàng Hải, Nguyễn Văn Tâm. Kết quả phẫu thuật nội soi cắt túi mật có ứng dụng góc nhìn an toàn. Tạp chí Y học Việt Nam. 2025;550(1).",
        "13. Bộ môn Ngoại – Trường Đại học Y Hà Nội & Đại học Y Dược TP.HCM. Giáo trình Bệnh học Ngoại khoa Tiêu hóa – Gan Mật Tụy (Chương trình Sau đại học): Phẫu thuật nội soi cắt túi mật và dự phòng tổn thương đường mật chính."
    ]
    for r in refs:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(2.5)
        p.paragraph_format.left_indent = Cm(0.5)
        p.paragraph_format.first_line_indent = Cm(-0.5)
        p.paragraph_format.line_spacing = 1.1
        rr = p.add_run(r)
        rr.font.name = 'Times New Roman'
        rr.font.size = Pt(10)
        rr.font.color.rgb = SLATE

    doc.save(OUT_DOCX)
    print("Saved Word document successfully:", OUT_DOCX)


if __name__ == '__main__':
    build_word()
