import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE_DIR = r'C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat-sdh'
ASSET_DIR = os.path.join(BASE_DIR, 'assets')
OUT_PPTX = os.path.join(BASE_DIR, 'CVS_trong_cat_tui_mat_SDH_NgoaiKhoa.pptx')

# Palette
C_NAVY = RGBColor(15, 41, 66)       # #0F2942
C_TEAL = RGBColor(13, 148, 136)     # #0D9488
C_TEAL_BG = RGBColor(240, 253, 250) # #F0FDFA
C_RED = RGBColor(192, 57, 43)       # #C0392B
C_RED_BG = RGBColor(254, 242, 242)  # #FEF2F2
C_AMBER = RGBColor(217, 119, 6)     # #D97706
C_AMBER_BG = RGBColor(255, 251, 235)# #FFFBEB
C_GREEN = RGBColor(30, 132, 73)     # #1E8449
C_GREEN_BG = RGBColor(240, 253, 244)# #F0FDF4
C_SLATE = RGBColor(51, 65, 85)      # #334155
C_MUTED = RGBColor(100, 116, 139)   # #64748B
C_BG = RGBColor(248, 250, 252)      # #F8FAFC
C_WHITE = RGBColor(255, 255, 255)
C_BORDER = RGBColor(203, 213, 225)  # #CBD5E1
C_BLUE = RGBColor(37, 99, 235)      # #2563EB

FONT_NAME = 'Segoe UI'


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_header(slide, title, subtitle=None, badge=None):
    # Top navy bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
    bar.fill.solid()
    bar.fill.fore_color.rgb = C_NAVY
    bar.line.fill.background()

    # Teal accent line
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.05), Inches(13.333), Inches(0.06))
    line.fill.solid()
    line.fill.fore_color.rgb = C_TEAL
    line.line.fill.background()

    # Title text
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.14), Inches(10.4), Inches(0.55))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = title
    p.font.name = FONT_NAME
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = C_WHITE

    if subtitle:
        tb2 = slide.shapes.add_textbox(Inches(0.55), Inches(0.66), Inches(10.8), Inches(0.32))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        tf2.margin_left = tf2.margin_right = tf2.margin_top = tf2.margin_bottom = 0
        p2 = tf2.paragraphs[0]
        p2.text = subtitle
        p2.font.name = FONT_NAME
        p2.font.size = Pt(12)
        p2.font.color.rgb = RGBColor(186, 230, 253)

    if badge:
        b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(11.15), Inches(0.28), Inches(1.7), Inches(0.45))
        b.fill.solid()
        b.fill.fore_color.rgb = C_TEAL
        b.line.fill.background()
        tfb = b.text_frame
        tfb.word_wrap = True
        p = tfb.paragraphs[0]
        p.text = badge
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_NAME
        p.font.size = Pt(11)
        p.font.bold = True
        p.font.color.rgb = C_WHITE


def add_footer(slide, page_num, total_pages=18, ref_note="Sau đại học Ngoại Tổng quát | CVS trong cắt túi mật"):
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(7.12), Inches(10.5), Inches(0.28))
    tf = tb.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.text = ref_note
    p.font.name = FONT_NAME
    p.font.size = Pt(9.5)
    p.font.color.rgb = C_MUTED

    tb_num = slide.shapes.add_textbox(Inches(11.8), Inches(7.12), Inches(1.0), Inches(0.28))
    tfn = tb_num.text_frame
    tfn.margin_left = tfn.margin_right = tfn.margin_top = tfn.margin_bottom = 0
    pn = tfn.paragraphs[0]
    pn.text = f"{page_num} / {total_pages}"
    pn.alignment = PP_ALIGN.RIGHT
    pn.font.name = FONT_NAME
    pn.font.size = Pt(9.5)
    pn.font.bold = True
    pn.font.color.rgb = C_NAVY


def add_card(slide, left, top, width, height, title=None, title_color=C_NAVY, bg_color=C_WHITE, border_color=C_BORDER):
    card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    card.adjustments[0] = 0.03
    card.fill.solid()
    card.fill.fore_color.rgb = bg_color
    card.line.color.rgb = border_color
    card.line.width = Pt(1.25)

    if title:
        tb = slide.shapes.add_textbox(Inches(left + 0.18), Inches(top + 0.12), Inches(width - 0.36), Inches(0.4))
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        p.text = title
        p.font.name = FONT_NAME
        p.font.size = Pt(14.5)
        p.font.bold = True
        p.font.color.rgb = title_color
    return card


def add_bullets(slide, left, top, width, height, items, font_size=12.5, space_after=6, text_color=C_SLATE):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    for idx, item in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        if isinstance(item, tuple):
            lead, body = item
            r1 = p.add_run()
            r1.text = "• " + lead + " "
            r1.font.name = FONT_NAME
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = C_NAVY

            r2 = p.add_run()
            r2.text = body
            r2.font.name = FONT_NAME
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = text_color
        else:
            p.text = "• " + item
            p.font.name = FONT_NAME
            p.font.size = Pt(font_size)
            p.font.color.rgb = text_color
    return tb


def add_placeholder(slide, left, top, width, height, label, hint):
    from pptx.enum.dml import MSO_LINE
    box = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    box.adjustments[0] = 0.04
    box.fill.solid()
    box.fill.fore_color.rgb = RGBColor(241, 245, 249)
    box.line.color.rgb = C_TEAL
    box.line.width = Pt(1.8)
    box.line.dash_style = MSO_LINE.DASH

    tb = slide.shapes.add_textbox(Inches(left + 0.15), Inches(top + height * 0.25), Inches(width - 0.3), Inches(height * 0.55))
    tf = tb.text_frame
    tf.word_wrap = True
    p1 = tf.paragraphs[0]
    p1.text = f"[KHUNG CHÈN ẢNH / VIDEO CA MỔ THỰC TẾ]\n{label}"
    p1.alignment = PP_ALIGN.CENTER
    p1.font.name = FONT_NAME
    p1.font.size = Pt(12)
    p1.font.bold = True
    p1.font.color.rgb = C_NAVY

    p2 = tf.add_paragraph()
    p2.space_before = Pt(6)
    p2.text = hint
    p2.alignment = PP_ALIGN.CENTER
    p2.font.name = FONT_NAME
    p2.font.size = Pt(10.5)
    p2.font.italic = True
    p2.font.color.rgb = C_MUTED


def add_table(slide, left, top, width, height, headers, rows, col_widths=None, font_size=11):
    n_rows = len(rows) + 1
    n_cols = len(headers)
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = shape.table
    if col_widths:
        for i, w in enumerate(col_widths):
            tbl.columns[i].width = Inches(w)

    for c_idx, h in enumerate(headers):
        cell = tbl.cell(0, c_idx)
        cell.fill.solid()
        cell.fill.fore_color.rgb = C_NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.text = h
        p.font.name = FONT_NAME
        p.font.size = Pt(font_size)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

    for r_idx, row in enumerate(rows):
        bg = C_WHITE if r_idx % 2 == 0 else RGBColor(241, 245, 249)
        for c_idx, val in enumerate(row):
            cell = tbl.cell(r_idx + 1, c_idx)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.text = val
            p.font.name = FONT_NAME
            p.font.size = Pt(font_size)
            p.font.bold = (c_idx == 0)
            p.font.color.rgb = C_NAVY if c_idx == 0 else C_SLATE
    return shape


def build_presentation():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    # ---------------------------------------------------------
    # SLIDE 1: Title Slide
    # ---------------------------------------------------------
    s1 = prs.slides.add_slide(blank)
    set_slide_bg(s1, C_NAVY)
    # Decorative teal strip left
    strip = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.32), Inches(7.5))
    strip.fill.solid()
    strip.fill.fore_color.rgb = C_TEAL
    strip.line.fill.background()

    # Badge
    b1 = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(1.1), Inches(5.3), Inches(0.45))
    b1.fill.solid()
    b1.fill.fore_color.rgb = C_TEAL
    b1.line.fill.background()
    p = b1.text_frame.paragraphs[0]
    p.text = "CHUYÊN ĐỀ SAU ĐẠI HỌC NGOẠI TỔNG QUÁT (CKI / THẠC SĨ / NỘI TRÚ)"
    p.alignment = PP_ALIGN.CENTER
    p.font.name = FONT_NAME
    p.font.size = Pt(11)
    p.font.bold = True
    p.font.color.rgb = C_WHITE

    tb = s1.shapes.add_textbox(Inches(0.95), Inches(1.9), Inches(11.4), Inches(2.1))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = "GÓC NHÌN AN TOÀN (CRITICAL VIEW OF SAFETY - CVS)\nTRONG PHẪU THUẬT NỘI SOI CẮT TÚI MẬT"
    p.font.name = FONT_NAME
    p.font.size = Pt(31)
    p.font.bold = True
    p.font.color.rgb = C_WHITE

    tb2 = s1.shapes.add_textbox(Inches(0.95), Inches(4.05), Inches(11.2), Inches(1.1))
    tf2 = tb2.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    p2.text = "Cập nhật từ Tokyo Guidelines (TG18), WSES 2020, Đồng thuận đa hiệp hội SAGES (2020), dữ liệu PubMed & Giáo trình Ngoại khoa Sau đại học"
    p2.font.name = FONT_NAME
    p2.font.size = Pt(15)
    p2.font.color.rgb = RGBColor(186, 230, 253)

    # Bottom info card
    ic = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.95), Inches(5.45), Inches(11.4), Inches(1.25))
    ic.fill.solid()
    ic.fill.fore_color.rgb = RGBColor(23, 55, 88)
    ic.line.color.rgb = C_TEAL
    ic.line.width = Pt(1.2)
    tbi = s1.shapes.add_textbox(Inches(1.2), Inches(5.65), Inches(10.9), Inches(0.9))
    tfi = tbi.text_frame
    tfi.word_wrap = True
    pi = tfi.paragraphs[0]
    pi.text = "Báo cáo viên: [Họ tên học viên / BSNT]   |   Đơn vị: [Bộ môn Ngoại / Khoa Ngoại Gan-Mật / Ngoại Tổng quát]\nNgười hướng dẫn: [Họ tên Giảng viên]   |   Ngày báo cáo: [07/12/2026]"
    pi.font.name = FONT_NAME
    pi.font.size = Pt(13)
    pi.font.color.rgb = C_WHITE

    # ---------------------------------------------------------
    # SLIDE 2: Đặt vấn đề & Mục tiêu
    # ---------------------------------------------------------
    s2 = prs.slides.add_slide(blank)
    set_slide_bg(s2, C_BG)
    add_header(s2, "1. Đặt vấn đề & Mục tiêu chuyên đề",
               "Tại sao Góc nhìn an toàn (CVS) là tiêu chuẩn bắt buộc trong cắt túi mật nội soi?", "Tổng quan")

    # 3 KPI stat boxes
    stats = [
        ("0,15% – 0,5%", "Tần suất tổn thương đường mật chính (BDI) nền trong cắt túi mật nội soi", C_RED),
        ("Lên đến 1,8%", "Tỷ lệ BDI khi viêm túi mật cấp nặng hoặc giải phẫu biến đổi phức tạp", C_AMBER),
        ("10,8% vs 80%", "Khoảng cách giữa thực đạt CVS qua video với hồ sơ ghi nhận (Nijssen 2015)", C_NAVY),
    ]
    for i, (num, desc, col) in enumerate(stats):
        x = 0.55 + i * 4.15
        add_card(s2, x, 1.35, 3.95, 1.55, bg_color=C_WHITE, border_color=col)
        tb = s2.shapes.add_textbox(Inches(x + 0.18), Inches(1.48), Inches(3.6), Inches(0.55))
        p = tb.text_frame.paragraphs[0]
        p.text = num
        p.font.name = FONT_NAME
        p.font.size = Pt(24)
        p.font.bold = True
        p.font.color.rgb = col

        tb2 = s2.shapes.add_textbox(Inches(x + 0.18), Inches(2.08), Inches(3.6), Inches(0.75))
        tf2 = tb2.text_frame
        tf2.word_wrap = True
        p2 = tf2.paragraphs[0]
        p2.text = desc
        p2.font.name = FONT_NAME
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = C_SLATE

    add_card(s2, 0.55, 3.15, 6.0, 3.7, "Hệ lụy nặng nề của tổn thương đường mật chính (BDI)", C_RED, C_RED_BG, C_RED)
    add_bullets(s2, 0.75, 3.68, 5.6, 3.0, [
        ("Biến chứng cấp & mạn:", "Rò mật, viêm phúc mạc mật, áp xe dưới gan, hẹp miệng nối mật–ruột, xơ gan mật thứ phát."),
        ("Tử vong & Chất lượng sống:", "Tăng tỷ lệ tử vong chu phẫu và suy giảm chất lượng sống kéo dài nhiều năm."),
        ("Tổn thương phối hợp mạch–mật:", "Thường đi kèm tổn thương động mạch gan phải (vasculo-biliary injury)."),
        ("Gánh nặng y tế & Pháp lý:", "Phẫu thuật sửa chữa phức tạp tại trung tâm HBP chuyên sâu, tăng chi phí và khiếu kiện."),
    ], font_size=12.5, space_after=8)

    add_card(s2, 6.78, 3.15, 6.0, 3.7, "Mục tiêu bài trình bày (Chuẩn Sau đại học)", C_TEAL, C_TEAL_BG, C_TEAL)
    add_bullets(s2, 6.98, 3.68, 5.6, 3.0, [
        ("1. Giải phẫu & Nhận thức:", "Nắm vững tam giác gan-mật, mốc B-SAFE, đường R4U và cơ chế 'Error Trap' gây cắt nhầm CBD."),
        ("2. Thực hành chuẩn CVS:", "Thực hiện đúng 3 tiêu chuẩn Strasberg (1995) và kỹ thuật góc nhìn kép (Doublet View 2014)."),
        ("3. Chiến lược xử trí ca khó:", "Áp dụng lưu đồ TG18 & WSES 2020 và lựa chọn đúng phẫu thuật thoát hiểm (Bail-out)."),
        ("4. Cập nhật bằng chứng:", "Đánh giá khoảng cách thực hành qua dữ liệu PubMed, Việt Nam và vai trò AI/ICG/IOC."),
    ], font_size=12.5, space_after=8)

    add_footer(s2, 2, ref_note="Nguồn: Strasberg 1995 [1], Brunt 2020 [6], Nijssen 2015 [9]")

    # ---------------------------------------------------------
    # SLIDE 3: Cơ chế tổn thương & Bẫy sai sót (Error Trap)
    # ---------------------------------------------------------
    s3 = prs.slides.add_slide(blank)
    set_slide_bg(s3, C_BG)
    add_header(s3, "2. Cơ chế tổn thương đường mật & Bẫy sai sót (Error Trap)",
               "Tổn thương đường mật chủ yếu do sai lầm nhận thức thị giác (Cognitive Error), không đơn thuần do kỹ năng tay", "Sinh bệnh học")

    add_card(s3, 0.55, 1.28, 12.23, 1.35, "Hội chứng Ống túi mật ẩn (Hidden Cystic Duct) & Bẫy Kỹ thuật Phễu (Strasberg 2008)", C_NAVY)
    add_bullets(s3, 0.75, 1.72, 11.8, 0.85, [
        ("Ảo giác 'Phễu giả' (False Infundibulum):", "Khi viêm xơ che lấp hoặc làm ngắn ống túi mật, thành ống mật chủ (CBD)/ống gan chung bị kéo thẳng hàng vào cổ túi mật."),
        ("Hậu quả kinh điển:", "Phẫu thuật viên tin rằng đang kẹp ống túi mật nhưng thực chất đang kẹp và cắt ngang ống mật chủ ± động mạch gan phải."),
    ], font_size=12, space_after=4)

    s3.shapes.add_picture(os.path.join(ASSET_DIR, 'fig3_error_trap_infundibular.png'),
                          Inches(2.20), Inches(2.74), height=Inches(4.25))
    add_footer(s3, 3, ref_note="Nguồn: Strasberg SM. J Hepatobiliary Pancreat Surg. 2008;15(3):284-292 (PMID: 18535766) [2]")

    # ---------------------------------------------------------
    # SLIDE 4: Giải phẫu ứng dụng, B-SAFE & Đường R4U
    # ---------------------------------------------------------
    s4 = prs.slides.add_slide(blank)
    set_slide_bg(s4, C_BG)
    add_header(s4, "3. Giải phẫu ứng dụng: Tam giác Gan-Mật, B-SAFE & Đường R4U",
               "Định vị mốc giải phẫu cố định giúp không bị 'mất phương hướng' trong vùng viêm dính", "Giải phẫu")

    s4.shapes.add_picture(os.path.join(ASSET_DIR, 'fig1_anatomy_bsafe_r4u.png'),
                          Inches(2.09), Inches(1.24), height=Inches(5.08))

    add_card(s4, 0.55, 6.45, 12.23, 0.58, bg_color=C_AMBER_BG, border_color=C_AMBER)
    tb = s4.shapes.add_textbox(Inches(0.75), Inches(6.54), Inches(11.8), Inches(0.42))
    p = tb.text_frame.paragraphs[0]
    p.text = "NGUYÊN TẮC VÀNG R4U (Gupta & Jain 2019 / TG18): Mọi phẫu tích phải nằm PHÍA TRÊN (cephalad) đường nối Rãnh Rouvière – Đáy hạ phân thùy IV – Khe rốn."
    p.font.name = FONT_NAME
    p.font.size = Pt(11.8)
    p.font.bold = True
    p.font.color.rgb = RGBColor(146, 64, 14)

    add_footer(s4, 4, ref_note="Nguồn: Wakabayashi G et al. TG18 (PMID: 29392885) [4]; Gupta V, Jain G. 2019 (PMID: 30842813) [8]")

    # ---------------------------------------------------------
    # SLIDE 5: Định nghĩa & 3 Tiêu chuẩn Vàng CVS
    # ---------------------------------------------------------
    s5 = prs.slides.add_slide(blank)
    set_slide_bg(s5, C_BG)
    add_header(s5, "4. Định nghĩa & 3 Tiêu chuẩn Vàng của CVS (Strasberg 1995)",
               "CVS là phương pháp nhận diện cấu trúc chắc chắn trước khi kẹp/cắt, KHÔNG phải kỹ thuật phẫu tích", "Tiêu chuẩn")

    cards_cvs = [
        ("Tiêu chuẩn 1: Làm sạch tam giác gan-mật",
         "• Phẫu tích sạch toàn bộ mô mỡ, mô liên kết, mô xơ trong tam giác gan-mật.\n• KHÔNG đòi hỏi phải bóc lộ ống mật chủ (CBD) hay ống gan chung (CHD).",
         C_TEAL, C_TEAL_BG),
        ("Tiêu chuẩn 2: Bộc lộ tấm túi mật (Cystic Plate)",
         "• Bóc tách ít nhất 1/3 dưới túi mật (vùng phễu/thân dưới) tách rời khỏi giường gan.\n• Nhìn thấy rõ bề mặt trắng ngà của tấm túi mật.",
         C_NAVY, C_WHITE),
        ("Tiêu chuẩn 3: Duy nhất 2 cấu trúc đi vào túi mật",
         "• Chỉ còn đúng 2 cấu trúc dạng ống đi trực tiếp vào túi mật (ống túi mật & ĐM túi mật).\n• Tạo được 'cửa sổ thông thoáng' nhìn xuyên qua phía sau.",
         C_GREEN, C_GREEN_BG),
    ]
    for i, (ct, cbody, col, cbg) in enumerate(cards_cvs):
        x = 0.55 + i * 4.15
        add_card(s5, x, 1.32, 3.95, 2.35, ct, col, cbg, col)
        tb = s5.shapes.add_textbox(Inches(x + 0.18), Inches(1.85), Inches(3.6), Inches(1.65))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = cbody
        p.font.name = FONT_NAME
        p.font.size = Pt(12.2)
        p.font.color.rgb = C_SLATE

    add_card(s5, 0.55, 3.88, 12.23, 3.05, "Lưu ý quan trọng từ Giáo trình Ngoại Gan-Mật-Tụy Sau đại học", C_RED, C_WHITE, C_BORDER)
    add_bullets(s5, 0.78, 4.42, 11.8, 2.35, [
        ("Vì sao KHÔNG cố bóc lộ ống mật chủ?", "Trong viêm túi mật cấp/mạn, bóc lộ CBD làm tăng nguy cơ tổn thương nhiệt, thiếu máu nuôi thành ống mật và rách đường mật chính."),
        ("Phân biệt Tam giác gan-mật vs Tam giác Calot:", "Thực hành nội soi ưu tiên ranh giới Tam giác gan-mật (bờ dưới gan – ống gan chung – ống túi mật) để tối ưu độ mở phẫu trường."),
        ("Điều kiện bắt buộc:", "Phải đạt ĐỒNG THỜI cả 3 tiêu chuẩn mới được kết luận đạt CVS; thiếu 1 tiêu chuẩn = KHÔNG đạt CVS."),
    ], font_size=13, space_after=10)

    add_footer(s5, 5, ref_note="Nguồn: Strasberg SM et al. J Am Coll Surg 1995 (PMID: 8000648) [1]; Giáo trình Ngoại khoa Sau đại học [13]")

    # ---------------------------------------------------------
    # SLIDE 6: Kỹ thuật thực hành đạt CVS (6 bước TG18)
    # ---------------------------------------------------------
    s6 = prs.slides.add_slide(blank)
    set_slide_bg(s6, C_BG)
    add_header(s6, "5. Kỹ thuật thực hành tạo lập CVS trong phòng mổ",
               "Chuẩn hóa 6 thao tác phẫu tích an toàn theo Tokyo Guidelines 2018 & Giáo trình Ngoại khoa", "Kỹ thuật")

    steps_6 = [
        ("Bước 1: Kéo bộc lộ đúng trục", "Đáy túi mật kéo lên trên–ngoài (về vai phải BN); cổ/phễu túi mật kéo xuống dưới–ngoài để mở rộng tam giác gan-mật, giữ ống túi mật vuông góc CBD."),
        ("Bước 2: Mở thanh mạc mặt trước & mặt sau", "Dùng móc đốt/kéo rạch lá thanh mạc dọc theo cổ túi mật cả hai mặt (phía bụng và phía lưng), luôn giữ mặt phẳng phẫu tích sát thành túi mật."),
        ("Bước 3: Phẫu tích từ cao xuống thấp", "Bóc tách từ vùng cổ–thân túi mật xuống phía cuống, bộc lộ tấm túi mật 1/3 dưới giường gan trước khi đi sâu vào các cấu trúc ống."),
        ("Bước 4: Dùng ống hút hỗ trợ phẫu tích trong viêm cấp", "Khi mô phù nề, mủn nát: dùng đầu ống hút nội soi vừa hút dịch/máu vừa bóc tách cùn (blunt dissection) giúp giữ phẫu trường sạch và giảm bỏng nhiệt (Trần Quế Sơn 2024)."),
        ("Bước 5: Kiểm soát năng lượng nhiệt", "Hạn chế đốt đơn cực (monopolar) công suất cao gần CBD/tá tràng; ưu tiên bóc tách lạnh hoặc lưỡng cực khi gần cuống gan."),
        ("Bước 6: Xác minh 360° trước khi kẹp Clip", "Kiểm tra lại cả góc nhìn trước và góc nhìn sau (Doublet View) trước khi thực hiện Intraoperative Time-Out."),
    ]
    for idx, (st, sb) in enumerate(steps_6):
        col_i = idx % 2
        row_i = idx // 2
        x = 0.55 + col_i * 6.2
        y = 1.32 + row_i * 1.88
        add_card(s6, x, y, 6.0, 1.72, st, C_TEAL if row_i % 2 == 0 else C_NAVY, C_WHITE, C_BORDER)
        tb = s6.shapes.add_textbox(Inches(x + 0.18), Inches(y + 0.54), Inches(5.65), Inches(1.1))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = sb
        p.font.name = FONT_NAME
        p.font.size = Pt(11.8)
        p.font.color.rgb = C_SLATE

    add_footer(s6, 6, ref_note="Nguồn: Wakabayashi G et al. TG18 [4]; Trần Quế Sơn và cs. 2024 [11]")

    # ---------------------------------------------------------
    # SLIDE 7: Góc nhìn kép Doublet View & Chấm điểm CVS + Placeholder
    # ---------------------------------------------------------
    s7 = prs.slides.add_slide(blank)
    set_slide_bg(s7, C_BG)
    add_header(s7, "6. Góc nhìn kép (Doublet View) & Lưu trữ hồ sơ CVS",
               "Sanford & Strasberg (2014): Kiểm chứng khách quan bằng ảnh chụp trước–sau & thang điểm 6 điểm", "Kiểm chứng")

    s7.shapes.add_picture(os.path.join(ASSET_DIR, 'fig2_cvs_3_criteria.png'),
                          Inches(0.55), Inches(1.45), width=Inches(8.1))

    add_card(s7, 8.85, 1.25, 3.93, 2.7, "Thang điểm CVS (0 – 6 điểm)", C_NAVY, C_WHITE, C_NAVY)
    add_bullets(s7, 9.02, 1.72, 3.6, 2.15, [
        ("Tiêu chí 1 (0–2 điểm):", "Làm sạch tam giác gan-mật (trước & sau)."),
        ("Tiêu chí 2 (0–2 điểm):", "Tách 1/3 dưới khỏi tấm túi mật."),
        ("Tiêu chí 3 (0–2 điểm):", "Chỉ còn đúng 2 cấu trúc vào túi mật."),
        ("Đạt chuẩn:", "≥ 5/6 điểm qua thẩm định ảnh kép (tốt nhất 6/6)."),
    ], font_size=11.2, space_after=5)

    add_placeholder(s7, 8.85, 4.1, 3.93, 2.8,
                    "Ảnh Doublet Nội soi Thực tế (Trước & Sau)",
                    "Chèn ảnh chụp màn hình ca mổ tại BV để đối chiếu trực tiếp với sơ đồ bên trái")

    add_footer(s7, 7, ref_note="Nguồn: Sanford DE, Strasberg SM. J Am Coll Surg. 2014;218(2):170-178 (PMID: 24440064) [3]")

    # ---------------------------------------------------------
    # SLIDE 8: 6 Chiến lược SAGES & Intraoperative Time-Out
    # ---------------------------------------------------------
    s8 = prs.slides.add_slide(blank)
    set_slide_bg(s8, C_BG)
    add_header(s8, "7. Văn hóa An toàn & 'Intraoperative Time-Out'",
               "Đồng thuận đa hiệp hội SAGES / AHPBA / IHPBA / EAES / SSAT (Brunt et al., Ann Surg 2020)", "Guideline")

    strategies = [
        ("1. Áp dụng CVS thường quy", "Là phương pháp chuẩn mực thay thế kỹ thuật phễu (infundibular)."),
        ("2. Hiểu rõ biến thể giải phẫu", "Luôn cảnh giác ống mật phụ, ống túi mật đổ thấp, ĐM gan phải bất thường."),
        ("3. Chỉ định rộng rãi IOC / ICG", "Sử dụng hình ảnh học đường mật khi giải phẫu nghi ngờ hoặc chưa rõ ràng."),
        ("4. Thực hiện Time-Out trong mổ", "DỪNG TẠM THỜI trước khi kẹp clip/cắt để cả kíp xác nhận lại CVS."),
        ("5. Nhận diện tình huống nguy cơ cao", "Viêm xơ teo, hội chứng Mirizzi, chảy máu khó kiểm soát, xơ gan."),
        ("6. Gọi hỗ trợ & Bail-out kịp thời", "Tham vấn đồng nghiệp cao cấp hoặc chuyển cắt bán phần / mổ mở."),
    ]
    for i, (st, sd) in enumerate(strategies):
        col = i % 3
        row = i // 3
        x = 0.55 + col * 4.15
        y = 1.35 + row * 1.85
        is_to = (i == 3)
        add_card(s8, x, y, 3.95, 1.65, st, C_RED if is_to else C_NAVY, C_AMBER_BG if is_to else C_WHITE, C_AMBER if is_to else C_BORDER)
        tb = s8.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.58), Inches(3.62), Inches(0.95))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = sd
        p.font.name = FONT_NAME
        p.font.size = Pt(12)
        p.font.color.rgb = C_SLATE

    add_card(s8, 0.55, 5.15, 12.23, 1.75, "Quy trình 'Intraoperative Time-Out' trước khi kẹp Clip (30 giây quyết định)", C_TEAL, C_TEAL_BG, C_TEAL)
    add_bullets(s8, 0.78, 5.65, 11.8, 1.15, [
        ("Câu hỏi 1:", "Đã đạt đủ 3 tiêu chuẩn CVS trên cả góc nhìn trước và góc nhìn sau chưa?"),
        ("Câu hỏi 2:", "Có mốc B-SAFE nào bất thường hoặc cấu trúc nào đi dưới đường R4U không?"),
        ("Câu hỏi 3:", "Nếu câu trả lời là KHÔNG hoặc CÒN NGHI NGỜ → Dừng ngay, dùng IOC/ICG hoặc chuyển sang chiến lược Bail-out."),
    ], font_size=12, space_after=4)

    add_footer(s8, 8, ref_note="Nguồn: Brunt LM et al. Ann Surg. 2020;272(1):3-23 (PMID: 32404658) [6]")

    # ---------------------------------------------------------
    # SLIDE 9: Biến thể giải phẫu dễ gây nhầm lẫn
    # ---------------------------------------------------------
    s9 = prs.slides.add_slide(blank)
    set_slide_bg(s9, C_BG)
    add_header(s9, "8. Các biến thể giải phẫu nguy hiểm dễ nhầm khi tạo CVS",
               "Nhận biết sớm các biến thể đường mật & mạch máu giúp tránh cắt nhầm cấu trúc thứ 3", "Biến thể")

    headers = ["Nhóm biến thể", "Đặc điểm giải phẫu", "Nguy cơ tai biến khi phẫu tích", "Cách phòng tránh bằng CVS"]
    rows = [
        ["Ống mật phải phụ / Ống phân thùy sau đổ thấp",
         "Ống mật hạ phân thùy VI/VII đổ vào ống gan chung hoặc ngay ống túi mật (~2–5%).",
         "Nhầm là nhánh nhỏ/mô xơ hoặc ống túi mật → kẹp cắt gây rò mật kéo dài hoặc teo gan phân thùy.",
         "Chỉ kẹp cấu trúc nối trực tiếp vào túi mật; tách sạch 1/3 dưới giường gan (lộ tấm túi mật)."],
        ["Ống túi mật ngắn / đổ song song / đổ thấp",
         "Ống túi mật dính sát thành bên CBD trong bao xơ chung (đoạn song song dài).",
         "Tưởng nhầm CBD là ống túi mật hoặc rách thành bên CBD khi bóc tách quá thấp.",
         "Phẫu tích sát cổ túi mật, KHÔNG bóc tách xuống quá sâu dọc CBD (dưới đường R4U)."],
        ["Ống mật Luschka (Subvesical duct)",
         "Các ống mật nhỏ chạy sát giường gan nối trực tiếp vào thành túi mật hoặc nằm nông dưới tấm túi mật.",
         "Rò mật sau mổ từ giường gan dù đã kẹp kỹ ống túi mật.",
         "Bóc đúng lớp giữa thành túi mật và tấm túi mật; kiểm tra kỹ giường gan cuối ca mổ."],
        ["ĐM gan phải 'bướu sâu bướm' (Caterpillar hump)",
         "ĐM gan phải uốn cong sát phễu túi mật trước khi cho nhánh ĐM túi mật ngắn.",
         "Nhầm thân ĐM gan phải là ĐM túi mật → kẹp cắt gây thiếu máu thùy phải / hoại tử đường mật.",
         "Chỉ kẹp động mạch SAU KHI thấy rõ nhánh đi trực tiếp vào thành túi mật (tiêu chuẩn 3)."],
    ]
    add_table(s9, 0.55, 1.32, 12.23, 5.55, headers, rows, col_widths=[2.5, 3.2, 3.2, 3.33], font_size=11.5)

    add_footer(s9, 9, ref_note="Nguồn: Strasberg 2008 [2]; Gupta & Jain 2019 [8]; Giáo trình Ngoại khoa Sau đại học [13]")

    # ---------------------------------------------------------
    # SLIDE 10: Khoảng cách lý thuyết - thực hành (Y văn & Việt Nam)
    # ---------------------------------------------------------
    s10 = prs.slides.add_slide(blank)
    set_slide_bg(s10, C_BG)
    add_header(s10, "9. Bằng chứng Y văn: Khoảng cách Thực hành & Dữ liệu Việt Nam",
               "Phẫu thuật viên thường tự đánh giá đạt CVS cao hơn nhiều so với kiểm chứng video độc lập", "Y văn")

    s10.shapes.add_picture(os.path.join(ASSET_DIR, 'fig5_evidence_charts.png'),
                           Inches(1.51), Inches(1.24), height=Inches(4.42))

    add_card(s10, 0.55, 5.82, 12.23, 1.15, bg_color=C_TEAL_BG, border_color=C_TEAL)
    add_bullets(s10, 0.75, 5.93, 11.8, 0.95, [
        ("Bài học từ Nijssen (2015):", "Trong các ca có biến chứng, 80% hồ sơ ghi đạt CVS nhưng video thực tế chỉ đạt 10,8%; đặc biệt 0% ca tổn thương đường mật nặng đạt chuẩn CVS."),
        ("Thực tiễn Việt Nam:", "Ở ca chung đạt tới 96,6% (Đặng Thanh Sơn 2025), nhưng ở viêm túi mật cấp chỉ đạt 68,1% (Trần Quế Sơn 2024) — gần 1/3 ca viêm nặng cần chuyển Bail-out."),
    ], font_size=11.5, space_after=4)

    add_footer(s10, 10, ref_note="Nguồn: Nijssen MAJ et al. 2015 [9]; Trần Quế Sơn và cs. 2024 [11]; Đặng Thanh Sơn và cs. 2025 [12]")

    # ---------------------------------------------------------
    # SLIDE 11: Phương tiện hỗ trợ hình ảnh (IOC & ICG-NIR)
    # ---------------------------------------------------------
    s11 = prs.slides.add_slide(blank)
    set_slide_bg(s11, C_BG)
    add_header(s11, "10. Phương tiện hỗ trợ khi giải phẫu không rõ ràng (IOC & ICG)",
               "Khuyến cáo từ SAGES Multi-society Consensus (Brunt 2020) & WSES 2020", "Hỗ trợ")

    add_card(s11, 0.55, 1.32, 4.1, 5.55, "Chụp đường mật trong mổ (IOC)", C_NAVY, C_WHITE, C_NAVY)
    add_bullets(s11, 0.72, 1.85, 3.75, 4.8, [
        ("Vai trò:", "Bản đồ giải phẫu đường mật, phát hiện sỏi CBD phối hợp và nhận diện sớm tổn thương nếu lỡ cắt nhầm."),
        ("Hạn chế:", "Đòi hỏi rạch/luồn catheter vào ống túi mật (có thể làm rách nếu viêm mủn), tốn thêm 15–20 phút, phơi nhiễm tia X."),
        ("Khuyến cáo (Brunt 2020):", "Nên sử dụng rộng rãi khi giải phẫu nghi ngờ hoặc ở bệnh nhân có nguy cơ cao tổn thương đường mật."),
    ], font_size=11.8, space_after=10)

    add_card(s11, 4.82, 1.32, 4.1, 5.55, "Huỳnh quang đường mật (ICG-NIR)", C_TEAL, C_TEAL_BG, C_TEAL)
    add_bullets(s11, 4.98, 1.85, 3.75, 4.8, [
        ("Cơ chế:", "Tiêm tĩnh mạch Indocyanine Green (ICG) trước mổ (thường 45–60 phút đến vài giờ); ICG bài tiết qua mật giúp phát sáng đường mật ngoài gan dưới ánh sáng cận hồng ngoại (NIR)."),
        ("Ưu điểm vượt trội:", "Không xâm lấn, không tia X, định hướng thời gian thực ngay trước khi rạch thanh mạc."),
        ("Hạn chế:", "Độ xuyên thấu mô khoảng 5–10 mm → giảm hiệu quả khi thành túi mật quá dày hoặc mỡ tam giác Calot dày."),
    ], font_size=11.8, space_after=10)

    add_placeholder(s11, 9.1, 1.32, 3.68, 5.55,
                    "Ảnh / Video IOC hoặc ICG-NIR Thực tế",
                    "Chèn ảnh chụp đường mật trong mổ (IOC) hoặc hình ảnh phát huỳnh quang ICG định vị ống túi mật & CBD tại phòng mổ")

    add_footer(s11, 11, ref_note="Nguồn: Brunt LM et al. Ann Surg 2020 [6]; Pisano M et al. WSES 2020 [7]")

    # ---------------------------------------------------------
    # SLIDE 12: Lưu đồ quyết định & Quy tắc Dừng (TG18 & WSES 2020)
    # ---------------------------------------------------------
    s12 = prs.slides.add_slide(blank)
    set_slide_bg(s12, C_BG)
    add_header(s12, "11. Lưu đồ xử trí khi KHÔNG đạt CVS (TG18 & WSES 2020)",
               "Chuyển hướng từ 'Cố đạt CVS bằng mọi giá' sang 'Nhận biết giới hạn an toàn và Thoát hiểm kịp thời'", "Lưu đồ")

    s12.shapes.add_picture(os.path.join(ASSET_DIR, 'fig4_tg18_wses_bailout_flowchart.png'),
                           Inches(1.86), Inches(1.22), height=Inches(5.12))

    add_card(s12, 0.55, 6.45, 12.23, 0.58, bg_color=C_RED_BG, border_color=C_RED)
    tb = s12.shapes.add_textbox(Inches(0.75), Inches(6.54), Inches(11.8), Inches(0.42))
    p = tb.text_frame.paragraphs[0]
    p.text = "QUY TẮC DỪNG (Stopping Rule): Viêm xơ cứng 'đông cứng' tam giác Calot, chảy máu che khuất mốc, hoặc không xác định được giải phẫu → DỪNG NGAY phẫu tích cuống."
    p.font.name = FONT_NAME
    p.font.size = Pt(11.6)
    p.font.bold = True
    p.font.color.rgb = C_RED

    add_footer(s12, 12, ref_note="Nguồn: Wakabayashi G et al. TG18 [4]; Okamoto K et al. TG18 [5]; Pisano M et al. WSES 2020 [7]")

    # ---------------------------------------------------------
    # SLIDE 13: Chi tiết các Phẫu thuật Thoát hiểm (Bail-out)
    # ---------------------------------------------------------
    s13 = prs.slides.add_slide(blank)
    set_slide_bg(s13, C_BG)
    add_header(s13, "12. Chi tiết các Phẫu thuật Thoát hiểm (Bail-out Procedures)",
               "Lựa chọn kỹ thuật an toàn theo mức độ tổn thương và thể trạng bệnh nhân", "Bail-out")

    headers_bo = ["Kỹ thuật Bail-out", "Đặc điểm kỹ thuật", "Ưu điểm", "Nhược điểm / Lưu ý"]
    rows_bo = [
        ["Cắt túi mật bán phần mở cửa sổ\n(Fenestrating Subtotal)",
         "Cắt bỏ phần tự do túi mật, lấy sạch sỏi, đốt niêm mạc phần cổ/phễu, khâu đóng lỗ ống túi mật từ bên trong hoặc để mở + dẫn lưu.",
         "Tránh hoàn toàn vùng xơ dính cuống gan; tỷ lệ tổn thương BDI rất thấp.",
         "Tỷ lệ rò mật sau mổ cao hơn (thường tự hết sau đặt dẫn lưu/ERCP); ít tái phát sỏi hơn."],
        ["Cắt túi mật bán phần tái tạo\n(Reconstituting Subtotal)",
         "Cắt phần thân/đáy, lấy sạch sỏi, khâu kín hoặc cắt khâu bằng stapler tạo một túi nhỏ đóng kín ở cổ túi mật.",
         "Giảm rõ rệt tỷ lệ rò mật sau mổ so với nhóm mở cửa sổ.",
         "Nguy cơ hình thành sỏi tái phát trong mỏm túi mật còn lại (~vài % về lâu dài)."],
        ["Cắt từ đáy xuống (Fundus-first)",
         "Bóc túi mật từ đáy xuống cổ khi vùng phễu dính nhẹ–trung bình.",
         "Giúp định hướng lại mặt phẳng giường gan khi phần dưới bị che khuất.",
         "Vẫn có nguy cơ kéo rách/cắt nhầm cấu trúc cuống gan nếu cố đi quá sâu xuống dưới R4U."],
        ["Chuyển mổ mở / Dẫn lưu túi mật",
         "Mở bụng kiểm soát (Open conversion) hoặc dẫn lưu túi mật (Cholecystostomy) ở BN sốc/ASA cao.",
         "Mở rộng thao tác tay/cầm máu (mổ mở) hoặc ổn định hồi sức trước mổ thì hai.",
         "Lưu ý: chuyển mổ mở KHÔNG tự động đảm bảo an toàn nếu vùng rốn gan đã xơ cứng."],
    ]
    add_table(s13, 0.55, 1.3, 8.65, 5.55, headers_bo, rows_bo, col_widths=[2.1, 2.55, 2.0, 2.0], font_size=10.5)

    add_placeholder(s13, 9.38, 1.3, 3.4, 5.55,
                    "Ảnh / Video Cắt túi mật bán phần",
                    "Chèn ảnh thực tế kỹ thuật Subtotal Cholecystectomy (lấy sỏi cổ túi mật / khâu lỗ ống túi mật từ trong)")

    add_footer(s13, 13, ref_note="Nguồn: Pisano M et al. WSES 2020 (PMID: 33153497) [7]; Brunt LM et al. 2020 [6]")

    # ---------------------------------------------------------
    # SLIDE 14: Cập nhật AI & Thị giác máy tính (2022–2025)
    # ---------------------------------------------------------
    s14 = prs.slides.add_slide(blank)
    set_slide_bg(s14, C_BG)
    add_header(s14, "13. Cập nhật Công nghệ 2022–2025: AI & Thị giác máy tính trong CVS",
               "Từ đánh giá chủ quan của phẫu thuật viên sang hỗ trợ kiểm chứng tự động thời gian thực", "Cập nhật")

    add_card(s14, 0.55, 1.35, 6.0, 3.4, "DeepCVS & EndoDigest (Mascagni et al., Ann Surg 2022)", C_NAVY, C_WHITE, C_NAVY)
    add_bullets(s14, 0.75, 1.9, 5.6, 2.75, [
        ("Phân đoạn giải phẫu tự động:", "Mạng học sâu (Deep Learning) nhận diện ống túi mật, ĐM túi mật, giường gan và dụng cụ phẫu thuật."),
        ("Chấm điểm 3 tiêu chuẩn CVS:", "Tự động kiểm tra từng tiêu chí CVS trên khung hình nội soi."),
        ("EndoDigest (2022):", "Tự động trích xuất đoạn video đạt CVS tốt nhất phục vụ kiểm soát chất lượng và lưu hồ sơ."),
    ], font_size=12, space_after=8)

    add_card(s14, 6.78, 1.35, 6.0, 3.4, "Endoscapes2023 & Triển vọng Lâm sàng (2024–2025)", C_TEAL, C_TEAL_BG, C_TEAL)
    add_bullets(s14, 6.98, 1.9, 5.6, 2.75, [
        ("Bộ dữ liệu chuẩn mở Endoscapes:", "Gồm 201 video cắt túi mật nội soi được gán nhãn giải phẫu và đánh giá CVS bởi chuyên gia (Scientific Data 2025)."),
        ("Hỗ trợ thời gian thực:", "Các mô hình mới (như YOLO/Transformer) đạt độ chính xác phát hiện mốc giải phẫu rất cao (mAP tới 98% trong các tổng quan hệ thống 2024–2025)."),
        ("Đào tạo Bác sĩ Nội trú:", "Cảnh báo trực quan vùng an toàn/nguy hiểm (Go/No-Go zones) giúp rút ngắn đường cong học tập."),
    ], font_size=12, space_after=8)

    add_card(s14, 0.55, 4.95, 12.23, 1.9, "Ý nghĩa thực tiễn đối với Phẫu thuật viên trẻ", C_BLUE, C_WHITE, C_BLUE)
    add_bullets(s14, 0.75, 5.45, 11.8, 1.3, [
        ("AI là 'người đồng hành', không thay thế phán đoán lâm sàng:", "Phẫu thuật viên vẫn là người chịu trách nhiệm cuối cùng cho quyết định Intraoperative Time-Out và Bail-out."),
        ("Chuẩn bị cho tương lai:", "Thói quen quay/chụp Doublet View ngay từ giai đoạn nội trú là nền tảng cho kiểm định chất lượng và tích hợp AI phòng mổ."),
    ], font_size=12, space_after=6)

    add_footer(s14, 14, ref_note="Nguồn: Mascagni P et al. Ann Surg. 2022 (PMID: 33201104) [10]; Endoscapes 2025")

    # ---------------------------------------------------------
    # SLIDE 15: Ca lâm sàng minh họa & Thảo luận
    # ---------------------------------------------------------
    s15 = prs.slides.add_slide(blank)
    set_slide_bg(s15, C_BG)
    add_header(s15, "14. Ca lâm sàng minh họa tại Bệnh viện (Khung thảo luận)",
               "Mẫu trình bày ca bệnh thực tế cho buổi giao ban / seminar Sau đại học", "Lâm sàng")

    add_card(s15, 0.55, 1.32, 4.4, 5.55, "Thông tin Ca bệnh (Điền dữ liệu thực tế)", C_NAVY, C_WHITE, C_NAVY)
    add_bullets(s15, 0.72, 1.85, 4.05, 4.85, [
        ("Hành chính & Lý do vào viện:", "[Tuổi, giới, đau hạ sườn phải giờ thứ...]"),
        ("Cận lâm sàng:", "[WBC, CRP, Bilirubin, Siêu âm/CT thành túi mật dày ... mm, sỏi kẹt cổ ...]"),
        ("Chẩn đoán & Phân độ TG18:", "[Viêm túi mật cấp độ I / II / III theo Tokyo Guidelines 2018]"),
        ("Độ khó trong mổ (Parkland):", "[Độ 1–5: dính mạc nối lớn, phù nề tam giác Calot...]"),
        ("Chiến lược xử trí:", "[Đạt CVS 6/6 hay chuyển Bail-out? Thời gian mổ, biến chứng hậu phẫu...]"),
    ], font_size=11.8, space_after=10)

    add_placeholder(s15, 5.15, 1.32, 3.7, 5.55,
                    "Ảnh Nội soi 1: Đánh giá ban đầu / Mốc B-SAFE",
                    "Chèn ảnh lúc mới đưa ống soi vào: đánh giá mức độ viêm dính, nhận diện rãnh Rouvière & đường R4U")

    add_placeholder(s15, 9.05, 1.32, 3.73, 5.55,
                    "Ảnh Nội soi 2: Kết quả Đạt CVS hoặc Bail-out",
                    "Chèn ảnh sau phẫu tích: chứng minh 3 tiêu chuẩn CVS (Doublet) hoặc xử trí Bail-out an toàn")

    add_footer(s15, 15, ref_note="Khung chuẩn bị ca lâm sàng thảo luận học viên Sau đại học")

    # ---------------------------------------------------------
    # SLIDE 16: Checklist thực hành cho BSNT / PTV trẻ
    # ---------------------------------------------------------
    s16 = prs.slides.add_slide(blank)
    set_slide_bg(s16, C_BG)
    add_header(s16, "15. Bảng kiểm An toàn 5 Điểm cho Bác sĩ Nội trú",
               "Thói quen bắt buộc tại phòng mổ trước mỗi nhát kẹp Clip cắt túi mật", "Checklist")

    chk = [
        ("1", "Định vị B-SAFE & Vạch đường R4U tưởng tượng", "Mọi thao tác phẫu tích giữ phía trên đường nối Rãnh Rouvière – Hạ phân thùy IV – Khe rốn."),
        ("2", "Kéo bộc lộ chuẩn & Phẫu tích sát thành túi mật", "Không cố bóc lộ ống mật chủ; mở thanh mạc cả mặt trước và mặt sau vùng cổ túi mật."),
        ("3", "Xác nhận ĐỒNG THỜI 3 tiêu chuẩn CVS", "(1) Sạch tam giác gan-mật, (2) Lộ 1/3 dưới tấm túi mật, (3) Đúng 2 cấu trúc vào túi mật."),
        ("4", "Intraoperative Time-Out & Chụp ảnh Doublet", "Dừng 30 giây, quan sát từ góc nhìn trước và góc nhìn sau, thống nhất cùng phụ mổ trước khi kẹp clip."),
        ("5", "Áp dụng Quy tắc Dừng & Bail-out không do dự", "Nếu sau 20–30 phút phẫu tích tích cực không tiến triển hoặc mất mốc → Hội chẩn / IOC / Cắt bán phần."),
    ]
    for i, (num, title_c, desc_c) in enumerate(chk):
        y = 1.32 + i * 1.12
        add_card(s16, 0.55, y, 12.23, 0.96, bg_color=C_WHITE, border_color=C_TEAL if i < 4 else C_RED)
        circ = s16.shapes.add_shape(MSO_SHAPE.OVAL, Inches(0.75), Inches(y + 0.18), Inches(0.6), Inches(0.6))
        circ.fill.solid()
        circ.fill.fore_color.rgb = C_TEAL if i < 4 else C_RED
        circ.line.fill.background()
        p = circ.text_frame.paragraphs[0]
        p.text = num
        p.alignment = PP_ALIGN.CENTER
        p.font.name = FONT_NAME
        p.font.size = Pt(16)
        p.font.bold = True
        p.font.color.rgb = C_WHITE

        tb = s16.shapes.add_textbox(Inches(1.52), Inches(y + 0.12), Inches(11.0), Inches(0.75))
        tf = tb.text_frame
        tf.word_wrap = True
        p1 = tf.paragraphs[0]
        p1.text = title_c
        p1.font.name = FONT_NAME
        p1.font.size = Pt(13.5)
        p1.font.bold = True
        p1.font.color.rgb = C_NAVY
        p2 = tf.add_paragraph()
        p2.text = desc_c
        p2.font.name = FONT_NAME
        p2.font.size = Pt(11.5)
        p2.font.color.rgb = C_SLATE

    add_footer(s16, 16, ref_note="Tổng hợp theo SAGES 2020 [6], TG18 [4] và WSES 2020 [7]")

    # ---------------------------------------------------------
    # SLIDE 17: Kết luận & Thông điệp cốt lõi
    # ---------------------------------------------------------
    s17 = prs.slides.add_slide(blank)
    set_slide_bg(s17, C_BG)
    add_header(s17, "16. Kết luận & Thông điệp cốt lõi (Take-Home Messages)",
               "Chuẩn hóa tư duy an toàn trong phẫu thuật cắt túi mật nội soi", "Kết luận")

    msgs = [
        ("1. CVS là tiêu chuẩn vàng nhận diện",
         "Không phải kỹ thuật phễu (infundibular). Phải đạt đủ cả 3 tiêu chuẩn Strasberg và kiểm chứng qua góc nhìn kép trước–sau (Doublet View).", C_TEAL, C_TEAL_BG),
        ("2. Mốc B-SAFE & R4U là la bàn phòng mổ",
         "Giữ mọi phẫu tích phía trên đường R4U, sát thành túi mật và không bóc lộ ống mật chủ giúp phòng tránh bẫy 'ống túi mật ẩn'.", C_NAVY, C_WHITE),
        ("3. Cắt túi mật bán phần KHÔNG phải thất bại",
         "Theo TG18 & WSES 2020, biết dừng đúng lúc và chuyển sang Bail-out (nhất là Subtotal Cholecystectomy) là biểu hiện của phẫu thuật viên trưởng thành.", C_RED, C_RED_BG),
        ("4. Thu hẹp khoảng cách bằng đào tạo & công nghệ",
         "Kết hợp Intraoperative Time-Out, lưu trữ video/ảnh Doublet, IOC/ICG và AI giúp biến CVS từ lý thuyết thành thực hành an toàn thực chất.", C_GREEN, C_GREEN_BG),
    ]
    for i, (mt, mb, col, bgc) in enumerate(msgs):
        col_i = i % 2
        row_i = i // 2
        x = 0.55 + col_i * 6.2
        y = 1.4 + row_i * 2.7
        add_card(s17, x, y, 6.0, 2.45, mt, col, bgc, col)
        tb = s17.shapes.add_textbox(Inches(x + 0.2), Inches(y + 0.65), Inches(5.6), Inches(1.65))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = mb
        p.font.name = FONT_NAME
        p.font.size = Pt(13)
        p.font.color.rgb = C_SLATE

    add_footer(s17, 17, ref_note="Chúc các bạn học viên Sau đại học thực hành phẫu thuật an toàn!")

    # ---------------------------------------------------------
    # SLIDE 18: Tài liệu tham khảo (Chuẩn Vancouver)
    # ---------------------------------------------------------
    s18 = prs.slides.add_slide(blank)
    set_slide_bg(s18, C_BG)
    add_header(s18, "17. Tài liệu tham khảo (Chuẩn Vancouver)",
               "Trích dẫn từ PubMed, Hướng dẫn quốc tế (TG18, WSES 2020, SAGES) & Tạp chí/Giáo trình Việt Nam", "Tài liệu")

    refs = [
        "1. Strasberg SM, Hertl M, Soper NJ. An analysis of the problem of biliary injury during laparoscopic cholecystectomy. J Am Coll Surg. 1995;180(1):101-125. PMID: 8000648.",
        "2. Strasberg SM. Error traps and vasculo-biliary injury in laparoscopic and open cholecystectomy. J Hepatobiliary Pancreat Surg. 2008;15(3):284-292. PMID: 18535766.",
        "3. Sanford DE, Strasberg SM. A simple effective method for generation of a permanent record of the Critical View of Safety during laparoscopic cholecystectomy by intraoperative \"doublet\" photography. J Am Coll Surg. 2014;218(2):170-178. PMID: 24440064.",
        "4. Wakabayashi G, Iwashita Y, Hibi T, et al. Tokyo Guidelines 2018: surgical management of acute cholecystitis: safe steps in laparoscopic cholecystectomy for acute cholecystitis. J Hepatobiliary Pancreat Sci. 2018;25(1):73-86. PMID: 29392885.",
        "5. Okamoto K, Suzuki K, Takada T, et al. Tokyo Guidelines 2018: flowchart for the management of acute cholecystitis. J Hepatobiliary Pancreat Sci. 2018;25(1):55-72. PMID: 29392884.",
        "6. Brunt LM, Deziel DJ, Telem DA, et al. Safe Cholecystectomy Multi-society Practice Guideline and State of the Art Consensus Conference on Prevention of Bile Duct Injury During Cholecystectomy. Ann Surg. 2020;272(1):3-23. PMID: 32404658.",
        "7. Pisano M, Allievi N, Gurusamy K, et al. 2020 World Society of Emergency Surgery updated guidelines for the diagnosis and treatment of acute calculus cholecystitis. World J Emerg Surg. 2020;15(1):61. PMID: 33153497.",
        "8. Gupta V, Jain G. Safe laparoscopic cholecystectomy: Adoption of universal culture of safety in cholecystectomy. World J Gastrointest Surg. 2019;11(2):62-84. PMID: 30842813.",
        "9. Nijssen MAJ, Schreinemakers JMJ, Meyer Z, et al. Complications After Laparoscopic Cholecystectomy: A Video Evaluation Study of Whether the Critical View of Safety was Reached. World J Surg. 2015;39(7):1798-1803. PMID: 25711485.",
        "10. Mascagni P, Vardazaryan A, Alapatt D, et al. Artificial Intelligence for Surgical Safety: Automatic Assessment of the Critical View of Safety in Laparoscopic Cholecystectomy Using Deep Learning. Ann Surg. 2022;275(5):955-961. PMID: 33201104.",
        "11. Trần Quế Sơn, Nguyễn Ngọc Hùng, Trần Hiếu Học và cs. Kết quả phẫu thuật nội soi cắt túi mật do viêm túi mật cấp có sử dụng ống hút nội soi để phẫu tích: Hồi cứu 198 ca bệnh tại BV Bạch Mai. Tạp chí Nghiên cứu Y học. 2024;178(5):204-215.",
        "12. Đặng Thanh Sơn, Lương Ngọc Cương, Nguyễn Văn Chung và cs. Kết quả phẫu thuật nội soi cắt túi mật có ứng dụng góc nhìn an toàn. Tạp chí Y học Việt Nam. 2025;550(1).",
        "13. Bộ môn Ngoại - ĐH Y Hà Nội & ĐH Y Dược TP.HCM. Bệnh học Ngoại khoa Tiêu hóa – Gan Mật Tụy (Chương trình Sau đại học): Cắt túi mật nội soi & Dự phòng tổn thương đường mật chính."
    ]
    add_card(s18, 0.55, 1.25, 12.23, 5.75, bg_color=C_WHITE, border_color=C_BORDER)
    tb = s18.shapes.add_textbox(Inches(0.75), Inches(1.36), Inches(11.83), Inches(5.55))
    tf = tb.text_frame
    tf.word_wrap = True
    for i, r in enumerate(refs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = r
        p.space_after = Pt(3.2)
        p.font.name = FONT_NAME
        p.font.size = Pt(9.8)
        p.font.color.rgb = C_SLATE

    add_footer(s18, 18, ref_note="Trích dẫn chuẩn Vancouver")

    prs.save(OUT_PPTX)
    print("Saved PowerPoint successfully:", OUT_PPTX)


if __name__ == '__main__':
    build_presentation()
