import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

BASE_DIR = r"C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat"
FIG_DIR = os.path.join(BASE_DIR, "figures")
OUT_PATH = os.path.join(BASE_DIR, "Bai_giang_CVS_trong_cat_tui_mat_CK1.pptx")

# Palette
NAVY = RGBColor(15, 41, 66)        # #0F2942
NAVY_DARK = RGBColor(10, 28, 46)
TEAL = RGBColor(13, 148, 136)      # #0D9488
TEAL_LIGHT = RGBColor(204, 251, 241)
TEAL_PALE = RGBColor(240, 253, 250)
AMBER = RGBColor(217, 119, 6)      # #D97706
AMBER_LIGHT = RGBColor(254, 243, 199)
RED = RGBColor(220, 38, 38)        # #DC2626
RED_LIGHT = RGBColor(254, 226, 226)
BLUE = RGBColor(37, 99, 235)       # #2563EB
BLUE_LIGHT = RGBColor(219, 234, 254)
GREEN = RGBColor(22, 163, 74)
GREEN_LIGHT = RGBColor(220, 252, 231)
DARK = RGBColor(30, 41, 59)        # #1E293B
MUTED = RGBColor(100, 116, 139)    # #64748B
BORDER = RGBColor(203, 213, 225)   # #CBD5E1
BG_LIGHT = RGBColor(248, 250, 252) # #F8FAFC
WHITE = RGBColor(255, 255, 255)

FONT = "Segoe UI"
TOTAL_SLIDES = 18


def new_prs():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    return prs


def blank_slide(prs):
    return prs.slides.add_slide(prs.slide_layouts[6])


def add_bg(slide, color=BG_LIGHT):
    bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = color
    bg.line.fill.background()


def add_header_footer(slide, title, subtitle, slide_num):
    add_bg(slide, BG_LIGHT)
    # Top navy bar
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(1.02))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    # Teal accent line
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(1.02), Inches(13.333), Inches(0.06))
    line.fill.solid()
    line.fill.fore_color.rgb = TEAL
    line.line.fill.background()

    # Title
    tb = slide.shapes.add_textbox(Inches(0.55), Inches(0.12), Inches(11.6), Inches(0.52))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    r = p.add_run()
    r.text = title
    r.font.name = FONT
    r.font.size = Pt(23)
    r.font.bold = True
    r.font.color.rgb = WHITE

    # Subtitle
    tb2 = slide.shapes.add_textbox(Inches(0.55), Inches(0.64), Inches(11.6), Inches(0.32))
    tf2 = tb2.text_frame
    p2 = tf2.paragraphs[0]
    r2 = p2.add_run()
    r2.text = subtitle
    r2.font.name = FONT
    r2.font.size = Pt(12)
    r2.font.color.rgb = RGBColor(148, 226, 213)

    # Footer line & text
    fline = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.55), Inches(7.05), Inches(12.23), Inches(0.015))
    fline.fill.solid()
    fline.fill.fore_color.rgb = BORDER
    fline.line.fill.background()

    ftb = slide.shapes.add_textbox(Inches(0.55), Inches(7.1), Inches(9.5), Inches(0.3))
    fp = ftb.text_frame.paragraphs[0]
    fr = fp.add_run()
    fr.text = "CK1 Ngoại Gan Mật Tụy  |  Phẫu trường an toàn (Critical View of Safety – CVS) trong cắt túi mật nội soi"
    fr.font.name = FONT
    fr.font.size = Pt(10)
    fr.font.color.rgb = MUTED

    ntb = slide.shapes.add_textbox(Inches(11.3), Inches(7.1), Inches(1.48), Inches(0.3))
    np = ntb.text_frame.paragraphs[0]
    np.alignment = PP_ALIGN.RIGHT
    nr = np.add_run()
    nr.text = f"{slide_num} / {TOTAL_SLIDES}"
    nr.font.name = FONT
    nr.font.size = Pt(10.5)
    nr.font.bold = True
    nr.font.color.rgb = NAVY


def add_card(slide, left, top, width, height, fill=WHITE, border=BORDER, radius=True):
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if radius else MSO_SHAPE.RECTANGLE
    card = slide.shapes.add_shape(shape_type, Inches(left), Inches(top), Inches(width), Inches(height))
    if radius:
        card.adjustments[0] = 0.04
    card.fill.solid()
    card.fill.fore_color.rgb = fill
    if border:
        card.line.color.rgb = border
        card.line.width = Pt(1.2)
    else:
        card.line.fill.background()
    return card


def add_accent_strip(slide, left, top, height, color=TEAL):
    s = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(left), Inches(top), Inches(0.09), Inches(height))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()


def add_text_block(slide, left, top, width, height, heading=None, heading_color=NAVY,
                   heading_size=15, bullets=None, body_size=13, space_after=6):
    tb = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = tb.text_frame
    tf.word_wrap = True
    first = True
    if heading:
        p = tf.paragraphs[0]
        p.space_after = Pt(6)
        r = p.add_run()
        r.text = heading
        r.font.name = FONT
        r.font.size = Pt(heading_size)
        r.font.bold = True
        r.font.color.rgb = heading_color
        first = False
    if bullets:
        for item in bullets:
            p = tf.paragraphs[0] if first else tf.add_paragraph()
            first = False
            p.space_after = Pt(space_after)
            p.line_spacing = 1.18
            if isinstance(item, tuple):
                lead, rest = item
                r1 = p.add_run()
                r1.text = "• " + lead
                r1.font.name = FONT
                r1.font.size = Pt(body_size)
                r1.font.bold = True
                r1.font.color.rgb = NAVY
                r2 = p.add_run()
                r2.text = rest
                r2.font.name = FONT
                r2.font.size = Pt(body_size)
                r2.font.color.rgb = DARK
            else:
                r = p.add_run()
                r.text = "• " + item if not item.startswith(("1.", "2.", "3.", "4.", "5.", "6.", "→")) else item
                r.font.name = FONT
                r.font.size = Pt(body_size)
                r.font.color.rgb = DARK
    return tb


def add_badge(slide, left, top, width, height, text, fill=TEAL, text_color=WHITE, size=11.5):
    b = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(left), Inches(top), Inches(width), Inches(height))
    b.adjustments[0] = 0.25
    b.fill.solid()
    b.fill.fore_color.rgb = fill
    b.line.fill.background()
    tf = b.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    r.font.name = FONT
    r.font.size = Pt(size)
    r.font.bold = True
    r.font.color.rgb = text_color
    return b


def add_table_styled(slide, left, top, width, height, headers, rows, col_widths, font_size=11.5):
    tbl_shape = slide.shapes.add_table(len(rows) + 1, len(headers), Inches(left), Inches(top), Inches(width), Inches(height))
    tbl = tbl_shape.table
    for idx, cw in enumerate(col_widths):
        tbl.columns[idx].width = Inches(cw)

    # Header
    for j, h in enumerate(headers):
        cell = tbl.cell(0, j)
        cell.fill.solid()
        cell.fill.fore_color.rgb = NAVY
        cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.LEFT
        r = p.add_run()
        r.text = h
        r.font.name = FONT
        r.font.size = Pt(font_size + 0.5)
        r.font.bold = True
        r.font.color.rgb = WHITE

    for i, row in enumerate(rows):
        bg = WHITE if i % 2 == 0 else BG_LIGHT
        for j, val in enumerate(row):
            cell = tbl.cell(i + 1, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = bg
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.LEFT
            r = p.add_run()
            r.text = val
            r.font.name = FONT
            r.font.size = Pt(font_size)
            r.font.bold = (j == 0)
            r.font.color.rgb = NAVY if j == 0 else DARK
    return tbl_shape


def build_pptx():
    prs = new_prs()

    # ==================== SLIDE 1: COVER ====================
    s1 = blank_slide(prs)
    add_bg(s1, NAVY)
    # Left teal vertical panel
    p_left = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(0.45), Inches(7.5))
    p_left.fill.solid()
    p_left.fill.fore_color.rgb = TEAL
    p_left.line.fill.background()

    # Top pill badge
    add_badge(s1, 1.0, 0.95, 5.8, 0.48, "CHƯƠNG TRÌNH CHUYÊN KHOA I – NGOẠI GAN MẬT TỤY", fill=TEAL, size=12)

    tb_t = s1.shapes.add_textbox(Inches(1.0), Inches(1.8), Inches(11.3), Inches(2.4))
    tf = tb_t.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.space_after = Pt(12)
    r = p.add_run()
    r.text = "PHẪU TRƯỜNG AN TOÀN\n(CRITICAL VIEW OF SAFETY – CVS)\nTRONG CẮT TÚI MẬT NỘI SOI"
    r.font.name = FONT
    r.font.size = Pt(36)
    r.font.bold = True
    r.font.color.rgb = WHITE

    tb_sub = s1.shapes.add_textbox(Inches(1.0), Inches(4.5), Inches(11.0), Inches(1.0))
    tf2 = tb_sub.text_frame
    tf2.word_wrap = True
    p2 = tf2.paragraphs[0]
    r2 = p2.add_run()
    r2.text = "Cơ sở giải phẫu • Tiêu chuẩn Strasberg (1995) • Định hướng B-SAFE • Doublet Photography\nChứng cứ PubMed (2020–2025) • Chiến lược cứu nguy (Bail-out) theo TG18 & SAGES"
    r2.font.name = FONT
    r2.font.size = Pt(16)
    r2.font.color.rgb = RGBColor(203, 213, 225)

    # Bottom info card
    add_card(s1, 1.0, 5.85, 11.3, 0.95, fill=NAVY_DARK, border=TEAL)
    tb_b = s1.shapes.add_textbox(Inches(1.25), Inches(6.0), Inches(10.8), Inches(0.65))
    tfb = tb_b.text_frame
    tfb.word_wrap = True
    pb = tfb.paragraphs[0]
    rb = pb.add_run()
    rb.text = "Tài liệu tham khảo chính: Blumgart's Surgery of the Liver, Biliary Tract & Pancreas • Sabiston Textbook of Surgery • Giáo trình Ngoại Gan Mật Tụy • SAGES Safe Cholecystectomy • Tokyo Guidelines 2018 • PubMed"
    rb.font.name = FONT
    rb.font.size = Pt(12)
    rb.font.color.rgb = RGBColor(148, 226, 213)

    # ==================== SLIDE 2: OBJECTIVES ====================
    s2 = blank_slide(prs)
    add_header_footer(s2, "Mục tiêu học tập Chuyên khoa I", "Chuẩn năng lực phẫu thuật viên Ngoại Gan Mật Tụy", 2)

    cards_s2 = [
        ("01", "Dịch tễ & Cơ chế BDI", "Phân tích được tỷ lệ tổn thương đường mật (BDI), cơ chế ảo giác thị giác của kỹ thuật phễu và bảng phân loại Strasberg (A–E).", TEAL),
        ("02", "Giải phẫu & B-SAFE", "Phân biệt Tam giác Calot với Tam giác Gan–Túi mật, Tấm túi mật và vận dụng bộ 5 mốc B-SAFE / đường ranh giới R4U.", BLUE),
        ("03", "Tiêu chuẩn & Thẩm định CVS", "Thực hành đúng 3 tiêu chuẩn bắt buộc của CVS (Strasberg 1995), quy tắc Time-out 5 giây và chụp ảnh 2 mặt Doublet.", AMBER),
        ("04", "Xử trí khó & Bail-out", "Nhận biết điểm dừng (Stopping rules) theo TG18 / SAGES 2020 để lựa chọn phẫu thuật cứu nguy (Cắt bán phần / Mổ mở).", RED),
    ]
    positions = [(0.6, 1.4), (6.8, 1.4), (0.6, 4.2), (6.8, 4.2)]
    for (num, hd, desc, col), (lx, ty) in zip(cards_s2, positions):
        add_card(s2, lx, ty, 5.9, 2.45)
        add_badge(s2, lx + 0.25, ty + 0.28, 0.72, 0.48, num, fill=col, size=15)
        add_text_block(s2, lx + 1.15, ty + 0.28, 4.45, 2.0, heading=hd, heading_color=NAVY,
                       heading_size=16, bullets=[desc], body_size=13.5)

    # ==================== SLIDE 3: EPIDEMIOLOGY ====================
    s3 = blank_slide(prs)
    add_header_footer(s3, "Bối cảnh & Dịch tễ học Tổn thương Đường mật (BDI)", "Tại sao CVS trở thành yêu cầu sống còn trong cắt túi mật nội soi?", 3)

    # 3 big stat cards
    stats = [
        ("0,3% – 1,8%", "Tỷ lệ BDI chung trong LC", "Tăng gấp 3–5 lần so với kỷ nguyên mổ mở kinh điển (0,1–0,2%).", RED, RED_LIGHT),
        ("0,3% – 0,5%", "Tỷ lệ BDI nặng (Major BDI)", "Đòi hỏi phẫu thuật nối mật–ruột phức tạp, nguy cơ hẹp miệng nối & xơ gan mật.", AMBER, AMBER_LIGHT),
        ("> 70% ca BDI", "Do nhận diện nhầm cấu trúc", "Không phải do thiếu khéo léo, mà do 'ảo giác nhận thức thị giác' khi phẫu tích.", TEAL, TEAL_PALE),
    ]
    for idx, (val, lbl, sub, col, bgc) in enumerate(stats):
        x = 0.6 + idx * 4.15
        add_card(s3, x, 1.45, 3.85, 2.35, fill=bgc, border=col)
        tb = s3.shapes.add_textbox(Inches(x + 0.2), Inches(1.62), Inches(3.45), Inches(0.75))
        p = tb.text_frame.paragraphs[0]
        r = p.add_run()
        r.text = val
        r.font.name = FONT
        r.font.size = Pt(30)
        r.font.bold = True
        r.font.color.rgb = col
        add_text_block(s3, x + 0.2, Inches(2.4).inches, 3.45, 1.2, heading=lbl, heading_size=14.5,
                       bullets=[sub], body_size=12.5)

    add_card(s3, 0.6, 4.1, 12.15, 2.65, fill=WHITE, border=NAVY)
    add_accent_strip(s3, 0.6, 4.1, 2.65, NAVY)
    add_text_block(
        s3, 0.95, 4.25, 11.5, 2.35,
        heading="Hậu quả lâm sàng & Gánh nặng chuyên môn (Blumgart / Sabiston)",
        heading_size=15.5,
        bullets=[
            ("Tử vong & Biến chứng nặng: ", "Tăng tỷ lệ tử vong sớm và dài hạn gấp nhiều lần so với cắt túi mật không biến chứng."),
            ("Phát hiện muộn: ", "Chỉ ~25–30% BDI được nhận ra ngay trong mổ; phần lớn phát hiện muộn sau mổ với rò mật, viêm phúc mạc mật hoặc vàng da tắc mật."),
            ("Gánh nặng tái tạo: ", "Phẫu thuật viên gan mật phải thực hiện nối mật–ruột Roux-en-Y, nguy cơ hẹp tái phát 10–20%, nhiễm trùng đường mật tái diễn.")
        ],
        body_size=13
    )

    # ==================== SLIDE 4: VISUAL ILLUSION ====================
    s4 = blank_slide(prs)
    add_header_footer(s4, "Bẫy tâm lý thị giác & Sai lầm của Kỹ thuật Phễu", "Cơ chế gây tổn thương đường mật kinh điển (Strasberg, J Am Coll Surg 1995)", 4)

    add_card(s4, 0.6, 1.4, 5.9, 5.3, fill=RED_LIGHT, border=RED)
    add_text_block(
        s4, 0.85, 1.6, 5.4, 4.9,
        heading="Kỹ thuật Phễu (Infundibular Technique) – Cạm bẫy!",
        heading_color=RED, heading_size=16,
        bullets=[
            ("Nguyên lý cũ: ", "Chỉ bóc tách ngay tại cổ túi mật cho đến khi thấy ống loe hình phễu nối vào túi mật."),
            ("Ảo giác thị giác (Perceptual Illusion): ", "Khi túi mật viêm xơ dính (ống túi mật ngắn/tiêu biến) hoặc kéo phễu lên trên, OMC bị kéo thẳng trục với cổ túi mật."),
            ("Tổn thương kinh điển (Classic Injury): ", "Kẹp cắt nhầm OMC vì tưởng là ống túi mật → Tiếp tục bóc lên trên lại cắt đứt tiếp ống gan chung!"),
            ("Nguy cơ ẩn: ", "Bỏ sót ống gan phân thùy phải lạc chỗ đổ vào cổ/ống túi mật.")
        ],
        body_size=13, space_after=8
    )

    add_card(s4, 6.8, 1.4, 5.95, 5.3, fill=TEAL_PALE, border=TEAL)
    add_text_block(
        s4, 7.05, 1.6, 5.45, 4.9,
        heading="Triết lý của Critical View of Safety (CVS)",
        heading_color=TEAL, heading_size=16,
        bullets=[
            ("Chuyển từ 'hình phễu' sang '3D không gian': ", "Không dựa vào hình dáng nơi ống nối vào cổ túi mật."),
            ("Không tìm kiếm OMC trực tiếp: ", "Tuyệt đối không bóc lộ trần OMC/ống gan chung vì dễ gây thiếu máu và bỏng nhiệt."),
            ("Làm sạch cửa sổ & tách giường gan: ", "Bóc tách 1/3 dưới túi mật khỏi tấm túi mật để khẳng định KHÔNG còn ống nào khác đi vào túi mật."),
            ("Bằng chứng chắc chắn trước khi cắt: ", "Chỉ đặt clip khi cả phẫu thuật viên và phụ mổ đều xác nhận đủ 3/3 tiêu chuẩn CVS.")
        ],
        body_size=13, space_after=8
    )

    # ==================== SLIDE 5: STRASBERG CLASSIFICATION ====================
    s5 = blank_slide(prs)
    add_header_footer(s5, "Phân loại Tổn thương Đường mật theo Strasberg (1995)", "Mở rộng từ Bismuth để bao quát tổn thương đặc thù của phẫu thuật nội soi", 5)

    add_table_styled(
        s5, 0.55, 1.35, 12.23, 5.45,
        ["Phân loại", "Mô tả tổn thương giải phẫu", "Xử trí đặc thù (CK1 Ngoại Gan Mật)"],
        [
            ["Type A", "Rò mật từ mỏm ống túi mật hoặc ống Luschka giường gan; đường mật chính liên tục.", "ERCP cắt cơ vòng + đặt stent đường mật; dẫn lưu biloma qua da."],
            ["Type B", "Tắc/kẹp clip một phần cây đường mật (thường là ống gan phân thùy phải lạc chỗ).", "Theo dõi nếu teo không triệu chứng; PTC nong/stent hoặc nối mật ruột."],
            ["Type C", "Cắt đứt (không thắt) ống gan phân thùy phải lạc chỗ → rò mật khu trú.", "Dẫn lưu kiểm soát nhiễm trùng, chụp PTC; nối mật ruột nhánh lạc chỗ."],
            ["Type D", "Tổn thương thành bên đường mật chính (ống gan chung / OMC).", "Khâu phục hồi trên T-tube (nếu phát hiện sớm) hoặc ERCP đặt stent."],
            ["Type E1", "Cắt đứt/hẹp toàn chu vi ống gan chung, mỏm còn lại cách ngã ba > 2 cm.", "Nối ống gan chung – hỗng tràng Roux-en-Y."],
            ["Type E2", "Cắt đứt/hẹp toàn chu vi ống gan chung, mỏm còn lại cách ngã ba < 2 cm.", "Nối mật–ruột Roux-en-Y mở rộng ống gan trái (Hepp-Couinaud)."],
            ["Type E3", "Tổn thương ngay tại ngã ba đường mật (trần hội lưu còn thông).", "Nối miệng nối rộng vùng hội lưu – hỗng tràng Roux-en-Y."],
            ["Type E4", "Phá hủy hoàn toàn ngã ba, tách rời ống gan phải và ống gan trái.", "Nối riêng từng ống gan / tạo hình hợp lưu vào quai Roux-en-Y."],
            ["Type E5", "Tổn thương đường mật chính (E1–E4) kèm tổn thương ống gan phải lạc chỗ.", "Tạo hình nối cả đường mật chính và nhánh phải lạc chỗ kiểu Roux-en-Y."],
        ],
        [1.35, 5.85, 5.03], font_size=11
    )

    # ==================== SLIDE 6: ANATOMY FIG 1 ====================
    s6 = blank_slide(prs)
    add_header_footer(s6, "Giải phẫu: Tam giác Calot vs. Tam giác Gan–Túi mật & CVS", "Nền tảng giải phẫu phẫu thuật và Tấm túi mật (Cystic Plate)", 6)

    add_card(s6, 0.55, 1.25, 12.23, 5.6, fill=WHITE, border=BORDER)
    s6.shapes.add_picture(os.path.join(FIG_DIR, "fig1_calot_vs_cvs.png"), Inches(0.7), Inches(1.33), width=Inches(11.9))

    # ==================== SLIDE 7: B-SAFE & R4U FIG 2 ====================
    s7 = blank_slide(prs)
    add_header_footer(s7, "Định hướng không gian an toàn B-SAFE & Đường R4U", "Giữ phẫu trường luôn ở trên mặt phẳng ranh giới an toàn", 7)

    add_card(s7, 0.55, 1.25, 8.35, 5.6, fill=WHITE, border=BORDER)
    s7.shapes.add_picture(os.path.join(FIG_DIR, "fig2_bsafe_landmarks.png"), Inches(0.68), Inches(1.55), width=Inches(8.1))

    add_card(s7, 9.1, 1.25, 3.68, 5.6, fill=TEAL_PALE, border=TEAL)
    add_text_block(
        s7, 9.28, 1.42, 3.35, 5.2,
        heading="Ý nghĩa thực hành R4U",
        heading_color=NAVY, heading_size=14.5,
        bullets=[
            ("Đường R4U: ", "Nối từ Rãnh Rouvière (S) → Đáy phân thùy IV (B) → Rãnh dây chằng tròn (F)."),
            ("Quy tắc bất di bất dịch: ", "Mọi phẫu tích tìm cổ túi mật, ống & ĐM túi mật PHẢI nằm PHÍA TRÊN đường R4U."),
            ("Rãnh Rouvière: ", "Có mặt ở 70–85% bệnh nhân; là mốc tin cậy nhất xác định mặt phẳng an toàn."),
            ("Vùng dưới R4U: ", "Chứa OMC, ĐM gan và tĩnh mạch cửa → Vùng cấm bóc tách sâu.")
        ],
        body_size=12, space_after=8
    )

    # ==================== SLIDE 8: ANATOMICAL VARIATIONS ====================
    s8 = blank_slide(prs)
    add_header_footer(s8, "Các biến thể giải phẫu nguy hiểm vùng rốn gan", "Nguyên nhân thường gặp gây BDI khi không đạt chuẩn CVS", 8)

    vars_list = [
        ("1. Ống gan phân thùy phải lạc chỗ (2–5%)",
         "• Ống phân thùy sau phải đổ thấp vào ống gan chung hoặc đổ trực tiếp vào ống túi mật / cổ túi mật.\n"
         "• Rất dễ bị cắt nhầm (Strasberg B/C) nếu không tách 1/3 dưới túi mật khỏi tấm túi mật.",
         RED, RED_LIGHT),
        ("2. Biến thể ống túi mật (18–23%)",
         "• Ống túi mật rất ngắn hoặc tiêu biến do sỏi kẹt (Hội chứng Mirizzi).\n"
         "• Ống túi mật chạy song song dính chặt vào ống gan chung, hoặc đổ thấp/đổ vào ống gan phải.",
         AMBER, AMBER_LIGHT),
        ("3. Bướu Moynihan (Moynihan's Hump)",
         "• Động mạch gan phải uốn cong hình sâu bướm sát cổ túi mật trước khi tách nhánh ĐM túi mật ngắn.\n"
         "• Dễ kẹp cắt nhầm thân ĐM gan phải → thiếu máu gan phải / hoại tử đường mật.",
         BLUE, BLUE_LIGHT),
        ("4. Nhánh động mạch túi mật đôi / phụ (15–20%)",
         "• Nhánh sau có thể ẩn phía sau ống túi mật hoặc xuất phát từ ĐM gan trái/giữa.\n"
         "• Nhấn mạnh bắt buộc phải quan sát cả MẶT TRƯỚC và MẶT SAU trước khi cắt.",
         TEAL, TEAL_PALE),
    ]
    pos8 = [(0.6, 1.4), (6.8, 1.4), (0.6, 4.2), (6.8, 4.2)]
    for (hd, body, col, bgc), (lx, ty) in zip(vars_list, pos8):
        add_card(s8, lx, ty, 5.95, 2.45, fill=bgc, border=col)
        add_text_block(s8, lx + 0.25, ty + 0.22, 5.45, 2.05, heading=hd, heading_color=NAVY,
                       heading_size=15, bullets=[line.lstrip("• ") for line in body.split("\n")], body_size=12.8)

    # ==================== SLIDE 9: 3 CRITERIA OF CVS ====================
    s9 = blank_slide(prs)
    add_header_footer(s9, "3 Tiêu chuẩn Bắt buộc của Critical View of Safety", "Strasberg SM, Hertl M, Soper NJ – J Am Coll Surg 1995 (PMID: 8000648)", 9)

    crit = [
        ("TIÊU CHUẨN 1", "Làm sạch Tam giác Gan – Túi mật",
         "• Toàn bộ mô mỡ, mô xơ và hạch nhỏ trong tam giác gan–túi mật phải được làm sạch hoàn toàn.\n"
         "• Lưu ý: KHÔNG cần và KHÔNG nên bóc lộ trực tiếp OMC hay ống gan chung.",
         TEAL),
        ("TIÊU CHUẨN 2", "Tách 1/3 dưới túi mật khỏi Tấm túi mật",
         "• Giải phóng ít nhất 1/3 dưới túi mật khỏi giường gan, để lộ rõ bề mặt xơ trắng của tấm túi mật (Cystic plate).\n"
         "• Giúp loại trừ hoàn toàn ống gan lạc chỗ ẩn sau cổ túi mật.",
         BLUE),
        ("TIÊU CHUẨN 3", "Chỉ còn DUY NHẤT 2 cấu trúc đi vào túi mật",
         "• Phải khẳng định không hoài nghi chỉ có ống túi mật và động mạch túi mật đi vào túi mật.\n"
         "• Nhìn thấy khoảng trống thông thoáng hoàn toàn phía sau 2 cấu trúc này.",
         RED),
    ]
    for idx, (tag, hd, body, col) in enumerate(crit):
        x = 0.6 + idx * 4.15
        add_card(s9, x, 1.45, 3.85, 4.5, fill=WHITE, border=col)
        add_badge(s9, x + 0.25, 1.7, 1.7, 0.4, tag, fill=col, size=11)
        add_text_block(s9, x + 0.25, 2.3, 3.35, 3.4, heading=hd, heading_color=NAVY,
                       heading_size=15.5, bullets=[l.lstrip("• ") for l in body.split("\n")], body_size=13, space_after=10)

    add_card(s9, 0.6, 6.15, 12.15, 0.72, fill=NAVY, border=None)
    add_text_block(s9, 0.8, 6.26, 11.7, 0.5,
                   bullets=["NGUYÊN TẮC BẤT DI BẤT DỊCH: Phải đạt ĐỦ CẢ 3/3 TIÊU CHUẨN ở cả 2 mặt trước–sau trước khi đặt clip hoặc cắt."],
                   body_size=13)
    # Fix white text on dark card
    for p in s9.shapes[-1].text_frame.paragraphs:
        for r in p.runs:
            r.font.color.rgb = WHITE
            r.font.bold = True

    # ==================== SLIDE 10: SURGICAL TECHNIQUE ====================
    s10 = blank_slide(prs)
    add_header_footer(s10, "Kỹ thuật phẫu tích đạt CVS trong phòng mổ", "Các thao tác chuẩn hóa giúp bộc lộ tam giác gan–túi mật an toàn", 10)

    steps10 = [
        ("1. Kéo phễu đúng hướng (Retraction)",
         "• Đẩy đáy túi mật lên trên & ra ngoài (hướng vai phải).\n"
         "• Kéo phễu (Hartmann) xuống dưới & ra ngoài (lateral–caudal) để mở góc ống túi mật – ống gan chung, tránh kéo thẳng trục với OMC."),
        ("2. Rạch thanh mạc cao & bám sát túi mật",
         "• Bắt đầu rạch lá phúc mạc mặt trước và mặt sau ngay sát thành túi mật, phía trên rãnh Rouvière.\n"
         "• Bóc tách theo nguyên tắc 'đi theo thành túi mật', không đào sâu xuống rốn gan."),
        ("3. An toàn năng lượng nhiệt (Thermal Safety)",
         "• Ưu tiên bóc tách tù bằng kẹp Maryland hoặc đầu hút.\n"
         "• Hạn chế đốt điện đơn cực gần OMC; dùng năng lượng thấp, chạm ngắn để tránh hoại tử nhiệt muộn."),
        ("4. Kiểm tra đối xứng Mặt trước & Mặt sau",
         "• Lật phễu túi mật lên trên và vào trong để làm sạch và quan sát mặt sau tam giác gan–túi mật.\n"
         "• Tách 1/3 dưới túi mật khỏi giường gan trước khi kết luận chỉ có 2 cấu trúc."),
    ]
    pos10 = [(0.6, 1.4), (6.8, 1.4), (0.6, 4.2), (6.8, 4.2)]
    for (hd, body), (lx, ty) in zip(steps10, pos10):
        add_card(s10, lx, ty, 5.95, 2.45, fill=WHITE, border=BORDER)
        add_accent_strip(s10, lx, ty, 2.45, TEAL)
        add_text_block(s10, lx + 0.28, ty + 0.22, 5.45, 2.05, heading=hd, heading_color=NAVY,
                       heading_size=15, bullets=[l.lstrip("• ") for l in body.split("\n")], body_size=12.8)

    # ==================== SLIDE 11: DOUBLET PHOTOGRAPHY ====================
    s11 = blank_slide(prs)
    add_header_footer(s11, "Đánh giá CVS & Chụp ảnh 'Doublet' (Sanford–Strasberg 2014)", "J Am Coll Surg 2014;218(2):170–178 (PMID: 24440064)", 11)

    add_card(s11, 0.6, 1.35, 12.15, 1.5, fill=BLUE_LIGHT, border=BLUE)
    add_text_block(
        s11, 0.85, 1.48, 11.65, 1.25,
        heading="Tại sao một ảnh tĩnh hoặc câu 'đạt CVS' trong hồ sơ là chưa đủ?",
        heading_color=NAVY, heading_size=14.5,
        bullets=[
            ("Phương pháp Doublet Photography: ", "Bắt buộc chụp 2 ảnh trước khi kẹp cắt gồm Ảnh Mặt Trước (Anterior view) và Ảnh Mặt Sau (Posterior view) của tam giác gan–túi mật."),
            ("Ngưỡng đạt chuẩn: ", "Chấm điểm 0–2 cho mỗi tiêu chí (tổng tối đa 6 điểm); CVS đạt chất lượng thuyết phục khi tổng điểm ≥ 5/6 ở cả hai góc nhìn.")
        ],
        body_size=12.5
    )

    add_table_styled(
        s11, 0.6, 3.1, 12.15, 3.6,
        ["Tiêu chí chấm điểm CVS", "0 điểm", "1 điểm", "2 điểm (Đạt chuẩn)"],
        [
            ["1. Làm sạch tam giác gan–túi mật", "Còn nhiều mô mỡ/xơ che lấp hoàn toàn.", "Làm sạch một phần, còn mô che ranh giới.", "Sạch hoàn toàn mô mỡ/xơ; cửa sổ thông thoáng."],
            ["2. Tách 1/3 dưới khỏi tấm túi mật", "Chưa tách khỏi giường gan.", "Tách một phần nhỏ, chưa rõ tấm túi mật.", "1/3 dưới tách rời hoàn toàn, lộ rõ giường gan."],
            ["3. Duy nhất 2 cấu trúc vào túi mật", "Không rõ hoặc thấy > 2 cấu trúc.", "Thấy 2 cấu trúc nhưng chưa tách biệt 2 mặt.", "Rõ duy nhất ống & ĐM túi mật ở cả 2 mặt."]
        ],
        [3.35, 2.8, 2.95, 3.05], font_size=11.5
    )

    # ==================== SLIDE 12: VIDEO, TIMEOUT & AI ====================
    s12 = blank_slide(prs)
    add_header_footer(s12, "Quy tắc Time-out 5 giây, Chuẩn hóa Video & AI trong CVS", "Mascagni P et al., Surg Endosc 2020 (PMID: 31583466)", 12)

    cols12 = [
        ("1. Intraoperative Time-out (5 giây)",
         "• Tạm dừng hoàn toàn thao tác trước khi kẹp clip đầu tiên.\n"
         "• Cả kíp mổ (PTV chính, phụ mổ, người cầm camera) cùng đọc to và xác nhận đủ 3/3 tiêu chuẩn CVS trên màn hình.\n"
         "• Loại bỏ tâm lý vội vàng ở bước cuối.",
         TEAL, TEAL_PALE),
        ("2. Chuẩn hóa Video 5 giây (Mascagni 2020)",
         "• Quay đoạn video ngắn xoay camera quan sát đủ mặt trước – mặt sau tam giác gan–túi mật.\n"
         "• Chứng minh tính khách quan tốt hơn ảnh đơn lẻ trong kiểm định chất lượng ngoại khoa và pháp lý.",
         BLUE, BLUE_LIGHT),
        ("3. Ứng dụng Trí tuệ nhân tạo (AI)",
         "• Các thuật toán thị giác máy tính (DeepCVS) được huấn luyện trên hàng nghìn khung hình chuẩn hóa.\n"
         "• Tự động phân đoạn giải phẫu và cảnh báo thời gian thực nếu phẫu thuật viên định cắt khi chưa đủ 3/3 tiêu chuẩn CVS.",
         NAVY, BG_LIGHT),
    ]
    for idx, (hd, body, col, bgc) in enumerate(cols12):
        x = 0.6 + idx * 4.15
        add_card(s12, x, 1.45, 3.85, 5.2, fill=bgc, border=col)
        add_text_block(s12, x + 0.25, 1.7, 3.35, 4.7, heading=hd, heading_color=NAVY,
                       heading_size=15, bullets=[l.lstrip("• ") for l in body.split("\n")], body_size=13, space_after=10)

    # ==================== SLIDE 13: PUBMED EVIDENCE FIG 4 ====================
    s13 = blank_slide(prs)
    add_header_footer(s13, "Bằng chứng Y văn PubMed: CVS vs. Kỹ thuật Phễu", "Phân tích gộp (Aburayya et al., 2025) & Đồng thuận SAGES (2020)", 13)

    add_card(s13, 0.55, 1.25, 12.23, 4.65, fill=WHITE, border=BORDER)
    s13.shapes.add_picture(os.path.join(FIG_DIR, "fig4_bdi_meta_strasberg.png"), Inches(0.75), Inches(1.32), width=Inches(11.8))

    add_card(s13, 0.55, 6.02, 12.23, 0.9, fill=TEAL_PALE, border=TEAL)
    add_text_block(
        s13, 0.8, 6.1, 11.8, 0.75,
        bullets=[
            ("Strasberg & Brunt (Ann Surg 2017, PMID: 27763898): ", "CVS là phương pháp ưu tiên hàng đầu, nhưng KHÔNG phải duy nhất hợp chuẩn — khi viêm quá nặng, chuyển sang IOC hoặc Bail-out mới là chuẩn mực an toàn.")
        ],
        body_size=12.5
    )

    # ==================== SLIDE 14: SAGES 6 STRATEGIES ====================
    s14 = blank_slide(prs)
    add_header_footer(s14, "6 Chiến lược An toàn của SAGES & Phương tiện hỗ trợ", "Brunt LM et al., Ann Surg 2020 (PMID: 32453186)", 14)

    sages_items = [
        ("1. Áp dụng CVS", "Ưu tiên đạt 3/3 tiêu chuẩn CVS làm phương pháp nhận diện cấu trúc chính."),
        ("2. Intraoperative Time-out", "Tạm dừng kiểm tra lại trước bước kẹp/cắt không thể đảo ngược."),
        ("3. Hiểu biến thể giải phẫu", "Luôn cảnh giác ống gan phải lạc chỗ, Bướu Moynihan, ống túi mật bất thường."),
        ("4. Chẩn đoán hình ảnh trong mổ", "Chụp đường mật trong mổ (IOC) hoặc huỳnh quang ICG khi giải phẫu nghi ngờ."),
        ("5. Nhận diện ca nguy cơ cao", "Viêm cấp độ II–III, xơ teo tam giác Calot, Mirizzi, xơ gan tăng áp cửa."),
        ("6. Bail-out & Hội chẩn", "Chủ động dừng đúng lúc, gọi đồng nghiệp hỗ trợ hoặc thực hiện Bail-out."),
    ]
    for idx, (hd, desc) in enumerate(sages_items):
        col_i = idx % 3
        row_i = idx // 3
        x = 0.6 + col_i * 4.15
        y = 1.4 + row_i * 2.75
        add_card(s14, x, y, 3.85, 2.45, fill=WHITE, border=TEAL if row_i == 0 else BLUE)
        add_text_block(s14, x + 0.22, y + 0.22, 3.4, 2.0, heading=hd, heading_color=NAVY,
                       heading_size=15, bullets=[desc], body_size=13)

    # ==================== SLIDE 15: TG18 BAIL-OUT FLOWCHART FIG 3 ====================
    s15 = blank_slide(prs)
    add_header_footer(s15, "Quy tắc dừng (Stopping Rules) & Lưu đồ Bail-out (TG18)", "Wakabayashi G et al., J Hepatobiliary Pancreat Sci 2018 (PMID: 29095575)", 15)

    add_card(s15, 0.55, 1.25, 12.23, 5.65, fill=WHITE, border=BORDER)
    s15.shapes.add_picture(os.path.join(FIG_DIR, "fig3_bailout_algorithm.png"), Inches(1.1), Inches(1.3), width=Inches(11.1))

    # ==================== SLIDE 16: FENESTRATING VS RECONSTITUTING ====================
    s16 = blank_slide(prs)
    add_header_footer(s16, "Kỹ thuật Bail-out: Cắt túi mật bán phần & Chuyển mổ mở", "So sánh Fenestrating vs. Reconstituting Subtotal Cholecystectomy", 16)

    add_table_styled(
        s16, 0.6, 1.35, 12.15, 4.15,
        ["Tiêu chí so sánh", "Fenestrating (Bán phần MỞ)", "Reconstituting (Bán phần ĐÓNG)"],
        [
            ["Kỹ thuật thực hiện", "Mở túi mật lấy sạch sỏi, cắt phần thành tự do, ĐỂ HỞ phần cổ/phễu bám giường gan (có thể khâu lỗ ống túi mật từ bên trong), đặt dẫn lưu.", "Cắt phần lớn thân/đáy sau khi lấy sạch sỏi, khâu hoặc bấm stapler ĐÓNG KÍN miệng mỏm túi mật còn lại."],
            ["Nguy cơ tổn thương BDI", "Rất thấp (tránh hoàn toàn phẫu tích tam giác Calot đông cứng).", "Rất thấp (tương đương Fenestrating)."],
            ["Rò mật sau mổ", "Cao hơn (~10–18%), đa số tự cầm với dẫn lưu hoặc xử trí qua ERCP.", "Thấp hơn rõ rệt ngay sau mổ."],
            ["Tái phát sỏi / Viêm mỏm", "Rất thấp (không tạo lại khoang túi mật mới).", "Cao hơn (~2–5%), có thể phải mổ cắt mỏm túi mật sau này."]
        ],
        [2.75, 4.7, 4.7], font_size=12
    )

    add_card(s16, 0.6, 5.75, 12.15, 1.05, fill=AMBER_LIGHT, border=AMBER)
    add_text_block(
        s16, 0.85, 5.88, 11.65, 0.85,
        bullets=[
            ("Lưu ý về Chuyển mổ mở (Conversion to Open): ", "Hữu ích khi cần kiểm soát chảy máu hoặc dính phức tạp; tuy nhiên mở bụng KHÔNG tự động làm tam giác Calot dễ bóc tách hơn — nhiều ca vẫn cần cắt bán phần sau khi mở bụng.")
        ],
        body_size=12.5
    )

    # ==================== SLIDE 17: CLINICAL CASE ====================
    s17 = blank_slide(prs)
    add_header_footer(s17, "Thảo luận Ca lâm sàng Chuyên khoa I", "Ứng dụng quyết định lâm sàng khi không thể đạt CVS", 17)

    add_card(s17, 0.6, 1.4, 5.6, 5.3, fill=WHITE, border=NAVY)
    add_accent_strip(s17, 0.6, 1.4, 5.3, NAVY)
    add_text_block(
        s17, 0.88, 1.6, 5.1, 4.9,
        heading="Tình huống lâm sàng",
        heading_color=NAVY, heading_size=16,
        bullets=[
            ("Bệnh nhân: ", "Nam, 64 tuổi, đau hạ sườn phải ngày thứ 5, sốt 38,8°C, BC 17,5 G/L, CRP 160 mg/L."),
            ("Hình ảnh học: ", "Túi mật căng 7 mm, thâm nhiễm mỡ quanh túi mật, sỏi 22 mm kẹt cổ túi mật (Viêm cấp TG18 Độ II)."),
            ("Trong mổ nội soi: ", "Thành túi mật hoại tử từng mảng, tam giác gan–túi mật xơ dày 'đông cứng', dính tá tràng, không thấy rãnh Rouvière. Bóc tách 25 phút vẫn không đạt CVS.")
        ],
        body_size=13, space_after=10
    )

    add_card(s17, 6.5, 1.4, 6.25, 5.3, fill=GREEN_LIGHT, border=GREEN)
    add_text_block(
        s17, 6.75, 1.6, 5.75, 4.9,
        heading="Chiến lược xử trí chuẩn CK1 (TG18 / SAGES)",
        heading_color=RGBColor(20, 83, 45), heading_size=16,
        bullets=[
            ("1. Ngừng bóc tách tam giác Calot: ", "Tuyệt đối không cố đào sâu tìm ống túi mật khi đã có 'frozen Calot' → tránh BDI Strasberg D/E và chảy máu ĐM gan phải."),
            ("2. Hút giảm áp & Mở túi mật: ", "Chọc hút dịch mủ đáy túi mật, mở thành trước lấy sạch viên sỏi 22 mm kẹt vùng cổ."),
            ("3. Chọn Bail-out tối ưu: ", "Thực hiện Cắt túi mật bán phần kiểu Fenestrating (đốt niêm mạc thành sau bám giường gan, đặt dẫn lưu dưới gan); hoặc chuyển mổ mở nếu chảy máu khó cầm.")
        ],
        body_size=13, space_after=10
    )

    # ==================== SLIDE 18: TAKE-HOME & REFERENCES ====================
    s18 = blank_slide(prs)
    add_header_footer(s18, "Thông điệp cốt lõi & Tài liệu tham khảo", "Tổng kết bài giảng Chuyên khoa I Ngoại Gan Mật Tụy", 18)

    add_card(s18, 0.6, 1.35, 5.7, 5.35, fill=NAVY, border=TEAL)
    tb18 = s18.shapes.add_textbox(Inches(0.85), Inches(1.55), Inches(5.2), Inches(4.95))
    tf18 = tb18.text_frame
    tf18.word_wrap = True
    p0 = tf18.paragraphs[0]
    p0.space_after = Pt(10)
    r0 = p0.add_run()
    r0.text = "5 ĐIỂM NHỚ CỐT LÕI (TAKE-HOME)"
    r0.font.name = FONT
    r0.font.size = Pt(16)
    r0.font.bold = True
    r0.font.color.rgb = RGBColor(94, 234, 212)

    takehomes = [
        "1. Đạt đủ 3/3 tiêu chuẩn CVS trước khi kẹp cắt — không cắt theo cảm giác hình phễu.",
        "2. Định vị B-SAFE & luôn phẫu tích phía trên đường R4U (Rãnh Rouvière – Phân thùy IV).",
        "3. Thực hiện 'Time-out 5 giây' và đánh giá cả 2 mặt trước–sau (Doublet ≥ 5/6 điểm).",
        "4. CVS giảm ~64% BDI chung và ~72% BDI nặng (Aburayya 2025, PMID: 39527352).",
        "5. Khi không đạt CVS: Dừng đúng lúc & chọn Bail-out (Cắt bán phần / Chuyển mổ mở)."
    ]
    for th in takehomes:
        p = tf18.add_paragraph()
        p.space_after = Pt(9)
        p.line_spacing = 1.2
        r = p.add_run()
        r.text = th
        r.font.name = FONT
        r.font.size = Pt(13)
        r.font.color.rgb = WHITE

    add_card(s18, 6.55, 1.35, 6.2, 5.35, fill=WHITE, border=BORDER)
    add_text_block(
        s18, 6.8, 1.55, 5.7, 5.0,
        heading="Tài liệu tham khảo chuẩn (PubMed & Giáo trình)",
        heading_color=NAVY, heading_size=14.5,
        bullets=[
            "Strasberg SM et al. J Am Coll Surg 1995;180:101-125 (PMID: 8000648).",
            "Sanford DE, Strasberg SM. J Am Coll Surg 2014;218:170-178 (PMID: 24440064).",
            "Strasberg SM, Brunt LM. Ann Surg 2017;265:464-465 (PMID: 27763898).",
            "Wakabayashi G et al. Tokyo Guidelines 2018. J Hepatobiliary Pancreat Sci 2018;25:73-86 (PMID: 29095575).",
            "Brunt LM et al. SAGES Safe Cholecystectomy Consensus. Ann Surg 2020;272:3-23 (PMID: 32453186).",
            "Mascagni P et al. Surg Endosc 2020;34:2709-2714 (PMID: 31583466).",
            "Aburayya BI et al. Updates Surg 2025 (PMID: 39527352).",
            "Blumgart's Surgery of the Liver, Biliary Tract & Pancreas; Sabiston Textbook of Surgery."
        ],
        body_size=11.3, space_after=5
    )

    prs.save(OUT_PATH)
    print("Saved PPTX:", OUT_PATH)


if __name__ == "__main__":
    build_pptx()
