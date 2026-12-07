import os
os.environ['MPLCONFIGDIR'] = r'C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat-sdh\mpl_cache'
os.makedirs(os.environ['MPLCONFIGDIR'], exist_ok=True)

import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.patches as patches
import matplotlib.transforms as mtransforms
from matplotlib.path import Path

OUT_DIR = r'C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat-sdh\assets'
os.makedirs(OUT_DIR, exist_ok=True)

plt.rcParams['font.sans-serif'] = ['Segoe UI', 'DejaVu Sans', 'Arial']
plt.rcParams['axes.unicode_minus'] = False

NAVY = '#0F2942'
TEAL = '#0D9488'
TEAL_LIGHT = '#CCFBF1'
RED = '#C0392B'
RED_LIGHT = '#FADBD8'
AMBER = '#D97706'
AMBER_LIGHT = '#FEF3C7'
GREEN = '#1E8449'
GREEN_LIGHT = '#D5F5E3'
SLATE = '#334155'
BILE_GREEN = '#2E7D32'
GB_GREEN = '#4F8A4B'
ARTERY_RED = '#C62828'
PLATE_WHITE = '#E2E8F0'


def draw_bezier_poly(ax, pts, codes, facecolor, edgecolor='none', lw=1.5, alpha=1.0, zorder=2):
    path = Path(pts, codes)
    patch = patches.PathPatch(path, facecolor=facecolor, edgecolor=edgecolor, lw=lw, alpha=alpha, zorder=zorder)
    ax.add_patch(patch)
    return patch


# ==========================================
# FIG 1: B-SAFE, R4U Line, Hepatocystic vs Calot
# ==========================================
def make_fig1():
    fig, ax = plt.subplots(figsize=(10.5, 5.8), dpi=300)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 5.8)
    ax.axis('off')
    fig.patch.set_facecolor('white')

    ax.text(5.25, 5.5, "Mốc giải phẫu B-SAFE, Đường R4U & Tam giác Gan-Mật",
            ha='center', va='center', fontsize=14, fontweight='bold', color=NAVY)

    # Liver inferior surface
    liver_pts = [
        (0.6, 3.0), (0.8, 4.9), (3.3, 5.1), (5.8, 4.8), (6.1, 3.3),
        (5.2, 2.7), (3.5, 2.9), (2.2, 2.6), (0.6, 3.0)
    ]
    liver = patches.Polygon(liver_pts, closed=True, facecolor='#B86B5E', edgecolor='#7E3F35', lw=2, alpha=0.88, zorder=1)
    ax.add_patch(liver)

    # Umbilical fissure (F / U)
    ax.plot([4.6, 4.75], [4.95, 3.1], color='#6E2C23', lw=4, zorder=2)
    ax.text(4.88, 4.5, "Khe rốn\n(Umbilical\nFissure - U/F)", fontsize=8.3, fontweight='bold', color='white', zorder=5)

    ax.text(3.75, 4.0, "Hạ phân thùy\nIVb (4)", fontsize=9, fontweight='bold', color='white', ha='center', zorder=5)
    # Gallbladder retracted upward/lateral (smooth closed polygon/ellipse)
    gb = patches.FancyBboxPatch((1.35, 3.55), 1.05, 1.2, boxstyle='round,pad=0.22,rounding_size=0.55',
                                fc=GB_GREEN, ec='#1B5E20', lw=2, zorder=3)
    # Rotate gallbladder slightly around its neck
    t_gb = mtransforms.Affine2D().rotate_deg_around(2.2, 3.6, 22) + ax.transData
    gb.set_transform(t_gb)
    ax.add_patch(gb)
    ax.text(1.72, 4.25, "Túi mật\n(kéo lên\ntrên-ngoài)", fontsize=8.0, fontweight='bold', color='white', ha='center', va='center', zorder=5)
    ax.text(1.05, 4.65, "Hạ phân\nthùy V", fontsize=8.5, fontweight='bold', color='white', ha='center', zorder=5)

    # Rouviere's sulcus (R / S)
    sulcus = patches.Polygon([(1.3, 2.95), (2.35, 3.1), (2.25, 2.82), (1.25, 2.72)],
                             closed=True, facecolor='#64271E', edgecolor='#4A1B14', lw=1.2, zorder=2)
    ax.add_patch(sulcus)
    ax.annotate("Rãnh Rouvière\n(R / S)", xy=(1.75, 2.85), xytext=(0.45, 2.15),
                fontsize=8.5, fontweight='bold', color=NAVY,
                arrowprops=dict(arrowstyle='->', color=NAVY, lw=1.3), zorder=6)

    # Bile ducts (CHD, CBD, Cystic Duct)
    ax.plot([3.55, 3.55], [3.35, 0.75], color=BILE_GREEN, lw=9, solid_capstyle='round', zorder=3)
    ax.plot([3.55, 3.55], [3.35, 0.75], color='#81C784', lw=3, solid_capstyle='round', zorder=3.1)
    ax.plot([3.55, 4.1], [3.35, 3.65], color=BILE_GREEN, lw=6, solid_capstyle='round', zorder=3)
    ax.plot([3.55, 3.0], [3.35, 3.6], color=BILE_GREEN, lw=6, solid_capstyle='round', zorder=3)
    ax.plot([2.28, 2.85, 3.55], [3.48, 3.15, 2.35], color=BILE_GREEN, lw=5.5, solid_capstyle='round', zorder=3)
    ax.text(2.7, 3.03, "Ống túi mật", fontsize=8, fontweight='bold', color=BILE_GREEN, rotation=-32,
            bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.88), zorder=6)

    # Hepatic artery & Cystic artery
    ax.plot([4.05, 3.85, 3.25], [0.75, 2.45, 3.3], color=ARTERY_RED, lw=4, solid_capstyle='round', zorder=4)
    ax.plot([3.45, 2.55], [3.05, 3.55], color=ARTERY_RED, lw=2.8, solid_capstyle='round', zorder=4)
    ax.text(2.9, 3.58, "ĐM túi mật", fontsize=8, fontweight='bold', color=ARTERY_RED,
            bbox=dict(boxstyle='round,pad=0.12', fc='white', ec='none', alpha=0.88), zorder=6)

    # R4U Line
    ax.plot([1.2, 5.1], [2.85, 3.15], color='#F59E0B', lw=3, ls='--', zorder=7)
    ax.text(5.15, 3.18, "Đường R4U", fontsize=9.2, fontweight='bold', color='#B45309',
            bbox=dict(boxstyle='round,pad=0.2', fc=AMBER_LIGHT, ec='#D97706', lw=1), zorder=8)

    # Safe zone vs Danger zone badges
    ax.add_patch(patches.FancyBboxPatch((0.35, 3.3), 1.0, 0.42, boxstyle='round,pad=0.08',
                                        fc=TEAL_LIGHT, ec=TEAL, lw=1.2, zorder=7))
    ax.text(0.85, 3.51, "VÙNG AN TOÀN\n(Trên R4U)", fontsize=7.5, fontweight='bold', color=TEAL, ha='center', va='center', zorder=8)

    ax.add_patch(patches.FancyBboxPatch((0.35, 1.3), 1.65, 0.55, boxstyle='round,pad=0.08',
                                        fc=RED_LIGHT, ec=RED, lw=1.2, zorder=7))
    ax.text(1.17, 1.57, "VÙNG NGUY HIỂM\n(Dưới R4U: CBD, ĐM gan)", fontsize=7.5, fontweight='bold', color=RED, ha='center', va='center', zorder=8)

    # Duodenum (E)
    duod = patches.Arc((4.3, 1.15), 2.2, 1.3, angle=0, theta1=-70, theta2=110, color='#D9A066', lw=14, zorder=2)
    ax.add_patch(duod)
    ax.text(4.85, 1.25, "Tá tràng (E)\n(Enteric)", fontsize=8.3, fontweight='bold', color='#7C4A1E', zorder=5)

    ax.text(2.75, 1.5, "Ống mật chủ\n(CBD - B)", fontsize=8.2, fontweight='bold', color=BILE_GREEN, ha='center',
            bbox=dict(boxstyle='round,pad=0.15', fc='white', ec='none', alpha=0.88), zorder=6)
    ax.text(4.15, 2.25, "ĐM gan (A)", fontsize=8.2, fontweight='bold', color=ARTERY_RED, zorder=6)

    # Right Panel: B-SAFE & Triangles Cards
    card1 = patches.FancyBboxPatch((6.35, 2.75), 3.9, 2.45, boxstyle='round,pad=0.12',
                                   fc='#F8FAFC', ec=NAVY, lw=1.5)
    ax.add_patch(card1)
    ax.text(8.3, 5.0, "Quy tắc định vị B-SAFE (TG18)", fontsize=10.5, fontweight='bold', color=NAVY, ha='center')
    bsafe_items = [
        ("B", "Bile duct: Ống mật chủ / ống gan chung"),
        ("S", "Sulcus of Rouvière & Hạ phân thùy IV"),
        ("A", "Artery: Mạch đập ĐM gan riêng / ĐM gan phải"),
        ("F", "Fissure: Khe rốn (Umbilical Fissure)"),
        ("E", "Enteric: Tá tràng, đại tràng, hang vị"),
    ]
    y_pos = 4.62
    for letter, desc in bsafe_items:
        ax.add_patch(patches.Circle((6.65, y_pos), 0.14, fc=TEAL, ec='none'))
        ax.text(6.65, y_pos, letter, fontsize=9, fontweight='bold', color='white', ha='center', va='center')
        ax.text(6.9, y_pos, desc, fontsize=8.2, color=SLATE, va='center')
        y_pos -= 0.42

    card2 = patches.FancyBboxPatch((6.35, 0.35), 3.9, 2.15, boxstyle='round,pad=0.12',
                                   fc='#F0FDFA', ec=TEAL, lw=1.5)
    ax.add_patch(card2)
    ax.text(8.3, 2.3, "Tam giác Calot vs Tam giác Gan-Mật", fontsize=10, fontweight='bold', color=TEAL, ha='center')
    ax.text(6.55, 1.92, "• Tam giác Calot kinh điển:", fontsize=8.5, fontweight='bold', color=NAVY)
    ax.text(6.65, 1.58, "Trên: ĐM túi mật | Trong: Ống gan chung | Dưới: Ống túi mật", fontsize=7.7, color=SLATE)
    ax.text(6.55, 1.18, "• Tam giác Gan-Mật (Hepatocystic - ưu tiên dùng):", fontsize=8.5, fontweight='bold', color=NAVY)
    ax.text(6.65, 0.72, "Trên: Bờ dưới gan (giường gan)\nTrong: Ống gan chung | Ngoài: Ống túi mật & cổ túi mật", fontsize=7.7, color=SLATE)

    plt.tight_layout(pad=0.3)
    plt.savefig(os.path.join(OUT_DIR, 'fig1_anatomy_bsafe_r4u.png'), dpi=300)
    plt.close(fig)


# ==========================================
# FIG 2: 3 Criteria of CVS & Doublet View
# ==========================================
def make_fig2():
    fig, ax = plt.subplots(figsize=(10.5, 5.4), dpi=300)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 5.4)
    ax.axis('off')
    fig.patch.set_facecolor('white')

    ax.text(5.25, 5.12, "3 Tiêu chuẩn Vàng CVS (Strasberg 1995) & Góc nhìn Kép (Doublet View)",
            ha='center', va='center', fontsize=13.5, fontweight='bold', color=NAVY)

    # Panel 1: Anterior View (left)
    p1 = patches.FancyBboxPatch((0.25, 0.35), 4.85, 4.4, boxstyle='round,pad=0.1',
                                fc='#F8FAFC', ec=TEAL, lw=1.8)
    ax.add_patch(p1)
    ax.text(2.67, 4.52, "1. Góc nhìn TRƯỚC (Anterior View)", fontsize=11, fontweight='bold', color=TEAL, ha='center')

    liver1 = patches.Polygon([(0.7, 3.2), (1.0, 4.25), (3.4, 4.25), (3.8, 3.2), (2.7, 2.95), (1.2, 2.95)],
                             closed=True, facecolor='#B86B5E', edgecolor='#7E3F35', lw=1.5)
    ax.add_patch(liver1)
    plate = patches.Polygon([(1.45, 3.0), (2.3, 3.65), (2.6, 3.25), (1.85, 2.88)],
                            closed=True, facecolor=PLATE_WHITE, edgecolor='#94A3B8', lw=1.2, ls='--')
    ax.add_patch(plate)
    ax.text(2.1, 3.25, "Cystic\nPlate", fontsize=7.5, fontweight='bold', color=SLATE, ha='center', va='center')

    gb1 = patches.Polygon([(0.95, 3.6), (1.6, 4.15), (2.05, 3.75), (1.5, 3.05), (1.0, 3.15)],
                          closed=True, facecolor=GB_GREEN, edgecolor='#1B5E20', lw=1.8)
    ax.add_patch(gb1)
    ax.text(1.48, 3.68, "Túi mật\n(1/3 dưới\ntách rời)", fontsize=7.5, fontweight='bold', color='white', ha='center', va='center')

    window = patches.Polygon([(1.92, 2.75), (2.88, 2.75), (2.88, 2.12), (1.92, 2.12)],
                             closed=True, facecolor='#DBEAFE', edgecolor='#2563EB', lw=1.2, ls=':', alpha=0.85)
    ax.add_patch(window)
    ax.text(2.40, 2.43, "Cửa sổ\nthông thoáng", fontsize=7.4, fontweight='bold', color='#1D4ED8', ha='center', va='center')

    ax.plot([3.25, 3.25], [3.1, 1.65], color=BILE_GREEN, lw=7, alpha=0.55, solid_capstyle='round')
    ax.text(3.45, 2.0, "CBD/CHD\n(Không cần\nbóc lộ)", fontsize=7.5, color=BILE_GREEN, fontweight='bold')

    ax.plot([1.45, 2.35, 3.25], [3.08, 2.02, 1.95], color=BILE_GREEN, lw=5, solid_capstyle='round')
    ax.plot([1.55, 2.35, 3.05], [3.15, 2.82, 2.75], color=ARTERY_RED, lw=3.2, solid_capstyle='round')

    badges = [
        (0.50, 1.45, "1", "Làm sạch hoàn toàn mô mỡ & mô xơ trong tam giác gan-mật."),
        (0.50, 1.00, "2", "Tách 1/3 dưới túi mật khỏi giường gan, lộ tấm túi mật."),
        (0.50, 0.58, "3", "Chỉ còn đúng 2 cấu trúc (ống & ĐM túi mật) đi vào túi mật."),
    ]
    for bx, by, num, txt in badges:
        ax.add_patch(patches.Circle((bx + 0.08, by), 0.12, fc=TEAL, ec='none'))
        ax.text(bx + 0.08, by, num, fontsize=8.5, fontweight='bold', color='white', ha='center', va='center')
        ax.text(bx + 0.28, by, txt, fontsize=8.0, color=NAVY, va='center')

    # Panel 2: Posterior View (right)
    p2 = patches.FancyBboxPatch((5.4, 0.35), 4.85, 4.4, boxstyle='round,pad=0.1',
                                fc='#F0FDFA', ec=NAVY, lw=1.8)
    ax.add_patch(p2)
    ax.text(7.82, 4.52, "2. Góc nhìn SAU (Posterior View - Doublet)", fontsize=11, fontweight='bold', color=NAVY, ha='center')

    liver2 = patches.Polygon([(6.2, 3.15), (6.5, 4.2), (9.4, 4.2), (9.7, 3.1), (8.2, 2.9), (6.4, 2.9)],
                             closed=True, facecolor='#B86B5E', edgecolor='#7E3F35', lw=1.5)
    ax.add_patch(liver2)
    plate2 = patches.Polygon([(7.1, 3.0), (8.15, 3.75), (8.7, 3.25), (7.6, 2.82)],
                             closed=True, facecolor=PLATE_WHITE, edgecolor='#64748B', lw=1.5)
    ax.add_patch(plate2)
    ax.text(7.95, 3.25, "Mặt sau giường gan\n(Cystic plate rõ nét)", fontsize=7.8, fontweight='bold', color=SLATE, ha='center', va='center')

    gb2 = patches.Polygon([(5.9, 3.45), (6.55, 4.15), (7.25, 3.75), (6.8, 2.95), (6.1, 3.0)],
                          closed=True, facecolor='#3D7A39', edgecolor='#1B5E20', lw=1.8)
    ax.add_patch(gb2)
    ax.text(6.6, 3.55, "Mặt sau\ntúi mật", fontsize=7.8, fontweight='bold', color='white', ha='center', va='center')

    ax.plot([6.7, 7.65, 8.75], [2.98, 2.25, 2.1], color=BILE_GREEN, lw=5, solid_capstyle='round')
    ax.plot([6.85, 7.7, 8.65], [3.05, 2.68, 2.62], color=ARTERY_RED, lw=3.2, solid_capstyle='round')
    ax.text(7.75, 1.92, "Ống túi mật", fontsize=8, fontweight='bold', color=BILE_GREEN, ha='center',
            bbox=dict(boxstyle='round,pad=0.12', fc='#F0FDFA', ec='none', alpha=0.9))
    ax.text(7.85, 2.86, "ĐM túi mật", fontsize=8, fontweight='bold', color=ARTERY_RED, ha='center',
            bbox=dict(boxstyle='round,pad=0.12', fc='#F0FDFA', ec='none', alpha=0.9))

    ax.add_patch(patches.FancyBboxPatch((5.65, 0.55), 4.35, 1.15, boxstyle='round,pad=0.08',
                                        fc='white', ec=TEAL, lw=1.2))
    ax.text(5.8, 1.45, "Giá trị của Doublet Photography (Sanford & Strasberg 2014):",
            fontsize=8.3, fontweight='bold', color=TEAL)
    ax.text(5.8, 0.98, "• Xác nhận không có cấu trúc thứ 3 (ống mật phụ, ĐM gan phải)\n  ẩn khuất phía sau trước khi kẹp clip.\n• Lưu hồ sơ bệnh án khách quan (thang điểm CVS tối đa 6/6).",
            fontsize=7.9, color=SLATE, va='center')

    plt.tight_layout(pad=0.3)
    plt.savefig(os.path.join(OUT_DIR, 'fig2_cvs_3_criteria.png'), dpi=300)
    plt.close(fig)


# ==========================================
# FIG 3: Error Trap - Infundibular Technique & Hidden Cystic Duct
# ==========================================
def make_fig3():
    fig, ax = plt.subplots(figsize=(10.5, 5.0), dpi=300)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 5.0)
    ax.axis('off')
    fig.patch.set_facecolor('white')

    ax.text(5.25, 4.72, "Bẫy Sai Sót Nhận Thức (Error Trap): Kỹ thuật Phễu & Ống túi mật ẩn",
            ha='center', va='center', fontsize=13.5, fontweight='bold', color=NAVY)

    p1 = patches.FancyBboxPatch((0.3, 0.35), 4.7, 4.05, boxstyle='round,pad=0.1',
                                fc='#F0FDF4', ec=GREEN, lw=1.8)
    ax.add_patch(p1)
    ax.text(2.65, 4.15, "A. Giải phẫu bình thường / Đạt CVS", fontsize=11, fontweight='bold', color=GREEN, ha='center')

    gb_a = patches.Polygon([(1.1, 3.2), (1.7, 3.85), (2.4, 3.45), (1.85, 2.75), (1.2, 2.85)],
                           closed=True, facecolor=GB_GREEN, edgecolor='#1B5E20', lw=1.8)
    ax.add_patch(gb_a)
    ax.text(1.72, 3.32, "Túi mật", fontsize=8.5, fontweight='bold', color='white', ha='center')

    ax.plot([3.3, 3.3], [3.6, 1.3], color=BILE_GREEN, lw=9, solid_capstyle='round')
    ax.plot([1.8, 2.55, 3.3], [2.8, 2.3, 2.15], color=BILE_GREEN, lw=5, solid_capstyle='round')
    ax.plot([1.88, 2.6, 3.15], [2.9, 2.95, 2.92], color=ARTERY_RED, lw=3, solid_capstyle='round')

    ax.plot([2.28, 2.42], [2.52, 2.30], color='#2563EB', lw=3.5)
    ax.text(2.35, 1.95, "Kẹp đúng\nống túi mật", fontsize=8.2, fontweight='bold', color='#1D4ED8', ha='center')
    ax.text(3.55, 2.3, "Ống mật chủ\n(an toàn)", fontsize=8.2, fontweight='bold', color=BILE_GREEN)
    ax.text(2.65, 0.72, "Nhận diện chắc chắn bằng 3 tiêu chuẩn CVS\n→ Phòng tránh nhận định nhầm giải phẫu",
            fontsize=8.3, color=SLATE, ha='center', va='center',
            bbox=dict(boxstyle='round,pad=0.25', fc='white', ec=GREEN, lw=1))

    p2 = patches.FancyBboxPatch((5.5, 0.35), 4.7, 4.05, boxstyle='round,pad=0.1',
                                fc='#FEF2F2', ec=RED, lw=1.8)
    ax.add_patch(p2)
    ax.text(7.85, 4.15, "B. Bẫy Kỹ thuật Phễu (Hidden Cystic Duct)", fontsize=11, fontweight='bold', color=RED, ha='center')

    gb_b = patches.Polygon([(6.35, 3.1), (6.95, 3.8), (7.75, 3.45), (7.55, 2.55), (6.7, 2.6)],
                           closed=True, facecolor='#6B8E23', edgecolor='#7F1D1D', lw=2)
    ax.add_patch(gb_b)
    fib = patches.Ellipse((7.55, 2.7), 0.9, 0.75, facecolor='#FDE68A', edgecolor='#D97706', lw=1.5, ls='--', alpha=0.85, zorder=4)
    ax.add_patch(fib)
    ax.text(7.55, 2.7, "Viêm dính\nche lấp\nống túi mật", fontsize=7.2, fontweight='bold', color='#92400E', ha='center', va='center', zorder=5)

    ax.plot([8.2, 7.75, 7.75], [3.6, 2.55, 1.3], color=BILE_GREEN, lw=9, solid_capstyle='round', zorder=3)
    ax.plot([8.5, 7.9, 8.2], [1.3, 2.55, 3.2], color=ARTERY_RED, lw=3, zorder=3)

    ax.plot([7.55, 7.95], [1.95, 1.95], color=RED, lw=4.5, zorder=6)
    ax.text(7.75, 1.56, "KẸP CẮT NHẦM\nỐNG MẬT CHỦ!", fontsize=8.3, fontweight='bold', color=RED, ha='center',
            bbox=dict(boxstyle='round,pad=0.2', fc='white', ec=RED, lw=1), zorder=7)
    ax.text(6.6, 2.15, "\"Phễu giả\"\n(False infundibulum)", fontsize=8, fontweight='bold', color='#991B1B', ha='center')

    ax.text(7.85, 0.72, "Không làm sạch tam giác gan-mật → CBD bị kéo thẳng hàng\nvới cổ túi mật → Ảo giác thị giác gây cắt đứt đường mật chính",
            fontsize=8.0, color='#7F1D1D', ha='center', va='center',
            bbox=dict(boxstyle='round,pad=0.25', fc='white', ec=RED, lw=1))

    plt.tight_layout(pad=0.3)
    plt.savefig(os.path.join(OUT_DIR, 'fig3_error_trap_infundibular.png'), dpi=300)
    plt.close(fig)


# ==========================================
# FIG 4: TG18 & WSES 2020 Intraoperative Flowchart
# ==========================================
def make_fig4():
    fig, ax = plt.subplots(figsize=(10.5, 5.6), dpi=300)
    ax.set_xlim(0, 10.5)
    ax.set_ylim(0, 5.6)
    ax.axis('off')
    fig.patch.set_facecolor('white')

    ax.text(5.25, 5.32, "Lưu đồ Quyết định Trong mổ & Chiến lược Bail-out (TG18 & WSES 2020)",
            ha='center', va='center', fontsize=13.5, fontweight='bold', color=NAVY)

    def box(x, y, w, h, text, fc, ec, tc='white', fs=8.8, bold=True):
        p = patches.FancyBboxPatch((x, y), w, h, boxstyle='round,pad=0.08', fc=fc, ec=ec, lw=1.6)
        ax.add_patch(p)
        ax.text(x + w/2, y + h/2, text, ha='center', va='center', fontsize=fs,
                fontweight='bold' if bold else 'normal', color=tc)

    def arrow(x1, y1, x2, y2, label=None, lc=NAVY):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle='->', color=lc, lw=1.8))
        if label:
            ax.text((x1+x2)/2, (y1+y2)/2 + 0.14, label, fontsize=8, fontweight='bold', color=lc, ha='center',
                    bbox=dict(boxstyle='round,pad=0.1', fc='white', ec='none', alpha=0.9))

    box(3.3, 4.45, 3.9, 0.58, "1. Đánh giá độ khó & Định vị B-SAFE / R4U\n(Phẫu tích trên đường R4U, sát thành túi mật)", NAVY, NAVY)
    arrow(5.25, 4.45, 5.25, 3.98)

    box(3.1, 3.32, 4.3, 0.62, "2. Phẫu tích tạo Góc nhìn an toàn (CVS)\nĐạt đồng thời 3 tiêu chuẩn Strasberg?", TEAL, TEAL)

    arrow(3.1, 3.63, 1.9, 3.63, "ĐẠT (3/3)", GREEN)
    arrow(1.9, 3.63, 1.9, 3.05)
    box(0.45, 2.28, 2.9, 0.72, "3A. Intraoperative Time-Out\n• Kiểm tra lại 3 tiêu chuẩn CVS\n• Chụp ảnh Doublet (Trước & Sau)", GREEN_LIGHT, GREEN, tc=GREEN, fs=8.2)
    arrow(1.9, 2.28, 1.9, 1.75)
    box(0.45, 1.0, 2.9, 0.68, "Kẹp Clip & Cắt an toàn\nỐng túi mật & ĐM túi mật", GREEN, GREEN, fs=8.8)

    arrow(7.4, 3.63, 8.5, 3.63, "KHÔNG ĐẠT", RED)
    arrow(8.5, 3.63, 8.5, 3.05)
    box(6.85, 2.22, 3.3, 0.78, "3B. DỪNG PHẪU TÍCH NGUY HIỂM\n• Viêm xơ cứng / chảy máu / mất mốc\n• Hội chẩn đồng nghiệp / IOC / ICG-NIR", AMBER_LIGHT, AMBER, tc='#92400E', fs=8.1)
    ax.plot([8.5, 8.5], [2.22, 1.95], color=NAVY, lw=1.8)
    arrow(8.5, 1.95, 7.05, 1.95)

    box(4.0, 1.48, 6.1, 0.42, "4. CHIẾN LƯỢC THOÁT HIỂM (BAIL-OUT PROCEDURES - TG18 / WSES 2020)", RED, RED, fs=8.8)

    bailouts = [
        (4.0, "Cắt túi mật bán phần\nMở cửa sổ (Fenestrating)\n• Đốt niêm mạc phễu\n• Khâu lỗ ống túi mật từ trong"),
        (5.55, "Cắt túi mật bán phần\nTái tạo (Reconstituting)\n• Khâu/stapler đóng phần phễu\n• Giảm rò mật, nguy cơ tái sỏi"),
        (7.1, "Chuyển mổ mở\n(Open Conversion)\n• Khi mất kiểm soát chảy máu\n  hoặc nghi tổn thương tạng"),
        (8.65, "Dẫn lưu túi mật\n(Cholecystostomy)\n• BN nặng (ASA cao / sốc)\n• Trì hoãn cắt túi mật thì hai"),
    ]
    for bx, btxt in bailouts:
        box(bx, 0.28, 1.45, 1.05, btxt, '#FFF5F5', RED, tc=SLATE, fs=7.2, bold=False)

    plt.tight_layout(pad=0.3)
    plt.savefig(os.path.join(OUT_DIR, 'fig4_tg18_wses_bailout_flowchart.png'), dpi=300)
    plt.close(fig)


# ==========================================
# FIG 5: Literature Evidence Charts
# ==========================================
def make_fig5():
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(10.5, 4.5), dpi=300)
    fig.patch.set_facecolor('white')
    fig.suptitle("Bằng chứng Y văn: Khoảng cách Thực hành CVS & Dữ liệu Lâm sàng",
                 fontsize=13, fontweight='bold', color=NAVY, y=0.97)

    cats1 = ['Ghi nhận trong\nhồ sơ mổ', 'Video thực tế\nđạt chuẩn CVS', 'Nhóm tổn thương\nđường mật nặng']
    vals1 = [80.0, 10.8, 0.0]
    cols1 = ['#3B82F6', AMBER, RED]
    bars1 = ax1.bar(cats1, vals1, color=cols1, width=0.5, edgecolor=NAVY, lw=1)
    ax1.set_ylim(0, 100)
    ax1.set_ylabel("Tỷ lệ (%)", fontsize=10, fontweight='bold', color=NAVY)
    ax1.set_title("Khoảng cách Lý thuyết – Thực hành\n(Nijssen et al., World J Surg 2015)", fontsize=10, fontweight='bold', color=NAVY, pad=10)
    ax1.grid(axis='y', linestyle='--', alpha=0.4)
    ax1.spines['top'].set_visible(False)
    ax1.spines['right'].set_visible(False)
    ax1.tick_params(axis='x', labelsize=8.5)
    for bar, v in zip(bars1, vals1):
        ax1.text(bar.get_x() + bar.get_width()/2, v + 2.5, f"{v:.1f}%", ha='center', va='bottom',
                 fontsize=10, fontweight='bold', color=NAVY)

    cats2 = ['Viêm túi mật cấp\n(Trần Quế Sơn 2024,\nn=198, BV Bạch Mai)', 'Tổng hợp chung\n(Đặng Thanh Sơn 2025,\nn=58, BV TW Thái Nguyên)']
    vals2 = [68.1, 96.6]
    cols2 = [AMBER, TEAL]
    bars2 = ax2.bar(cats2, vals2, color=cols2, width=0.45, edgecolor=NAVY, lw=1)
    ax2.set_ylim(0, 114)
    ax2.set_ylabel("Tỷ lệ đạt CVS (%)", fontsize=10, fontweight='bold', color=NAVY)
    ax2.set_title("Tỷ lệ đạt CVS trong nghiên cứu tại Việt Nam\n(Phân tầng theo mức độ viêm)", fontsize=10, fontweight='bold', color=NAVY, pad=10)
    ax2.grid(axis='y', linestyle='--', alpha=0.4)
    ax2.spines['top'].set_visible(False)
    ax2.spines['right'].set_visible(False)
    ax2.tick_params(axis='x', labelsize=8.5)
    for bar, v in zip(bars2, vals2):
        ax2.text(bar.get_x() + bar.get_width()/2, v + 2.5, f"{v:.1f}%", ha='center', va='bottom',
                 fontsize=10.5, fontweight='bold', color=NAVY)
    ax2.text(0.5, 108, "31,9% ca viêm cấp nặng cần chuyển chiến lược an toàn (bail-out)",
             fontsize=8, color='#92400E', ha='center', style='italic')

    plt.tight_layout(rect=[0, 0, 1, 0.92])
    plt.savefig(os.path.join(OUT_DIR, 'fig5_evidence_charts.png'), dpi=300)
    plt.close(fig)


if __name__ == '__main__':
    make_fig1()
    make_fig2()
    make_fig3()
    make_fig4()
    make_fig5()
    print("Generated all 5 figures successfully in:", OUT_DIR)
