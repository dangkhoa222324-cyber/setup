import os
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, Polygon, Circle, FancyArrowPatch
import numpy as np

OUT_DIR = r"C:\Users\lnv\.gemini\antigravity\scratch\cvs-cat-tui-mat\figures"
os.makedirs(OUT_DIR, exist_ok=True)

plt.rcParams["font.family"] = "DejaVu Sans"
plt.rcParams["axes.unicode_minus"] = False

NAVY = "#0F2942"
TEAL = "#0D9488"
TEAL_LIGHT = "#CCFBF1"
AMBER = "#D97706"
AMBER_LIGHT = "#FEF3C7"
RED = "#DC2626"
RED_LIGHT = "#FEE2E2"
BLUE = "#2563EB"
BLUE_LIGHT = "#DBEAFE"
GREEN = "#16A34A"
GREEN_LIGHT = "#DCFCE7"
SLATE = "#475569"
BG = "#F8FAFC"


def make_fig1():
    """Fig 1: Tam giac Calot vs Hepatocystic Triangle & 3 tieu chuan CVS"""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5.8), dpi=300)
    fig.patch.set_facecolor("white")

    for ax in (ax1, ax2):
        ax.set_xlim(0, 10)
        ax.set_ylim(0, 8.5)
        ax.axis("off")

    # ---- Panel A: Calot vs Hepatocystic ----
    ax1.add_patch(FancyBboxPatch((0.2, 0.2), 9.6, 8.0, boxstyle="round,pad=0.15",
                                 fc=BG, ec="#CBD5E1", lw=1.2))
    ax1.text(5.0, 7.8, "A. TAM GIÁC CALOT vs. TAM GIÁC GAN - TÚI MẬT",
             ha="center", va="center", fontsize=11.5, fontweight="bold", color=NAVY)

    # Liver inferior border
    liver_pts = np.array([[1.0, 6.9], [4.5, 6.7], [8.8, 6.9], [8.8, 7.3], [1.0, 7.3]])
    ax1.add_patch(Polygon(liver_pts, closed=True, fc="#D97757", ec="#9A3412", lw=1.2, alpha=0.85))
    ax1.text(7.3, 7.05, "Bờ dưới gan (Giường gan)", ha="center", va="center",
             fontsize=8.5, color="white", fontweight="bold")

    # Common hepatic duct & CBD (vertical left)
    ax1.plot([2.5, 2.5], [1.9, 6.7], color="#15803D", lw=10, solid_capstyle="round")
    ax1.plot([2.5, 2.5], [1.9, 6.7], color="#4ADE80", lw=6, solid_capstyle="round")
    ax1.text(1.4, 5.4, "Ống gan\nchung\n(CHD)", ha="center", va="center", fontsize=8.5,
             fontweight="bold", color="#14532D")
    ax1.text(1.4, 2.55, "Ống mật\nchủ\n(CBD)", ha="center", va="center", fontsize=8.5,
             fontweight="bold", color="#14532D")

    # Cystic duct (going up-right)
    ax1.plot([2.5, 5.6], [3.3, 4.7], color="#15803D", lw=7, solid_capstyle="round")
    ax1.plot([2.5, 5.6], [3.3, 4.7], color="#4ADE80", lw=4, solid_capstyle="round")
    ax1.text(4.45, 3.45, "Ống túi mật\n(Cystic duct)", ha="center", va="top",
             fontsize=8.2, fontweight="bold", color="#14532D")

    # Gallbladder
    gb = patches.Ellipse((7.2, 5.4), 3.1, 1.45, angle=20, fc="#84CC16", ec="#3F6212", lw=1.8, alpha=0.85)
    ax1.add_patch(gb)
    ax1.text(7.2, 5.4, "TÚI MẬT\n(Gallbladder)", ha="center", va="center",
             fontsize=9.2, fontweight="bold", color="#1A2E05")

    # Right hepatic artery + Cystic artery (above bottom boxes)
    ax1.plot([3.2, 3.6, 5.7], [1.9, 5.2, 5.25], color=RED, lw=3.0)
    ax1.text(4.4, 5.55, "ĐM túi mật (Cystic artery)", ha="center", va="bottom",
             fontsize=8.3, fontweight="bold", color=RED)

    # Shaded Hepatocystic triangle (broader: liver edge, CHD, cystic duct)
    hep_tri = np.array([[2.65, 6.65], [2.65, 3.45], [5.5, 4.75], [5.6, 6.65]])
    ax1.add_patch(Polygon(hep_tri, closed=True, fc=BLUE_LIGHT, ec=BLUE, lw=1.2, ls="--", alpha=0.45))

    # Shaded Calot triangle (cystic artery, CHD, cystic duct)
    calot_tri = np.array([[2.65, 5.1], [2.65, 3.45], [5.4, 4.75]])
    ax1.add_patch(Polygon(calot_tri, closed=True, fc=AMBER_LIGHT, ec=AMBER, lw=1.5, alpha=0.65))

    # Callout boxes
    ax1.add_patch(FancyBboxPatch((0.4, 0.4), 4.4, 1.15, boxstyle="round,pad=0.1",
                                 fc=AMBER_LIGHT, ec=AMBER, lw=1.1))
    ax1.text(2.6, 0.98, "Tam giác Calot (1891):\nĐM túi mật – Ống gan chung\n– Ống túi mật",
             ha="center", va="center", fontsize=7.6, color="#78350F", fontweight="bold")

    ax1.add_patch(FancyBboxPatch((5.05, 0.4), 4.55, 1.15, boxstyle="round,pad=0.1",
                                 fc=BLUE_LIGHT, ec=BLUE, lw=1.1))
    ax1.text(7.32, 0.98, "Tam giác Gan - Túi mật (Hiện đại):\nBờ dưới gan – Ống gan chung\n– Ống túi mật",
             ha="center", va="center", fontsize=7.6, color="#1E3A8A", fontweight="bold")

    # ---- Panel B: 3 Criteria of CVS ----
    ax2.add_patch(FancyBboxPatch((0.2, 0.2), 9.6, 8.0, boxstyle="round,pad=0.15",
                                 fc=BG, ec="#CBD5E1", lw=1.2))
    ax2.text(5.0, 7.8, "B. 3 TIÊU CHUẨN CRITICAL VIEW OF SAFETY (STRASBERG 1995)",
             ha="center", va="center", fontsize=11.0, fontweight="bold", color=NAVY)

    # Liver bed / cystic plate
    ax2.add_patch(Polygon([[1.0, 6.6], [8.8, 6.6], [8.8, 7.2], [1.0, 7.2]],
                          closed=True, fc="#D97757", ec="#9A3412", lw=1.2, alpha=0.85))
    # Exposed Cystic plate (white fibrous)
    ax2.add_patch(FancyBboxPatch((5.1, 6.15), 2.2, 0.48, boxstyle="round,pad=0.04",
                                 fc="#F1F5F9", ec=TEAL, lw=1.6, ls="-"))
    ax2.text(6.2, 6.39, "Tấm túi mật lộ rõ", ha="center", va="center",
             fontsize=7.8, fontweight="bold", color=TEAL)

    # Mobilized gallbladder (lower 1/3 separated from liver bed)
    gb2 = patches.Ellipse((7.3, 4.7), 3.1, 1.45, angle=15, fc="#84CC16", ec="#3F6212", lw=1.8, alpha=0.9)
    ax2.add_patch(gb2)
    ax2.text(7.4, 4.7, "TÚI MẬT\n(1/3 dưới tách rời\nkhỏi giường gan)", ha="center", va="center",
             fontsize=8.2, fontweight="bold", color="#1A2E05")

    # CHD/CBD untouched on left
    ax2.plot([2.2, 2.2], [1.8, 6.6], color="#15803D", lw=9, solid_capstyle="round")
    ax2.plot([2.2, 2.2], [1.8, 6.6], color="#4ADE80", lw=5, solid_capstyle="round")
    ax2.text(1.25, 4.2, "OMC / Ống gan\n(Không cần\nbóc lộ)", ha="center", va="center",
             fontsize=8, color="#14532D", fontweight="bold")

    # Cystic duct + Cystic artery ONLY 2 structures entering GB
    ax2.plot([2.2, 5.8], [3.3, 4.35], color="#15803D", lw=6.5, solid_capstyle="round")
    ax2.plot([2.2, 5.8], [3.3, 4.35], color="#4ADE80", lw=3.5, solid_capstyle="round")
    ax2.plot([3.3, 5.95], [3.6, 4.9], color=RED, lw=3.2)

    # Clear window highlight
    win = patches.Ellipse((4.3, 5.35), 2.1, 1.3, fc=GREEN_LIGHT, ec=GREEN, lw=1.6, ls="--", alpha=0.75)
    ax2.add_patch(win)
    ax2.text(4.3, 5.35, "CỬA SỔ\nTHÔNG THOÁNG\n(Sạch mô mỡ/xơ)", ha="center", va="center",
             fontsize=7.8, fontweight="bold", color="#14532D")

    # Numbered badges 1, 2, 3
    badges = [
        (4.3, 6.15, "1", TEAL),
        (6.2, 5.75, "2", BLUE),
        (5.1, 3.85, "3", RED),
    ]
    for bx, by, num, col in badges:
        ax2.add_patch(Circle((bx, by), 0.25, fc=col, ec="white", lw=1.5, zorder=5))
        ax2.text(bx, by, num, ha="center", va="center", color="white",
                 fontsize=9, fontweight="bold", zorder=6)

    # Criteria legend box at bottom
    ax2.add_patch(FancyBboxPatch((0.5, 0.45), 9.0, 1.55, boxstyle="round,pad=0.1",
                                 fc="white", ec=TEAL, lw=1.3))
    legend_text = (
        "1. Tam giác gan - túi mật được làm sạch hoàn toàn mô mỡ và mô xơ.\n"
        "2. 1/3 dưới túi mật được bóc tách khỏi tấm túi mật (lộ rõ giường gan).\n"
        "3. Chỉ còn ĐÚNG 2 cấu trúc đi vào túi mật (ống túi mật & ĐM túi mật)."
    )
    ax2.text(0.8, 1.22, legend_text, ha="left", va="center", fontsize=8.3, color=NAVY, linespacing=1.45)

    plt.tight_layout(pad=0.4)
    out = os.path.join(OUT_DIR, "fig1_calot_vs_cvs.png")
    plt.savefig(out, dpi=300, bbox_inches="tight")
    plt.close()
    return out


def make_fig2():
    """Fig 2: B-SAFE landmarks and R4U safety line"""
    fig, ax = plt.subplots(figsize=(10.5, 5.8), dpi=300)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 7.5)
    ax.axis("off")

    ax.add_patch(FancyBboxPatch((0.2, 0.2), 11.6, 7.1, boxstyle="round,pad=0.15",
                                fc=BG, ec="#CBD5E1", lw=1.2))
    ax.text(6.0, 6.9, "ĐỊNH HƯỚNG KHÔNG GIAN AN TOÀN B-SAFE & ĐƯỜNG RANH GIỚI R4U",
            ha="center", va="center", fontsize=12.5, fontweight="bold", color=NAVY)

    # Liver background shape (Right lobe + Seg 4 + Left lobe)
    liver = Polygon([[0.8, 5.3], [3.5, 6.2], [7.8, 6.2], [11.0, 5.2],
                     [10.2, 4.0], [7.2, 4.5], [4.5, 4.4], [1.5, 4.3]],
                    closed=True, fc="#D97757", ec="#9A3412", lw=1.4, alpha=0.82)
    ax.add_patch(liver)

    # Umbilical fissure (F)
    ax.plot([3.3, 3.6], [6.15, 4.45], color="#7C2D12", lw=3.5)
    ax.text(3.4, 6.35, "F: Rãnh dây chằng tròn\n(Umbilical Fissure)", ha="center", va="bottom",
            fontsize=8.3, fontweight="bold", color=NAVY)

    # Segment 4 base (B)
    ax.add_patch(FancyBboxPatch((4.2, 4.6), 2.0, 0.85, boxstyle="round,pad=0.08",
                                fc="#FDE68A", ec=AMBER, lw=1.3, alpha=0.9))
    ax.text(5.2, 5.02, "B: Đáy phân thùy IV\n& Đường mật chính", ha="center", va="center",
            fontsize=8.0, fontweight="bold", color="#78350F")

    # Rouviere's Sulcus (S)
    ax.plot([7.8, 9.8], [4.55, 4.2], color="#451A03", lw=5, solid_capstyle="round")
    ax.text(10.0, 4.05, "S: Rãnh Rouvière\n(Sulcus of Rouvière)", ha="center", va="top",
            fontsize=8.3, fontweight="bold", color=NAVY,
            bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#CBD5E1", alpha=0.9))

    # R4U line (from Rouviere sulcus through base of Seg 4 to Umbilical fissure)
    ax.plot([3.5, 9.5], [4.55, 4.35], color=TEAL, lw=3.0, ls="--")
    ax.text(7.05, 4.16, "ĐƯỜNG R4U (Ranh giới an toàn)", ha="center", va="top",
            fontsize=8.6, fontweight="bold", color=TEAL,
            bbox=dict(boxstyle="round,pad=0.15", fc="white", ec=TEAL, lw=0.8, alpha=0.95))

    # Safe zone above R4U / lateral to CHD
    ax.add_patch(FancyBboxPatch((6.35, 4.75), 2.15, 1.15, boxstyle="round,pad=0.08",
                                fc=GREEN_LIGHT, ec=GREEN, lw=1.5, ls="-", alpha=0.82))
    ax.text(7.42, 5.32, "VÙNG PHẪU TÍCH\nAN TOÀN\n(Trên đường R4U)", ha="center", va="center",
            fontsize=7.8, fontweight="bold", color="#14532D")

    # Danger zone below R4U
    ax.add_patch(FancyBboxPatch((3.6, 1.85), 4.3, 1.85, boxstyle="round,pad=0.1",
                                fc=RED_LIGHT, ec=RED, lw=1.5, ls="--", alpha=0.55))
    ax.text(6.85, 2.75, "VÙNG NGUY HIỂM\n(Cấm bóc tách sâu\ndưới đường R4U)", ha="center", va="center",
            fontsize=8.2, fontweight="bold", color=RED)

    # Gallbladder & Cystic duct (above R4U)
    gb = patches.Ellipse((9.75, 5.45), 2.1, 0.95, angle=15, fc="#84CC16", ec="#3F6212", lw=1.6, alpha=0.92)
    ax.add_patch(gb)
    ax.text(9.75, 5.45, "Túi mật", ha="center", va="center", fontsize=8.8, fontweight="bold", color="#1A2E05")
    ax.plot([5.5, 8.75], [3.3, 5.15], color="#15803D", lw=4.5)

    # CHD/CBD & Hepatic Artery (A)
    ax.plot([5.3, 5.3], [1.6, 4.5], color="#15803D", lw=7.5)
    ax.plot([4.6, 4.9], [1.6, 4.4], color=RED, lw=3.0)
    ax.text(3.35, 2.45, "A: Động mạch gan\n(Hepatic Artery)", ha="center", va="center",
            fontsize=8.2, fontweight="bold", color=RED)

    # Duodenum (E)
    duo = patches.Arc((6.2, 1.5), 4.2, 1.8, theta1=180, theta2=350, color="#F59E0B", lw=12, alpha=0.7)
    ax.add_patch(duo)
    ax.text(6.2, 1.25, "E: Tá tràng (Enteric / Duodenum)", ha="center", va="center",
            fontsize=8.5, fontweight="bold", color="#92400E")

    # B-SAFE Legend strip on bottom
    ax.add_patch(FancyBboxPatch((0.45, 0.4), 11.1, 0.65, boxstyle="round,pad=0.08",
                                fc=NAVY, ec=NAVY))
    ax.text(6.0, 0.72,
            "B: Bile duct / Base of Seg 4   |   S: Sulcus of Rouvière   |   A: Hepatic Artery   |   F: Umbilical Fissure   |   E: Enteric (Tá tràng)",
            ha="center", va="center", fontsize=8.8, fontweight="bold", color="white")

    plt.tight_layout(pad=0.4)
    out = os.path.join(OUT_DIR, "fig2_bsafe_landmarks.png")
    plt.savefig(out, dpi=300, bbox_inches="tight")
    plt.close()
    return out


def make_fig3():
    """Fig 3: TG18 & SAGES 2020 Surgical Safety & Bail-out Algorithm"""
    fig, ax = plt.subplots(figsize=(11.5, 6.2), dpi=300)
    fig.patch.set_facecolor("white")
    ax.set_xlim(0, 12)
    ax.set_ylim(0, 8.2)
    ax.axis("off")

    ax.add_patch(FancyBboxPatch((0.15, 0.15), 11.7, 7.9, boxstyle="round,pad=0.15",
                                fc=BG, ec="#CBD5E1", lw=1.2))
    ax.text(6.0, 7.65, "LƯU ĐỒ AN TOÀN & CHIẾN LƯỢC CỨU NGUY (BAIL-OUT) THEO TG18 & SAGES 2020",
            ha="center", va="center", fontsize=11.5, fontweight="bold", color=NAVY)

    def box(x, y, w, h, text, fc="white", ec=NAVY, tc=NAVY, fs=8.8, bold=True):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.1",
                                    fc=fc, ec=ec, lw=1.6))
        ax.text(x + w/2, y + h/2, text, ha="center", va="center",
                fontsize=fs, fontweight="bold" if bold else "normal", color=tc, linespacing=1.3)

    def arrow(x1, y1, x2, y2, label="", col=SLATE, lx=0, ly=0):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="-|>,head_width=0.25,head_length=0.4", color=col, lw=1.8))
        if label:
            ax.text((x1+x2)/2 + lx, (y1+y2)/2 + ly, label, ha="center", va="center",
                    fontsize=8.2, fontweight="bold", color=col,
                    bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none"))

    # Top flow
    box(3.5, 6.45, 5.0, 0.8, "1. Định vị không gian B-SAFE & đường R4U\nPhẫu tích từ cao (sát túi mật) – hạn chế đốt nhiệt gần OMC", fc=BLUE_LIGHT, ec=BLUE, tc="#1E3A8A")
    arrow(6.0, 6.45, 6.0, 5.95)
    box(3.3, 5.05, 5.4, 0.85, "2. Đánh giá đạt CVS + 'Time-out 5 giây'\nKiểm tra 3/3 tiêu chuẩn trước & sau (Doublet Photography)", fc=TEAL_LIGHT, ec=TEAL, tc="#134E4A")

    # Branch
    arrow(4.2, 5.05, 2.5, 4.25, "ĐẠT ĐỦ 3/3 CVS", col=GREEN, lx=-0.7, ly=0.1)
    arrow(7.8, 5.05, 9.2, 4.25, "KHÔNG ĐẠT CVS\n(Viêm dính / Mirizzi)", col=RED, lx=0.9, ly=0.15)

    # Left green path
    box(0.5, 3.2, 4.0, 1.0, "Kẹp cắt an toàn ống túi mật\nvà ĐM túi mật\n(Tiếp tục cắt túi mật hoàn toàn)", fc=GREEN_LIGHT, ec=GREEN, tc="#14532D")

    # Right stopping rules
    box(6.8, 3.1, 4.7, 1.15, "3. KÍCH HOẠT QUY TẮC DỪNG (STOPPING RULES)\n• Ngừng phẫu tích tam giác Calot trước khi gây tổn thương\n• Gọi đồng nghiệp hội chẩn / Chụp đường mật (IOC) hoặc ICG", fc=AMBER_LIGHT, ec=AMBER, tc="#78350F", fs=8.2)

    arrow(9.15, 3.1, 9.15, 2.55, "Vẫn không rõ giải phẫu", col=RED, lx=1.15, ly=0.05)

    # Bail-out options box
    box(5.3, 0.45, 6.2, 2.05,
        "4. LỰA CHỌN BAIL-OUT AN TOÀN (TG18 / SAGES)\n"
        "• Cắt túi mật bán phần mở (Fenestrating Subtotal): Ưu tiên giảm BDI\n"
        "• Cắt túi mật bán phần đóng (Reconstituting Subtotal)\n"
        "• Mở túi mật lấy sỏi + dẫn lưu túi mật (Cholecystostomy)\n"
        "• Chuyển mổ mở (Conversion) khi cần kiểm soát chảy máu / dính phức tạp",
        fc=RED_LIGHT, ec=RED, tc="#7F1D1D", fs=8.2)

    # Left bottom summary box
    box(0.5, 0.45, 4.3, 2.05,
        "NGUYÊN TẮC VÀNG CK1 NGOẠI GAN MẬT:\n"
        "\"Bail-out là quyết định của phẫu thuật\n"
        "viên trưởng thành, KHÔNG phải thất bại.\n"
        "Cắt túi mật bán phần tốt hơn gấp bội\n"
        "so với một tổn thương đường mật chính!\"",
        fc=NAVY, ec=NAVY, tc="white", fs=8.4)

    plt.tight_layout(pad=0.4)
    out = os.path.join(OUT_DIR, "fig3_bailout_algorithm.png")
    plt.savefig(out, dpi=300, bbox_inches="tight")
    plt.close()
    return out


def make_fig4():
    """Fig 4: PubMed Meta-analysis Forest-style comparison + Strasberg Classification summary"""
    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(13, 5.4), dpi=300, gridspec_kw={"width_ratios": [1.05, 1.15]})
    fig.patch.set_facecolor("white")

    # ---- Panel A: Forest plot Aburayya 2025 (PMID: 39527352) ----
    ax1.set_facecolor(BG)
    ax1.axvline(1.0, color=RED, ls="--", lw=1.6, label="Không khác biệt (RR = 1.0)")

    labels = ["Tổn thương đường mật\nnặng (Major BDI)", "Tổng tổn thương\nđường mật (Overall BDI)"]
    rrs = [0.28, 0.36]
    lows = [0.13, 0.18]
    highs = [0.63, 0.71]
    y_pos = [1, 2]

    for y, rr, lo, hi, lbl in zip(y_pos, rrs, lows, highs, labels):
        ax1.errorbar(rr, y, xerr=[[rr - lo], [hi - rr]], fmt="s", color=TEAL,
                     ecolor=NAVY, elinewidth=2.5, capsize=6, markersize=10, zorder=4)
        ax1.text(max(rr, 0.43), y + 0.22, f"RR = {rr:.2f} (KTC 95%: {lo:.2f}–{hi:.2f})",
                 ha="center", va="bottom", fontsize=9.0, fontweight="bold", color=NAVY)

    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(labels, fontsize=9.5, fontweight="bold", color=NAVY)
    ax1.set_xlim(0.0, 1.35)
    ax1.set_ylim(0.35, 2.75)
    ax1.set_xlabel("Nguy cơ tương đối (Risk Ratio - RR)\n< 1.0: Ưu thế thuộc về CVS so với Kỹ thuật phễu",
                   fontsize=9, fontweight="bold", color=SLATE)
    ax1.set_title("A. Bằng chứng PubMed: CVS vs. Kỹ thuật phễu\n(Aburayya et al., Updates Surg 2025; PMID: 39527352)",
                  fontsize=10.2, fontweight="bold", color=NAVY, pad=10)
    ax1.grid(axis="x", linestyle=":", alpha=0.6)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.text(0.48, 0.56, "Giảm 64% nguy cơ BDI chung\nGiảm 72% nguy cơ BDI nặng",
             ha="center", va="center", fontsize=8.6, fontweight="bold", color="#14532D",
             bbox=dict(boxstyle="round,pad=0.32", fc=GREEN_LIGHT, ec=GREEN, lw=1.2))

    # ---- Panel B: Strasberg Classification Summary Cards ----
    ax2.set_xlim(0, 10)
    ax2.set_ylim(0, 8.2)
    ax2.axis("off")
    ax2.add_patch(FancyBboxPatch((0.1, 0.1), 9.8, 8.0, boxstyle="round,pad=0.15",
                                 fc=BG, ec="#CBD5E1", lw=1.2))
    ax2.text(5.0, 7.65, "B. PHÂN LOẠI TỔN THƯƠNG ĐƯỜNG MẬT STRASBERG (1995)",
             ha="center", va="center", fontsize=10.2, fontweight="bold", color=NAVY)

    items = [
        ("Type A", "Rò mật từ mỏm ống túi mật hoặc ống Luschka\n(giường gan); đường mật chính còn liên tục.", TEAL_LIGHT, TEAL),
        ("Type B", "Tắc/kẹp nhầm một phần cây đường mật\n(thường là ống gan phân thùy phải lạc chỗ).", BLUE_LIGHT, BLUE),
        ("Type C", "Cắt đứt (không thắt) ống gan phân thùy phải\nlạc chỗ → gây rò mật khu trú.", AMBER_LIGHT, AMBER),
        ("Type D", "Tổn thương thành bên đường mật chính\n(ống gan chung hoặc ống mật chủ).", "#FED7AA", "#EA580C"),
        ("Type E\n(E1–E5)", "Cắt đứt/hẹp toàn chu vi đường mật chính (Bismuth):\n• E1: >2cm | E2: <2cm | E3: Ngã ba\n• E4: Hủy ngã ba | E5: Kèm ống phải lạc chỗ.", RED_LIGHT, RED),
    ]

    y_cur = 7.05
    for code, desc, fc, ec in items:
        h = 1.65 if "E1–E5" in code else 1.15
        ax2.add_patch(FancyBboxPatch((0.35, y_cur - h), 9.3, h - 0.1, boxstyle="round,pad=0.06",
                                     fc=fc, ec=ec, lw=1.3))
        ax2.text(0.55, y_cur - h/2 - 0.03, code, ha="left", va="center",
                 fontsize=8.8, fontweight="bold", color=NAVY)
        ax2.text(2.25, y_cur - h/2 - 0.03, desc, ha="left", va="center",
                 fontsize=7.9, color="#1E293B", linespacing=1.32)
        y_cur -= h + 0.08

    plt.tight_layout(pad=0.5)
    out = os.path.join(OUT_DIR, "fig4_bdi_meta_strasberg.png")
    plt.savefig(out, dpi=300, bbox_inches="tight")
    plt.close()
    return out


if __name__ == "__main__":
    print(make_fig1())
    print(make_fig2())
    print(make_fig3())
    print(make_fig4())
