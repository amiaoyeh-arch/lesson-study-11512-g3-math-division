# -*- coding: utf-8 -*-
"""
Generate crisp, child-friendly, mathematically exact diagrams for Grade 3 Unit 6 (Division) Jumping Task.
"""
import os
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as patches
from matplotlib.patches import FancyBboxPatch, Circle, FancyArrowPatch

plt.rcParams["font.sans-serif"] = ["Microsoft JhengHei", "SimHei", "DejaVu Sans"]
plt.rcParams["axes.unicode_minus"] = False

OUT_DIR = r"E:\2026AI_agent\2026學習共同體課例分享\11512_3年級數學_除法\03_題目圖檔與視覺素材"
os.makedirs(OUT_DIR, exist_ok=True)


def draw_cookie(ax, cx, cy, r=0.22):
    """Draw a cute chocolate-chip cookie."""
    c = Circle((cx, cy), r, facecolor="#F6AD55", edgecolor="#9C4221", linewidth=1.6, zorder=4)
    ax.add_patch(c)
    for dx, dy in [(-0.07, 0.06), (0.08, 0.04), (-0.03, -0.08), (0.06, -0.06)]:
        chip = Circle((cx + dx * (r / 0.22), cy + dy * (r / 0.22)), r * 0.14, facecolor="#5B2C0C", zorder=5)
        ax.add_patch(chip)


def make_warmup_diagram():
    fig, ax = plt.subplots(figsize=(8.2, 5.2), dpi=220)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.5)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    # Tray background for 29 cookies
    tray = FancyBboxPatch((0.4, 2.3), 5.6, 3.6, boxstyle="round,pad=0.15,rounding_size=0.3",
                          facecolor="#FFFBEB", edgecolor="#D69E2E", linewidth=2.2, zorder=1)
    ax.add_patch(tray)
    ax.text(3.2, 5.55, "烤好的手工餅乾：共 29 片", ha="center", va="center",
            fontsize=14, fontweight="bold", color="#744210")

    # Draw 29 cookies in rows (6+6+6+6+5 = 29, neutral visual grid 7x4+1? Better 5 rows: 6,6,6,6,5? Wait: 6 per row would spoil the answer 4 boxes + 5! Let's draw 5, 6, 6, 6, 6? No, 8+8+8+5 or 10+10+9!)
    # Use 10 + 10 + 9 so students still have to think about grouping by 6!
    positions = []
    for row_idx, count in enumerate([10, 10, 9]):
        y = 4.85 - row_idx * 0.9
        start_x = 0.85 if count == 10 else 1.1
        for col in range(count):
            positions.append((start_x + col * 0.52, y))
    for cx, cy in positions:
        draw_cookie(ax, cx, cy, r=0.20)

    # Right side: Box rule
    box_card = FancyBboxPatch((6.4, 3.6), 3.2, 2.3, boxstyle="round,pad=0.12,rounding_size=0.25",
                              facecolor="#EBF8FF", edgecolor="#3182CE", linewidth=2.2, zorder=2)
    ax.add_patch(box_card)
    ax.text(8.0, 5.45, "包裝規則", ha="center", va="center", fontsize=13.5, fontweight="bold", color="#1A365D")
    # Small box with 6 cookies
    inner_box = FancyBboxPatch((6.8, 4.1), 2.4, 1.0, boxstyle="round,pad=0.06,rounding_size=0.15",
                               facecolor="#FFFFFF", edgecolor="#3F98DE", linewidth=1.8, zorder=3)
    ax.add_patch(inner_box)
    for i in range(6):
        r_idx, c_idx = divmod(i, 3)
        draw_cookie(ax, 7.35 + c_idx * 0.65, 4.8 - r_idx * 0.42, r=0.15)
    ax.text(8.0, 3.82, "每 6 片裝 1 盒", ha="center", va="center", fontsize=12.5, fontweight="bold", color="#2B6CB0")

    # Bottom bubble: Miaomiao's claim
    miaomiao = FancyBboxPatch((0.4, 0.35), 9.2, 1.45, boxstyle="round,pad=0.12,rounding_size=0.25",
                              facecolor="#FFF5F5", edgecolor="#E53E3E", linewidth=2.0, linestyle="--", zorder=2)
    ax.add_patch(miaomiao)
    ax.text(5.0, 1.32, "妙妙的疑問：", ha="center", va="center", fontsize=12.5, fontweight="bold", color="#C53030")
    ax.text(5.0, 0.78, "「我裝完之後還剩下 8 片，這樣有裝好嗎？沒關係吧？」",
            ha="center", va="center", fontsize=13.5, fontweight="bold", color="#2D3748")

    out = os.path.join(OUT_DIR, "01_暖身題_餅乾裝盒圖.png")
    plt.tight_layout(pad=0.3)
    plt.savefig(out, dpi=220, facecolor="#FFFFFF")
    plt.close(fig)
    print("Saved:", out)


def make_jumping_task_diagram():
    fig, ax = plt.subplots(figsize=(8.6, 5.6), dpi=220)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.8)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    # Mystery Jar on top/left
    jar_card = FancyBboxPatch((0.4, 3.6), 3.3, 2.8, boxstyle="round,pad=0.12,rounding_size=0.25",
                              facecolor="#FEFCBF", edgecolor="#D69E2E", linewidth=2.5, zorder=1)
    ax.add_patch(jar_card)
    # Jar silhouette
    jar_body = FancyBboxPatch((1.15, 3.85), 1.8, 1.85, boxstyle="round,pad=0.05,rounding_size=0.3",
                              facecolor="#FFFBEB", edgecolor="#B7791F", linewidth=2.2, zorder=2)
    ax.add_patch(jar_body)
    jar_lid = FancyBboxPatch((1.35, 5.75), 1.4, 0.25, boxstyle="round,pad=0.03,rounding_size=0.08",
                             facecolor="#C05621", edgecolor="#7B341E", linewidth=1.8, zorder=3)
    ax.add_patch(jar_lid)
    ax.text(2.05, 4.95, "?", ha="center", va="center", fontsize=44, fontweight="bold", color="#C53030", zorder=4)
    ax.text(2.05, 4.18, "不到 50 片", ha="center", va="center", fontsize=12.5, fontweight="bold", color="#744210", zorder=4)
    ax.text(2.05, 6.20, "神秘餅乾罐", ha="center", va="center", fontsize=14, fontweight="bold", color="#744210")

    # Clue A
    clue_a = FancyBboxPatch((4.1, 4.95), 5.5, 1.45, boxstyle="round,pad=0.1,rounding_size=0.22",
                            facecolor="#EBF8FF", edgecolor="#3182CE", linewidth=2.2, zorder=2)
    ax.add_patch(clue_a)
    ax.text(4.35, 5.95, "線索 A：每 6 片裝成 1 盒", ha="left", va="center", fontsize=13.5, fontweight="bold", color="#1A365D")
    ax.text(4.35, 5.42, "裝了幾盒後 → 最後剩下 3 片", ha="left", va="center", fontsize=12.5, fontweight="bold", color="#2B6CB0")
    for i in range(3):
        draw_cookie(ax, 8.35 + i * 0.42, 5.42, r=0.15)

    # Clue B
    clue_b = FancyBboxPatch((4.1, 3.2), 5.5, 1.45, boxstyle="round,pad=0.1,rounding_size=0.22",
                            facecolor="#F0FFF4", edgecolor="#2F855A", linewidth=2.2, zorder=2)
    ax.add_patch(clue_b)
    ax.text(4.35, 4.2, "線索 B：每 8 片裝成 1 盒", ha="left", va="center", fontsize=13.5, fontweight="bold", color="#22543D")
    ax.text(4.35, 3.67, "裝了幾盒後 → 最後也剩下 3 片", ha="left", va="center", fontsize=12.5, fontweight="bold", color="#276749")
    for i in range(3):
        draw_cookie(ax, 8.35 + i * 0.42, 3.67, r=0.15)

    # Challenge 1 & 2 & 3 at bottom
    chal = FancyBboxPatch((0.4, 0.35), 9.2, 2.5, boxstyle="round,pad=0.12,rounding_size=0.25",
                          facecolor="#FAF5FF", edgecolor="#805AD5", linewidth=2.2, zorder=2)
    ax.add_patch(chal)
    ax.text(5.0, 2.48, "小組跳躍大挑戰", ha="center", va="center", fontsize=14, fontweight="bold", color="#553C9A")
    ax.text(0.75, 1.92, "1. 這罐神秘餅乾（不到 50 片）可能有幾片？（請找出全部可能！）",
            ha="left", va="center", fontsize=12.5, fontweight="bold", color="#2D3748")
    ax.text(0.75, 1.32, "2. 如果改裝成「每 4 片一盒」，最後會剩下幾片？為什麼？",
            ha="left", va="center", fontsize=12.5, fontweight="bold", color="#2D3748")
    ax.text(0.75, 0.72, "3. 挑戰升級：如果餅乾最多有 100 片，還能推算出哪些神秘數字？",
            ha="left", va="center", fontsize=12.5, fontweight="bold", color="#6B46C1")

    out = os.path.join(OUT_DIR, "02_跳躍任務_神秘餅乾罐線索.png")
    plt.tight_layout(pad=0.3)
    plt.savefig(out, dpi=220, facecolor="#FFFFFF")
    plt.close(fig)
    print("Saved:", out)


def make_strategies_diagram():
    fig, ax = plt.subplots(figsize=(9.5, 5.6), dpi=220)
    ax.set_xlim(0, 10)
    ax.set_ylim(0, 6.5)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    ax.text(5.0, 6.15, "破解神秘餅乾罐：多元策略與結構對齊圖", ha="center", va="center",
            fontsize=15.5, fontweight="bold", color="#1A365D")

    # Top panel: Two sequences matching
    p1 = FancyBboxPatch((0.3, 3.6), 9.4, 2.2, boxstyle="round,pad=0.1,rounding_size=0.2",
                        facecolor="#F7FAFC", edgecolor="#CBD5E0", linewidth=1.8)
    ax.add_patch(p1)
    ax.text(0.55, 5.45, "策略一／二：列表配對 & 乘除互逆（先算「除數 × 商 + 3」）",
            ha="left", va="center", fontsize=12.5, fontweight="bold", color="#2B6CB0")

    seq6 = [3, 9, 15, 21, 27, 33, 39, 45]
    seq8 = [3, 11, 19, 27, 35, 43]
    ax.text(0.55, 4.82, "÷6 餘 3：", ha="left", va="center", fontsize=12, fontweight="bold", color="#1A365D")
    for idx, val in enumerate(seq6):
        x = 1.9 + idx * 0.95
        is_hit = val in (3, 27)
        fc = "#FED7D7" if is_hit else "#EBF8FF"
        ec = "#C53030" if is_hit else "#63B3ED"
        b = FancyBboxPatch((x - 0.34, 4.55), 0.68, 0.52, boxstyle="round,pad=0.02,rounding_size=0.12",
                           facecolor=fc, edgecolor=ec, linewidth=2.2 if is_hit else 1.4)
        ax.add_patch(b)
        ax.text(x, 4.81, str(val), ha="center", va="center", fontsize=12.5,
                fontweight="bold", color="#C53030" if is_hit else "#2D3748")

    ax.text(0.55, 4.02, "÷8 餘 3：", ha="left", va="center", fontsize=12, fontweight="bold", color="#22543D")
    for idx, val in enumerate(seq8):
        x = 1.9 + idx * 1.15
        is_hit = val in (3, 27)
        fc = "#FED7D7" if is_hit else "#F0FFF4"
        ec = "#C53030" if is_hit else "#68D391"
        b = FancyBboxPatch((x - 0.34, 3.75), 0.68, 0.52, boxstyle="round,pad=0.02,rounding_size=0.12",
                           facecolor=fc, edgecolor=ec, linewidth=2.2 if is_hit else 1.4)
        ax.add_patch(b)
        ax.text(x, 4.01, str(val), ha="center", va="center", fontsize=12.5,
                fontweight="bold", color="#C53030" if is_hit else "#2D3748")

    # Bottom Left: Subtract 3 and align at 24
    p2 = FancyBboxPatch((0.3, 0.35), 4.85, 2.95, boxstyle="round,pad=0.1,rounding_size=0.2",
                        facecolor="#EBF8FF", edgecolor="#3182CE", linewidth=1.8)
    ax.add_patch(p2)
    ax.text(2.72, 2.98, "策略三：先拿走 3 片，找共同對齊點！",
            ha="center", va="center", fontsize=12, fontweight="bold", color="#1A365D")
    # Bar for 6x4=24 + 3
    for i in range(4):
        rect = patches.Rectangle((0.6 + i * 0.85, 2.1), 0.82, 0.45, facecolor="#90CDF4", edgecolor="#2B6CB0", lw=1.5)
        ax.add_patch(rect)
        ax.text(0.6 + i * 0.85 + 0.41, 2.32, "6", ha="center", va="center", fontsize=11, fontweight="bold", color="#1A365D")
    rem1 = patches.Rectangle((4.05, 2.1), 0.65, 0.45, facecolor="#FEB2B2", edgecolor="#C53030", lw=1.5)
    ax.add_patch(rem1)
    ax.text(4.37, 2.32, "剩3", ha="center", va="center", fontsize=10.5, fontweight="bold", color="#9B2C2C")

    # Bar for 8x3=24 + 3
    for i in range(3):
        rect = patches.Rectangle((0.6 + i * 1.133, 1.35), 1.10, 0.45, facecolor="#9AE6B4", edgecolor="#276749", lw=1.5)
        ax.add_patch(rect)
        ax.text(0.6 + i * 1.133 + 0.55, 1.57, "8", ha="center", va="center", fontsize=11, fontweight="bold", color="#22543D")
    rem2 = patches.Rectangle((4.05, 1.35), 0.65, 0.45, facecolor="#FEB2B2", edgecolor="#C53030", lw=1.5)
    ax.add_patch(rem2)
    ax.text(4.37, 1.57, "剩3", ha="center", va="center", fontsize=10.5, fontweight="bold", color="#9B2C2C")

    ax.text(2.3, 0.9, "24 片同時裝得完 6 和 8！", ha="center", va="center", fontsize=11.5, fontweight="bold", color="#2B6CB0")
    ax.text(2.72, 0.52, "24 + 3 = 27（或 0 + 3 = 3）", ha="center", va="center", fontsize=12, fontweight="bold", color="#C53030")

    # Bottom Right: 8 split into 4+4
    p3 = FancyBboxPatch((5.35, 0.35), 4.35, 2.95, boxstyle="round,pad=0.1,rounding_size=0.2",
                        facecolor="#F0FFF4", edgecolor="#2F855A", linewidth=1.8)
    ax.add_patch(p3)
    ax.text(7.52, 2.98, "小題 2：為什麼改「每 4 片一盒」也剩 3？",
            ha="center", va="center", fontsize=11.5, fontweight="bold", color="#22543D")
    # 8-box split into two 4-boxes
    b8 = FancyBboxPatch((5.7, 1.95), 1.5, 0.6, boxstyle="round,pad=0.04,rounding_size=0.12",
                        facecolor="#9AE6B4", edgecolor="#276749", lw=1.8)
    ax.add_patch(b8)
    ax.text(6.45, 2.25, "1 盒 (8片)", ha="center", va="center", fontsize=11.5, fontweight="bold", color="#22543D")
    ax.annotate("", xy=(7.75, 2.25), xytext=(7.28, 2.25),
                arrowprops=dict(arrowstyle="->", lw=2.2, color="#276749"))
    b4a = FancyBboxPatch((7.85, 1.95), 0.72, 0.6, boxstyle="round,pad=0.04,rounding_size=0.12",
                         facecolor="#C6F6D5", edgecolor="#276749", lw=1.6)
    b4b = FancyBboxPatch((8.68, 1.95), 0.72, 0.6, boxstyle="round,pad=0.04,rounding_size=0.12",
                         facecolor="#C6F6D5", edgecolor="#276749", lw=1.6)
    ax.add_patch(b4a)
    ax.add_patch(b4b)
    ax.text(8.21, 2.25, "4片", ha="center", va="center", fontsize=11, fontweight="bold", color="#22543D")
    ax.text(9.04, 2.25, "4片", ha="center", va="center", fontsize=11, fontweight="bold", color="#22543D")
    ax.text(7.52, 1.32, "每盒 8 片剛好拆成 2 盒 4 片！", ha="center", va="center", fontsize=11.5, fontweight="bold", color="#276749")
    ax.text(7.52, 0.85, "3 盒 × 2 = 6 盒，多出來的還是 3 片", ha="center", va="center", fontsize=11, fontweight="bold", color="#2D3748")
    ax.text(7.52, 0.48, "27 ÷ 4 = 6（盒）… 3（片）", ha="center", va="center", fontsize=11.5, fontweight="bold", color="#C53030")

    out = os.path.join(OUT_DIR, "03_解法結構_四種策略比較圖.png")
    plt.tight_layout(pad=0.3)
    plt.savefig(out, dpi=220, facecolor="#FFFFFF")
    plt.close(fig)
    print("Saved:", out)


def make_number_line_diagram():
    fig, ax = plt.subplots(figsize=(9.2, 3.6), dpi=220)
    ax.set_xlim(-4, 106)
    ax.set_ylim(-0.6, 3.2)
    ax.axis("off")
    fig.patch.set_facecolor("#FFFFFF")

    ax.text(50, 2.85, "High Ceiling 結構發現：100 以內的神秘數字每 24 片出現一次！",
            ha="center", va="center", fontsize=14, fontweight="bold", color="#1A365D")

    # Main number line
    ax.plot([0, 102], [0.9, 0.9], color="#4A5568", lw=2.5, zorder=1)
    ax.plot([102], [0.9], marker=">", markersize=8, color="#4A5568")

    for t in [0, 24, 48, 72, 96, 100]:
        ax.plot([t, t], [0.78, 1.02], color="#718096", lw=1.6)
        ax.text(t, 0.48, str(t), ha="center", va="center", fontsize=10, color="#718096")

    hits = [3, 27, 51, 75, 99]
    for h in hits:
        ax.scatter([h], [0.9], s=140, color="#E53E3E", zorder=5)
        badge = FancyBboxPatch((h - 3.2, -0.35), 6.4, 0.55, boxstyle="round,pad=0.02,rounding_size=0.15",
                               facecolor="#FFF5F5", edgecolor="#C53030", lw=1.8, zorder=4)
        ax.add_patch(badge)
        ax.text(h, -0.08, str(h), ha="center", va="center", fontsize=12, fontweight="bold", color="#C53030", zorder=5)

    for a, b in zip(hits[:-1], hits[1:]):
        arc = FancyArrowPatch((a, 1.08), (b, 1.08), connectionstyle="arc3,rad=-0.38",
                              arrowstyle="-|>", mutation_scale=14, lw=2.0, color="#3182CE")
        ax.add_patch(arc)
        ax.text((a + b) / 2, 2.05, "+24", ha="center", va="center", fontsize=11.5, fontweight="bold", color="#2B6CB0",
                bbox=dict(boxstyle="round,pad=0.2", facecolor="#EBF8FF", edgecolor="#63B3ED", lw=1.2))

    out = os.path.join(OUT_DIR, "04_進階規律_100以內神秘數字線.png")
    plt.tight_layout(pad=0.3)
    plt.savefig(out, dpi=220, facecolor="#FFFFFF")
    plt.close(fig)
    print("Saved:", out)


if __name__ == "__main__":
    make_warmup_diagram()
    make_jumping_task_diagram()
    make_strategies_diagram()
    make_number_line_diagram()
