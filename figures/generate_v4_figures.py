import csv
import json
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.patches import FancyBboxPatch

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
RES_DIR = os.path.abspath(os.path.join(SCRIPT_DIR, "..", "results", "summary"))
OUT_DIR = SCRIPT_DIR
os.makedirs(OUT_DIR, exist_ok=True)

bundle = json.load(open(os.path.join(RES_DIR, "v4_full_results.json"), encoding="utf-8"))

plt.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "DejaVu Serif"],
    "mathtext.fontset": "stix",
    "axes.edgecolor": "#333333",
    "axes.linewidth": 0.8,
    "xtick.color": "#222222",
    "ytick.color": "#222222",
    "text.color": "#111111",
    "figure.dpi": 300,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.07,
})

def read_csv_rows(fname):
    with open(os.path.join(RES_DIR, fname), encoding="utf-8") as f:
        return list(csv.DictReader(f))

# ============================================================================
# HÌNH 1: Sơ đồ quy trình thuật toán TAME-Lite (Section 12.3)
# ============================================================================
def make_fig1():
    fig, ax = plt.subplots(figsize=(7.5, 3.25))
    ax.set_xlim(0, 11.4)
    ax.set_ylim(0, 4.45)
    ax.axis("off")

    def box(x, y, w, h, title, sub, fc="#F8FAFC", ec="#1B365D", title_col="#1B365D", lw=1.15):
        p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.06,rounding_size=0.14",
                           facecolor=fc, edgecolor=ec, linewidth=lw, zorder=2)
        ax.add_patch(p)
        ax.text(x + w / 2, y + h * 0.72, title, ha="center", va="center",
                fontsize=7.9, fontweight="bold", color=title_col, zorder=3)
        ax.text(x + w / 2, y + h * 0.30, sub, ha="center", va="center",
                fontsize=6.7, color="#222222", linespacing=1.28, zorder=3)

    def arrow(x1, y1, x2, y2, col="#334155"):
        ax.annotate("", xy=(x2, y2), xytext=(x1, y1),
                    arrowprops=dict(arrowstyle="-|>,head_width=0.20,head_length=0.32", color=col, lw=1.1), zorder=4)

    # Top row: 4 well-spaced boxes
    box(0.10, 2.80, 2.35, 1.38, "1. Đầu vào lượt j",
        "Đáp án S ∈ {0, 1}\nThời gian t, cờ thiếu RT\nCâu j thuộc thành phần k".replace("∈", r"$\in$"),
        fc="#EFF6FF", ec="#1D4ED8", title_col="#1E3A8A")
    box(2.90, 2.80, 2.55, 1.38, "2. Xác suất kỳ vọng 3PL",
        "P = c + (1−c)/(1+10^((b−r)/400))\nc = 0,25 (giả định 4 chọn)\nNgân hàng b cố định",
        fc="#F8FAFC", ec="#1B365D")
    box(5.90, 2.80, 2.55, 1.38, "3. Trọng số tin cậy RT",
        "w(t) = α nếu t < τ (đoán nhanh)\nw(t) = 1 nếu t ≥ τ hoặc thiếu RT\nKhông khuếch đại (> 1)",
        fc="#FEF2F2", ec="#B91C1C", title_col="#991B1B")
    box(8.90, 2.80, 2.40, 1.38, "4. Cập nhật đối xứng",
        "K = min(Kcap, K0 · w(t))\nΔ = K · (S − P)\nrk ← rk + Δ (số thực)",
        fc="#F0FDF4", ec="#15803D", title_col="#166534")

    arrow(2.52, 3.49, 2.83, 3.49)
    arrow(5.52, 3.49, 5.83, 3.49)
    arrow(8.52, 3.49, 8.83, 3.49)

    # Bottom row: 3 well-spaced boxes
    box(7.55, 0.25, 3.75, 1.38, "5. Lan tỏa năng lực (tùy chọn)",
        "L0: độc lập (λ = 0)  |  L1: cố định có chặn\nL2: Δrl = λ · ρ̂lk · Δ (ρ̂ từ tập hiệu chuẩn)",
        fc="#FFFBEB", ec="#B45309", title_col="#92400E")
    box(3.55, 0.25, 3.45, 1.38, "6. Dừng sớm có bao phủ",
        "Lượt hợp lệ: t ≥ τ;  nk ≥ 2 mọi thành phần\nTổng hợp lệ ≥ 8 và maxk dk ≤ δ (cửa sổ W = 3)",
        fc="#F5F3FF", ec="#6D28D9", title_col="#5B21B6")
    box(0.10, 0.25, 2.55, 1.38, "7. Đầu ra hồ sơ",
        "Vector r (4 thành phần)\nPhân nhóm nội bộ A1–C1\nCờ thiếu bao phủ (nếu nk < 2)",
        fc="#ECFEFF", ec="#0E7490", title_col="#155E75")

    arrow(10.10, 2.72, 10.10, 1.71)
    arrow(7.48, 0.94, 7.07, 0.94)
    arrow(3.48, 0.94, 2.72, 0.94)
    ax.text(3.10, 1.24, "Dừng /\nhết 15 câu", ha="center", va="center", fontsize=6.4, color="#334155", style="italic")

    # Clean loop-back arrow in open corridor between rows
    ax.annotate("", xy=(1.28, 2.72), xytext=(5.28, 1.71),
                arrowprops=dict(arrowstyle="-|>,head_width=0.20,head_length=0.32",
                                connectionstyle="arc3,rad=-0.12", color="#64748B", lw=1.0, ls="--"), zorder=1)
    ax.text(4.65, 2.28, "Chưa thỏa dừng & j < 15 → câu tiếp theo", ha="center", va="center",
            fontsize=6.8, color="#475569", style="italic",
            bbox=dict(boxstyle="round,pad=0.15", facecolor="white", edgecolor="none", alpha=0.85))

    out = os.path.join(OUT_DIR, "fig1_tame_lite_pipeline.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 2: Đường RMSE_avg theo tỷ lệ RG (0..40%) x 3 mức chồng lấn RT (E2)
# ============================================================================
def make_fig2():
    rows = read_csv_rows("E2_robustness.csv")
    fig, axes = plt.subplots(1, 3, figsize=(7.0, 2.95), sharey=True)
    plt.subplots_adjust(wspace=0.08, bottom=0.27)

    ov_spec = [
        ("low", "(a) Chồng lấn thấp\n(trung vị RG 2,59 s)"),
        ("medium", "(b) Chồng lấn trung bình\n(trung vị RG 5,0 s)"),
        ("high", "(c) Chồng lấn cao\n(trung vị RG 8,0 s)"),
    ]
    series = [
        ("B2_rmse", "B2: Multi-Elo không RT", "#94A3B8", ":", "x", 1.5),
        ("B3_rmse", "B3: Multi-Elo lọc cứng (α=0)", "#64748B", "--", "v", 1.35),
        ("B7_V3_rmse", "B7: TAME-full (V3)", "#D97706", "-.", "d", 1.4),
        ("P1_rmse", "P1: TAME-Lite (L0)", "#1B365D", "-", "o", 2.0),
        ("P2_L1_rmse", "P2: TAME-Lite + L1", "#C0392B", "-", "s", 1.8),
        ("B6_Strat_rmse", "B6: IRT 3PL-Strat + RG", "#16A34A", "-.", "^", 1.5),
        ("B6_CAT_rmse", "B6: IRT 3PL-CAT + RG", "#0E7490", "--", "P", 1.5),
    ]

    for idx, (ov, title) in enumerate(ov_spec):
        ax = axes[idx]
        sub = [r for r in rows if r["overlap"] == ov]
        xs = [int(r["rgRatePct"]) for r in sub]

        # CI band for P1
        p1_lo = [float(r["P1_ciL"]) for r in sub]
        p1_hi = [float(r["P1_ciH"]) for r in sub]
        ax.fill_between(xs, p1_lo, p1_hi, color="#1B365D", alpha=0.14, zorder=1)

        for col_key, lbl, col, ls, mk, lw in series:
            ys = [float(r[col_key]) for r in sub]
            ax.plot(xs, ys, color=col, linestyle=ls, marker=mk, markersize=4.0, linewidth=lw, label=lbl, zorder=3)

        ax.set_title(title, fontsize=8.4, fontweight="bold", pad=5)
        ax.set_xlabel("Tỷ lệ đoán nhanh π (%)", fontsize=8.2)
        ax.set_xticks([0, 10, 20, 30, 40])
        ax.set_ylim(110, 256)
        ax.tick_params(labelsize=7.8)
        ax.grid(True, linestyle=":", alpha=0.45, color="#AAAAAA")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    axes[0].set_ylabel(r"$\mathrm{RMSE}_{\mathrm{avg}}$ (điểm Elo, thấp hơn tốt hơn)", fontsize=8.2)
    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(handles, labels, loc="lower center", ncol=4, bbox_to_anchor=(0.51, 0.01),
               fontsize=7.0, frameon=True, facecolor="white", edgecolor="#CCCCCC")

    out = os.path.join(OUT_DIR, "fig2_rg_robustness.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 3: Đường biên độ dài–sai số (E4) & Tác động lan tỏa theo tương quan (E3)
# ============================================================================
def make_fig3():
    e4_rows = read_csv_rows("E4_stopping.csv")
    e3_rows = read_csv_rows("E3_correlation.csv")

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.0, 3.65))
    plt.subplots_adjust(wspace=0.27, bottom=0.34)

    # Panel (a): E4 Accuracy-Length frontier at RG 20%
    rg_rows = [r for r in e4_rows if r["condition"] == "rapid_guessing"]
    Ls = [8, 10, 12, 15]
    for prefix, lbl, col, ls, mk in [
        ("B2_fixed", "B2: Elo không RT", "#94A3B8", ":", "x"),
        ("P1_fixed", "P1: TAME-Lite (L0)", "#1B365D", "-", "o"),
        ("P2_L1_fixed", "P2: TAME-Lite + L1", "#C0392B", "-", "s"),
        ("B6_Strat_fixed", "B6: IRT-Strat + RG", "#16A34A", "-.", "^"),
        ("B6_CAT_fixed", "B6: IRT-CAT + RG", "#0E7490", "--", "P"),
    ]:
        ys = [float([r for r in rg_rows if r["config"] == f"{prefix}_{L}"][0]["rmseAvg"]) for L in Ls]
        ax1.plot(Ls, ys, color=col, linestyle=ls, marker=mk, markersize=4.5, linewidth=1.6, label=lbl)

    # Plot P2_L1_ES_d40 star
    es40 = [r for r in rg_rows if r["config"] == "P2_L1_ES_d40"][0]
    ax1.scatter([float(es40["avgQ_mean"])], [float(es40["rmseAvg"])], color="#D97706", marker="*", s=70, zorder=6, label="P2 dừng sớm (δ=40)")

    # Annotate insufficient coverage % at L=12 and L=15
    p1_12 = [r for r in rg_rows if r["config"] == "P1_fixed_12"][0]
    p1_15 = [r for r in rg_rows if r["config"] == "P1_fixed_15"][0]
    ax1.annotate("Thiếu bao phủ:\n59,1% (12 câu)", (12, float(p1_12["rmseAvg"])),
                 textcoords="offset points", xytext=(-30, 32), fontsize=6.6, color="#991B1B",
                 bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="none", alpha=0.88),
                 arrowprops=dict(arrowstyle="->", color="#991B1B", lw=0.75))
    ax1.annotate("21,4%\n(15 câu)", (15, float(p1_15["rmseAvg"])),
                 textcoords="offset points", xytext=(-38, 16), fontsize=6.6, color="#991B1B",
                 bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.88),
                 arrowprops=dict(arrowstyle="->", color="#991B1B", lw=0.75))

    ax1.set_title("(a) Đường biên độ dài–sai số (RG 20%)", fontsize=8.6, fontweight="bold", pad=6)
    ax1.set_xlabel("Số câu hỏi trung bình", fontsize=8.3)
    ax1.set_ylabel(r"$\mathrm{RMSE}_{\mathrm{avg}}$ (điểm Elo)", fontsize=8.3)
    ax1.set_xticks([8, 10, 12, 14, 15])
    ax1.set_ylim(124, 222)
    ax1.tick_params(labelsize=7.8)
    ax1.grid(True, linestyle=":", alpha=0.45, color="#AAAAAA")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper center", bbox_to_anchor=(0.48, -0.22), ncol=2, fontsize=6.6,
               frameon=True, facecolor="white", framealpha=0.95, edgecolor="#CCCCCC")

    # Panel (b): E3 Spillover Delta RMSE_4Skills vs L0 across correlation structures (RG 20%)
    e3_rg = [r for r in e3_rows if r["condition"] == "rapid_guessing"]
    profs = [("rho_00", "ρ = 0,0"), ("rho_03", "ρ = 0,3"), ("rho_07", "ρ = 0,7"), ("spiky", "Hồ sơ lệch\n(Spiky)")]
    x = np.arange(len(profs))
    w = 0.20
    vars_spec = [
        ("L1_010", "L1 (λ=0,10)", "#60A5FA"),
        ("L1_025", "L1 (λ=0,25)", "#1B365D"),
        ("L1_050", "L1 (λ=0,50)", "#C0392B"),
        ("L2_calib", "L2 (ρ̂ hiệu chuẩn)", "#16A34A"),
    ]
    for vi, (vk, vlbl, vcol) in enumerate(vars_spec):
        vals = [float([r for r in e3_rg if r["profile"] == pk and r["variant"] == vk][0]["dRmse4_vs_L0"]) for pk, _ in profs]
        ax2.bar(x + (vi - 1.5) * w, vals, width=w, color=vcol, edgecolor="#222222", linewidth=0.45, label=vlbl)

    ax2.axhline(0, color="#111111", linewidth=0.9)
    ax2.set_xticks(x)
    ax2.set_xticklabels([pl for _, pl in profs], fontsize=7.6)
    ax2.set_title("(b) Hiệu ứng lan tỏa theo tương quan (RG 20%)", fontsize=8.6, fontweight="bold", pad=6)
    ax2.set_xlabel("Cấu trúc năng lực 4 thành phần", fontsize=8.3)
    ax2.set_ylabel(r"$\Delta\mathrm{RMSE}_{\mathrm{4Sk}}$ so với L0 (âm là tốt hơn)", fontsize=8.0)
    ax2.set_ylim(-28, 28)
    ax2.tick_params(axis="y", labelsize=7.8)
    ax2.grid(axis="y", linestyle=":", alpha=0.45, color="#AAAAAA")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper center", bbox_to_anchor=(0.50, -0.26), ncol=2, fontsize=6.7,
               frameon=True, facecolor="white", framealpha=0.95, edgecolor="#CCCCCC")

    out = os.path.join(OUT_DIR, "fig3_frontier_and_corr.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 4: Heatmap ma trận nhầm lẫn chuẩn hóa theo hàng (V3 vs TAME-Lite+L1)
# ============================================================================
def make_fig4():
    bands = ["A1", "A2", "B1", "B2", "C1"]
    cm_v3 = np.array(bundle["E1"]["informative"]["models"]["B7_TameFullV3"]["confusionMatrixTotal"], dtype=float)
    cm_p2 = np.array(bundle["E1"]["informative"]["models"]["P2_Lite_L1"]["confusionMatrixTotal"], dtype=float)

    fig, axes = plt.subplots(1, 2, figsize=(6.8, 3.15))
    plt.subplots_adjust(wspace=0.26, right=0.90)

    v3_f1 = f"{bundle['E1']['informative']['models']['B7_TameFullV3']['macroF1']['mean']:.3f}".replace(".", ",")
    p2_f1 = f"{bundle['E1']['informative']['models']['P2_Lite_L1']['macroF1']['mean']:.3f}".replace(".", ",")
    panels = [
        (axes[0], cm_v3, f"(a) B7: TAME-full V3 (Macro-F1 = {v3_f1})"),
        (axes[1], cm_p2, f"(b) P2: TAME-Lite + L1 (Macro-F1 = {p2_f1})"),
    ]

    im = None
    for ax, cm, title in panels:
        row_sums = cm.sum(axis=1, keepdims=True)
        pct = (cm / row_sums) * 100.0
        im = ax.imshow(pct, cmap="Blues", vmin=0, vmax=80, aspect="equal")

        for r in range(5):
            for c in range(5):
                val = pct[r, c]
                col = "white" if val >= 42 else "#111111"
                fw = "bold" if r == c else "normal"
                txt = f"{val:.1f}%".replace(".", ",")
                ax.text(c, r, txt, ha="center", va="center", color=col, fontsize=7.6, fontweight=fw)

        y_lbls = [f"{bands[i]}\n(N={int(row_sums[i,0]):,})".replace(",", ".") for i in range(5)]
        ax.set_xticks(range(5))
        ax.set_xticklabels(bands, fontsize=8.2)
        ax.set_yticks(range(5))
        ax.set_yticklabels(y_lbls, fontsize=7.3)
        ax.set_xlabel("Nhóm nội bộ dự đoán", fontsize=8.3)
        ax.set_title(title, fontsize=8.4, fontweight="bold", pad=6)

    axes[0].set_ylabel("Nhóm năng lực thật", fontsize=8.3)
    cbar_ax = fig.add_axes([0.92, 0.17, 0.02, 0.67])
    cbar = fig.colorbar(im, cax=cbar_ax)
    cbar.set_label("Tỷ lệ theo hàng (%)", fontsize=8.0)
    cbar.ax.tick_params(labelsize=7.5)

    out = os.path.join(OUT_DIR, "fig4_confusion_heatmap.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

if __name__ == "__main__":
    make_fig1()
    make_fig2()
    make_fig3()
    make_fig4()
    print("ALL 4 V4 PUBLICATION FIGURES GENERATED SUCCESSFULLY.")
