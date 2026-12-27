import csv
import json
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch

plt.rcParams.update({
    "font.family": "DejaVu Serif",
    "font.size": 8.5,
    "axes.edgecolor": "#333333",
    "axes.linewidth": 0.8,
    "savefig.dpi": 300,
    "savefig.bbox": "tight",
    "savefig.pad_inches": 0.06,
})

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
RES_DIR = os.path.join(BASE, "results", "v5")
OUT_DIR = os.path.join(BASE, "figures")
os.makedirs(OUT_DIR, exist_ok=True)

bundle = json.load(open(os.path.join(RES_DIR, "v5_full_results.json"), encoding="utf-8"))

def read_csv(name):
    with open(os.path.join(RES_DIR, name), encoding="utf-8") as f:
        return list(csv.DictReader(f))

# ============================================================================
# HÌNH 1 (V5): Sơ đồ quy trình TAME-Lite (bỏ K_cap thừa, ghi rõ M1-M5 nội bộ)
# ============================================================================
def make_fig1():
    fig, ax = plt.subplots(figsize=(7.6, 2.7))
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 42)
    ax.axis("off")

    def box(x, y, w, h, title, body, fc="#F8FAFC", ec="#1B365D", title_col="#1B365D"):
        p = FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.5,rounding_size=1.1",
                           facecolor=fc, edgecolor=ec, linewidth=1.0)
        ax.add_patch(p)
        ax.text(x + w / 2, y + h - 2.3, title, ha="center", va="top",
                fontsize=6.9, fontweight="bold", color=title_col)
        ax.text(x + w / 2, y + h - 5.8, body, ha="center", va="top",
                fontsize=5.45, color="#222222", linespacing=1.32)

    def arrow(x1, y1, x2, y2, label=None, lx=None, ly=None, rad=0.0):
        ax.annotate(
            "", xy=(x2, y2), xytext=(x1, y1),
            arrowprops=dict(arrowstyle="-|>,head_length=0.42,head_width=0.24",
                            color="#334155", lw=0.95, connectionstyle=f"arc3,rad={rad}"),
        )
        if label:
            ax.text(lx, ly, label, ha="center", va="center", fontsize=5.6,
                    color="#334155", style="italic",
                    bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.92))

    box(1.0, 24.5, 20.2, 14.8, "1. Đầu vào lượt j",
        "Đáp án S $\\in$ {0, 1}\nThời gian t, cờ thiếu RT\nCâu j thuộc thành phần k", fc="#EFF6FF", ec="#1D4ED8", title_col="#1E40AF")
    box(24.5, 24.5, 23.2, 14.8, "2. Xác suất kỳ vọng 3PL",
        "P = c + (1−c)/(1+10^((b−r)/400))\nc = 0,25 (giả định 4 chọn)\nNgân hàng b cố định", fc="#F8FAFC", ec="#334155", title_col="#0F172A")
    box(51.0, 24.5, 22.8, 14.8, "3. Trọng số tin cậy RT",
        "w(t) = α nếu t < τ (mặc định α=0)\nw(t) = 1 nếu t ≥ τ hoặc thiếu RT\nKhông khuếch đại (w ≤ 1)", fc="#FEF2F2", ec="#B91C1C", title_col="#991B1B")
    box(77.0, 24.5, 21.8, 14.8, "4. Cập nhật đối xứng",
        "K = K0 · w(t) (đối xứng)\nΔ = K · (S − P)\nrk ← rk + Δ (số thực)", fc="#ECFDF5", ec="#15803D", title_col="#166534")

    box(63.2, 2.8, 35.6, 14.8, "5. Lan tỏa năng lực (tùy chọn)",
        "L0: độc lập (mặc định) | L1: cố định có chặn\nL2_obs: Δrl = λ · ρ̂_obs · Δ (từ L0 hiệu chuẩn)", fc="#FFFBEB", ec="#B45309", title_col="#92400E")
    box(30.2, 2.8, 29.6, 14.8, "6. Kiểm tra bao phủ / dừng",
        "Lượt hợp lệ: t ≥ τ; bao phủ nk ≥ 2\nKhuyến nghị chạy đủ 15 câu khi có RG", fc="#F5F3FF", ec="#6D28D9", title_col="#5B21B6")
    box(1.0, 2.8, 23.2, 14.8, "7. Đầu ra hồ sơ",
        "Vector r (4 thành phần)\nMức nội bộ M1–M5\nCờ thiếu bao phủ (nk < 2)", fc="#F0FDF4", ec="#0F766E", title_col="#115E59")

    arrow(21.7, 31.9, 24.0, 31.9)
    arrow(48.2, 31.9, 50.5, 31.9)
    arrow(74.3, 31.9, 76.5, 31.9)
    arrow(87.9, 23.9, 87.9, 18.2)
    arrow(62.6, 10.2, 60.4, 10.2)
    arrow(29.6, 10.2, 24.8, 10.2, "Hết 15 câu", 27.2, 13.0)
    arrow(45.0, 18.2, 11.5, 23.9, "Chưa đủ 15 câu → lượt tiếp theo", 36.5, 21.3, rad=-0.07)

    out = os.path.join(OUT_DIR, "fig1_tame_lite_pipeline_v5.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 2 (V5): Độ vững E2 (B2, B3, P1, B6-4DHard, B6-4DMix, B6-1DStrat, B6-1DCAT)
# ============================================================================
def make_fig2():
    rows = read_csv("E2_robustness_v5.csv")
    fig, axes = plt.subplots(1, 3, figsize=(7.2, 2.85), sharey=True)
    plt.subplots_adjust(wspace=0.09, bottom=0.27)

    overlaps = [
        ("low", "(a) Chồng lấn thấp\n(trung vị RG 2,59 s)"),
        ("medium", "(b) Chồng lấn trung bình\n(trung vị RG 5,0 s)"),
        ("high", "(c) Chồng lấn cao\n(trung vị RG 8,0 s)"),
    ]
    series = [
        ("B2_avg", "B2: Elo không RT", "#94A3B8", ":", "x", 1.3),
        ("B3_avg", "B3: Elo lọc cứng (α=0)", "#1B365D", "-", "o", 2.0),
        ("P1_avg", "P1: Elo mềm (α=0,1)", "#3B82F6", "--", "v", 1.35),
        ("B6_4DHard_avg", "B6-4D: 4×IRT lọc cứng", "#D97706", "-.", "s", 1.65),
        ("B6_4DMix_avg", "B6-4DMix: 4×IRT hỗn hợp", "#C0392B", "-", "D", 1.75),
        ("B6_1DStrat_avg", "B6-1D: IRT-1D + RG", "#16A34A", ":", "^", 1.45),
        ("B6_1DCAT_avg", "B6-1D-CAT + RG", "#0E7490", "--", "P", 1.45),
    ]

    for ax, (ov, title) in zip(axes, overlaps):
        sub = [r for r in rows if r["overlap"] == ov]
        xs = [int(r["rgRatePct"]) for r in sub]
        for key, lbl, col, ls, mk, lw in series:
            ys = [float(r[key]) for r in sub]
            ax.plot(xs, ys, color=col, linestyle=ls, marker=mk, markersize=3.8, linewidth=lw, label=lbl)

        ax.set_title(title, fontsize=8.0, fontweight="bold", pad=5)
        ax.set_xlabel("Tỷ lệ đoán nhanh π (%)", fontsize=7.8)
        ax.set_xticks([0, 10, 20, 30, 40])
        ax.set_xlim(-2, 42)
        ax.set_ylim(112, 258)
        ax.tick_params(labelsize=7.5)
        ax.grid(True, linestyle=":", alpha=0.45, color="#AAAAAA")
        ax.spines["top"].set_visible(False)
        ax.spines["right"].set_visible(False)

    axes[0].set_ylabel(r"$\mathrm{RMSE}_{\mathrm{avg}}$ (điểm Elo, thấp hơn tốt hơn)", fontsize=7.9)
    handles, labels = axes[0].get_legend_handles_labels()
    fig.legend(handles, labels, loc="lower center", bbox_to_anchor=(0.5, -0.02),
               ncol=4, fontsize=6.5, frameon=True, facecolor="white", edgecolor="#CCCCCC")

    out = os.path.join(OUT_DIR, "fig2_rg_robustness_v5.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 3 (V5): (a) Đường biên E4 có/không ràng buộc bao phủ & (b) E3 L1 vs L2_obs
# ============================================================================
def make_fig3():
    e4_rows = read_csv("E4_stopping_v5.csv")
    e3_rows = read_csv("E3_correlation_v5.csv")
    e4 = {r["config"]: r for r in e4_rows}

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(7.2, 3.15))
    plt.subplots_adjust(wspace=0.30, bottom=0.36)

    # Panel (a): B3 fixed 8/10/12/15 + Guarded vs Unguarded ES (delta=40) + B6_4DHard_15
    Ls = [8, 10, 12, 15]
    y_b3 = [float(e4[f"B3_fixed_{L}"]["rmseAvg"]) for L in Ls]
    ax1.plot(Ls, y_b3, color="#1B365D", linestyle="-", marker="o", markersize=4.8, lw=1.8, label="B3 cố định 8–15 câu")

    ax1.scatter([15], [float(e4["B2_fixed_15"]["rmseAvg"])], color="#94A3B8", marker="x", s=50, zorder=5, label="B2 không RT (15 câu)")
    ax1.scatter([15], [float(e4["B6_4DHard_fixed_15"]["rmseAvg"])], color="#D97706", marker="s", s=42, zorder=5, label="B6-4DHard (15 câu)")
    ax1.scatter([15], [float(e4["B6_1DStrat_fixed_15"]["rmseAvg"])], color="#16A34A", marker="^", s=45, zorder=5, label="B6-1D + RG (15 câu)")
    ax1.scatter([float(e4["P2_ES_guard_d40"]["avgQ_mean"])], [float(e4["P2_ES_guard_d40"]["rmseAvg"])],
                color="#C0392B", marker="*", s=75, zorder=6, label="P2 dừng sớm có bao phủ (δ=40)")
    ax1.scatter([float(e4["P2_ES_noguard_d40"]["avgQ_mean"])], [float(e4["P2_ES_noguard_d40"]["rmseAvg"])],
                color="#7C3AED", marker="D", s=38, zorder=6, label="P2 không bao phủ (δ=40; thiếu 27,3%)")

    ax1.annotate("Thiếu bao phủ:\n59,1% (12 câu)", (12, y_b3[2]),
                 textcoords="offset points", xytext=(-36, 16), fontsize=6.4, color="#991B1B",
                 bbox=dict(boxstyle="round,pad=0.15", fc="white", ec="none", alpha=0.88),
                 arrowprops=dict(arrowstyle="->", color="#991B1B", lw=0.75))
    ax1.annotate("21,0% (15 câu)", (15, y_b3[3]),
                 textcoords="offset points", xytext=(-58, 13), fontsize=6.3, color="#991B1B",
                 bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.88),
                 arrowprops=dict(arrowstyle="->", color="#991B1B", lw=0.75))

    ax1.set_title("(a) Đường biên độ dài và dừng sớm (RG 20%)", fontsize=8.2, fontweight="bold", pad=5)
    ax1.set_xlabel("Số câu hỏi trung bình", fontsize=7.9)
    ax1.set_ylabel(r"$\mathrm{RMSE}_{\mathrm{avg}}$ (điểm Elo)", fontsize=7.9)
    ax1.set_xticks([8, 10, 12, 14, 15])
    ax1.set_ylim(148, 206)
    ax1.tick_params(labelsize=7.5)
    ax1.grid(True, linestyle=":", alpha=0.45, color="#AAAAAA")
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)
    ax1.legend(loc="upper center", bbox_to_anchor=(0.48, -0.26), ncol=2, fontsize=6.0,
               frameon=True, facecolor="white", edgecolor="#CCCCCC")

    # Panel (b): E3 Spillover Delta RMSE_4Skills vs L0 (RG 20%) with observable L2_obs
    e3_rg = [r for r in e3_rows if r["condition"] == "rapid_guessing"]
    profs = [("rho_00", "ρ = 0,0"), ("rho_03", "ρ = 0,3"), ("rho_07", "ρ = 0,7"), ("spiky", "Hồ sơ lệch\n(Spiky)")]
    x = np.arange(len(profs))
    w = 0.20
    vars_spec = [
        ("L1_010", "L1 (λ=0,10)", "#60A5FA", ""),
        ("L1_025", "L1 (λ=0,25)", "#1B365D", "///"),
        ("L1_050", "L1 (λ=0,50)", "#C0392B", "xxx"),
        ("L2_obs", "L2_obs (từ L0 hiệu chuẩn)", "#16A34A", "..."),
    ]
    for vi, (vk, vlbl, vcol, vhatch) in enumerate(vars_spec):
        vals = [float([r for r in e3_rg if r["profile"] == pk and r["variant"] == vk][0]["d4Sk_vs_L0"]) for pk, _ in profs]
        ax2.bar(x + (vi - 1.5) * w, vals, width=w, color=vcol, hatch=vhatch, edgecolor="#222222", linewidth=0.45, label=vlbl)

    ax2.axhline(0, color="#111111", linewidth=0.9)
    ax2.set_xticks(x)
    ax2.set_xticklabels([pl for _, pl in profs], fontsize=7.4)
    ax2.set_title("(b) Hiệu ứng lan tỏa theo tương quan (RG 20%)", fontsize=8.2, fontweight="bold", pad=5)
    ax2.set_xlabel("Cấu trúc năng lực 4 thành phần", fontsize=7.9)
    ax2.set_ylabel(r"$\Delta\mathrm{RMSE}_{\mathrm{4Sk}}$ so với L0 (âm là tốt hơn)", fontsize=7.7)
    ax2.set_ylim(-27, 27)
    ax2.tick_params(axis="y", labelsize=7.5)
    ax2.grid(axis="y", linestyle=":", alpha=0.45, color="#AAAAAA")
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)
    ax2.legend(loc="upper center", bbox_to_anchor=(0.50, -0.33), ncol=2, fontsize=6.2,
               frameon=True, facecolor="white", edgecolor="#CCCCCC")

    out = os.path.join(OUT_DIR, "fig3_frontier_and_corr_v5.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

# ============================================================================
# HÌNH 4 (V5): Ma trận nhầm lẫn chuẩn hóa theo hàng M1-M5 (B3 vs P2_Hard_L1)
# ============================================================================
def make_fig4():
    bands = ["M1", "M2", "M3", "M4", "M5"]
    m_b3 = bundle["E1"]["informative"]["models"]["B3_MultiEloHardRG"]
    m_p2 = bundle["E1"]["informative"]["models"]["P2_Hard_L1"]
    cm_b3 = np.array(m_b3["confusionMatrixTotal"], dtype=float)
    cm_p2 = np.array(m_p2["confusionMatrixTotal"], dtype=float)

    f1_b3 = f"{m_b3['macroF1']['mean']:.3f}".replace(".", ",")
    f1_p2 = f"{m_p2['macroF1']['mean']:.3f}".replace(".", ",")

    fig, axes = plt.subplots(1, 2, figsize=(6.9, 2.95), sharey=True)
    plt.subplots_adjust(wspace=0.14, right=0.89)

    panels = [
        (axes[0], cm_b3, f"(a) B3: Elo lọc cứng L0 (Macro-F1 = {f1_b3})"),
        (axes[1], cm_p2, f"(b) P2: Elo lọc cứng + L1 (Macro-F1 = {f1_p2})"),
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
                ax.text(c, r, f"{val:.1f}%".replace(".", ","), ha="center", va="center",
                        color=col, fontsize=7.4, fontweight=fw)

        y_lbls = [f"{bands[i]}\n(N={int(row_sums[i,0]):,})".replace(",", ".") for i in range(5)]
        ax.set_xticks(range(5))
        ax.set_xticklabels(bands, fontsize=8.0)
        ax.set_yticks(range(5))
        ax.set_yticklabels(y_lbls, fontsize=7.1)
        ax.set_xlabel("Mức nội bộ dự đoán (M1–M5)", fontsize=8.0)
        ax.set_title(title, fontsize=8.0, fontweight="bold", pad=5)

    axes[0].set_ylabel("Mức nội bộ thật (không tương đương CEFR)", fontsize=7.8)
    cbar_ax = fig.add_axes([0.92, 0.17, 0.02, 0.67])
    cbar = fig.colorbar(im, cax=cbar_ax)
    cbar.set_label("Tỷ lệ theo hàng (%)", fontsize=7.8)
    cbar.ax.tick_params(labelsize=7.3)

    out = os.path.join(OUT_DIR, "fig4_band_shrinkage_v5.png")
    fig.savefig(out)
    plt.close(fig)
    print("Saved:", out)

if __name__ == "__main__":
    make_fig1()
    make_fig2()
    make_fig3()
    make_fig4()
    print("ALL 4 V5 PUBLICATION FIGURES GENERATED.")
