import csv
import datetime
import json
import os
import shutil
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
RESEARCH_ROOT = os.path.abspath(os.path.join(SCRIPT_DIR, ".."))
RES_DIR = os.path.join(RESEARCH_ROOT, "results", "v5")
PARENT_BAIBAO = os.path.abspath(os.path.join(RESEARCH_ROOT, ".."))

TARGET_REBUTTAL = os.path.join(SCRIPT_DIR, "Bang_tra_loi_phan_bien_V7.docx")
TARGET_SUPP = os.path.join(SCRIPT_DIR, "Phu_luc_bo_sung_MC4_V7.docx")

def fv(val, dec=2):
    return f"{val:.{dec}f}".replace(".", ",")

def fvs(val, dec=2):
    s = f"{abs(val):.{dec}f}".replace(".", ",")
    return ("−" if val < 0 else "+") + s

def init_doc():
    doc = docx.Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(1.8)
    sec.bottom_margin = Cm(1.8)
    sec.left_margin = Cm(1.8)
    sec.right_margin = Cm(1.6)
    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.0)
    normal.font.color.rgb = RGBColor(0, 0, 0)
    return doc

def add_p(doc, text, size=10.0, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.LEFT, before=3, after=2):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.06
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    return p

def style_borders(tbl):
    tblPr = tbl._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "insideH", "left", "right", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)

def pad_cell(cell, top=26, bottom=26, left=50, right=50):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        n = OxmlElement(f"w:{m}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tcMar.append(n)
    tcPr.append(tcMar)

def build_table(doc, headers, rows, widths, center_cols=(), font_size=8.5):
    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    style_borders(tbl)
    hdr = tbl.rows[0]
    hdr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
    hdr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for ci, htext in enumerate(headers):
        c = hdr.cells[ci]
        c.width = Cm(widths[ci])
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        pad_cell(c, top=32, bottom=32)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        r = p.add_run(htext)
        r.font.name = "Times New Roman"
        r.font.size = Pt(font_size + 0.5)
        r.bold = True

    for rdata in rows:
        row = tbl.add_row() if False else None
    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
        for ci, val in enumerate(rdata):
            c = row.cells[ci]
            c.width = Cm(widths[ci])
            c.vertical_alignment = WD_ALIGN_VERTICAL.TOP if len(headers) == 3 else WD_ALIGN_VERTICAL.CENTER
            pad_cell(c)
            p = c.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else (WD_ALIGN_PARAGRAPH.JUSTIFY if len(headers) == 3 else WD_ALIGN_PARAGRAPH.LEFT)
            p.paragraph_format.space_before = Pt(0.8)
            p.paragraph_format.space_after = Pt(0.8)
            p.paragraph_format.line_spacing = 1.04
            r = p.add_run(val)
            r.font.name = "Times New Roman"
            r.font.size = Pt(font_size)
            if len(headers) == 3 and ci == 0:
                r.bold = True
    return tbl

def build_rebuttal():
    doc = init_doc()
    add_p(doc, "BẢNG GIẢI TRÌNH CHỈNH SỬA THEO THƯ PHẢN BIỆN VN_V6 (HOÀN THIỆN LÊN VN_V7)", size=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4)
    add_p(
        doc,
        "Bản thảo: Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng (VN_V7.docx, VN_V7_Blind.docx & Phu_luc_bo_sung_MC4_V7.docx)",
        size=9.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6,
    )
    add_p(
        doc,
        "Nhóm tác giả chân thành cảm ơn các góp ý chi tiết và xác đáng trong Thư phản biện VN_V6 (pbien_v6.docx). Tất cả 5 nhận xét chính (MC1–MC5), 4 điểm rà soát nhất quán trong bảng kiểm chứng của MC5, yêu cầu về gói tái lập mã nguồn và thể lệ hình thức HUIT (≤ 12 trang) đã được thực hiện đầy đủ trong bản thảo VN_V7.docx, bản ẩn danh VN_V7_Blind.docx, tài liệu bổ sung Phu_luc_bo_sung_MC4_V7.docx và gói mã nguồn tái lập độc lập.",
        size=9.8, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=6,
    )

    rows = [
        [
            "MC1\n(Kiểm tra K₀ chạm biên trên 260)",
            "Chạy thực nghiệm bổ sung mở rộng K₀ ∈ {110; 140; 170; 200; 230; 260; 290; 320; 360; 400; 450} trên tập hiệu chuẩn riêng (20001–20020) và kiểm tra độ nhạy độc lập trên E26 (60001–60050) qua run_v7_k0_check.ts. Kết quả: nếu chỉ tối ưu RMSE_avg, cực tiểu nội miền đạt tại K₀ = 360 (τ = 5,0 s) cho mọi α ∈ {0..0,4} (RG 20% RMSE_avg giảm xuống 162,0), nhưng RMSE_4Skills tăng vọt từ 228,1 lên 254,7 (+26,6 điểm) và Cao 40% xấu đi từ 210,8 lên 221,2. Do đó K₀ = 260 được giải thích rõ là trần thiết kế cân bằng điểm tổng và sai số từng kỹ năng; đồng thời chênh lệch P1 − B3 bất biến về dấu và độ lớn thực tiễn nhỏ trên toàn dải K₀ ∈ [220; 400].",
            "Bảng 1, Bảng 7 (Phần A), Mục 3.4, Mục 4; Bảng S2 trong Phu_luc_bo_sung_MC4_V7.docx; E5_k0_sensitivity_v7.csv."
        ],
        [
            "MC2\n(Đặc tả đầy đủ & gói tái lập thực tế)",
            "(i) Đồng bộ và bổ sung đầy đủ đặc tả khớp 100% mã nguồn trong Bảng 1 và Mục 2.2: cơ chế sinh đáp án không RG (P_3PL theo a_j), chuẩn hóa z_b = (b_j − 1400)/400, sai lệch một phía max(0, (b_j − r_ik)/400), tốc độ cá nhân τ_i từ z_r = (r̄_i − 1280)/250, hồ sơ Spiky (hoán vị ngẫu nhiên [+220, +220, −220, −220] + N(0,40²) trên nền cắt cụt N(1280,210²)), 3 nhiễu E6 (+0,55 cho τ_i khi r̄_i ≥ 1400; b̃_j cộng N(0,120²); a_j ~ clip(exp(N(0,0,35²)),0,45,2,2)), quy tắc L1 có chặn một chiều, L2_obs với λ = 0,35 và chặn |Δr_l| ≤ |Δ_ij| (nêu rõ hạn chế khi chuyển sang cấu trúc tương quan chưa biết), quy tắc lượt hợp lệ của thiếu RT trong bao phủ và cửa sổ W; (ii) đóng gói bộ mã nguồn tái lập độc lập (0 đường dẫn cứng, kèm questionBank_schema.json, v3_legacy/, package.json, 18/18 kiểm thử đơn vị PASS).",
            "Mục 2.2, Bảng 1, Lời cảm ơn & Tuyên bố; gói mã nguồn research/ (README.md, package.json, tests/ 18/18 PASS)."
        ],
        [
            "MC3\n(Phân biệt RMSE_avg vs RMSE_4Skills)",
            "Giữ song song cả RMSE_avg và RMSE_4Skills trong Tóm tắt (tiếng Việt và tiếng Anh), Mục 3.1, Mục 3.2, Mục 3.4 và Kết luận; loại bỏ hoàn toàn cách nói 'ngang RMSE_avg' và thay bằng 'tạo chênh lệch nhỏ về thực tiễn trên RMSE_avg nhưng kém 14,7–15,3 điểm ở RMSE_4Skills và ở 40% RG chồng lấn cao'.",
            "Tóm tắt, Mục 3.1, Mục 4, Abstract."
        ],
        [
            "MC4\n(Báo cáo đủ các kiểm định thống kê)",
            "Đối chiếu mã nguồn phát hiện họ hiệu chỉnh Holm–Bonferroni thực tế gồm 24 phép kiểm định khẳng định định trước (6 cặp × 4 điều kiện, gồm cả P2 − B2), không phải 20 cặp. Đã cập nhật đúng số 24 cặp trong Bảng 1 và Bảng 3, thêm hàng P2 − B2 vào Bảng 3, đồng thời cung cấp Bảng S1 đầy đủ cả 40 kiểm định (24 khẳng định + 16 thăm dò) kèm chênh lệch trung bình, SD, CI 95%, t, df = 199, p thô chính xác và p_Holm.",
            "Bảng 1, Bảng 3, Mục 3.1; Bảng S1 trong Phu_luc_bo_sung_MC4_V7.docx; E1_paired_full_mc4.csv."
        ],
        [
            "MC5\n(4 điểm rà soát nhất quán)",
            "(1) Mục 3.2: nêu rõ khoảng giảm 12,5–41,4 điểm của B3 trước B2 thuộc mức 40% RG qua ba chồng lấn, còn tính chung đủ 10–40% RG qua ba chồng lấn là 2,0–41,4 điểm (khớp E2_robustness_v5.csv); (2) Mục 3.4 & Bảng 7: tách riêng so sánh B3 với B6-4DHard (B3 thấp hơn cả 4 kịch bản trên RMSE_avg) và B6-4DMix (ghi nhận đủ cả hai trường hợp 4DMix nhỉnh hơn B3: giỏi làm nhanh RG 20% 171,2 vs 171,5 và sạch 0% 159,2 vs 159,3); (3) Mục 3.1 (H2): diễn giải chính xác cập nhật đối xứng chỉ triệt tiêu thành phần độ chệch do K bất đối xứng theo Mục 2.2, không bảo đảm độ chệch tổng thể bằng 0 khi RT phụ thuộc đáp án; (4) Mục 4 (H4): trình bày dừng sớm chỉ tiết kiệm 0,06 câu (B3) / 0,18 câu (P2) và tỷ lệ thiếu bao phủ 21,0% là hai quan sát đồng thời, không khẳng định thiếu bao phủ là nguyên nhân duy nhất.",
            "Mục 3.1, Mục 3.2, Mục 3.4, Bảng 7, Mục 4."
        ],
        [
            "Mục 3\n(Thể lệ HUIT, ≤ 12 trang, in đen trắng & khai báo AI)",
            "(i) Tinh gọn bố cục bảng/hình để toàn văn VN_V7 đạt 10–11 trang trong Word (giữ font 11 pt Times New Roman và đúng lề MAU_TapChi.doc, tạo khoảng đệm an toàn ≤ 12 trang kể cả trên trình kết xuất thay thế); (ii) Tóm tắt Việt ≤ 10 dòng và 5 từ khóa, Tóm tắt Anh và 5 từ khóa; (iii) giữ thứ tự trích dẫn [1]–[17] đơn điệu tăng và DOI đã kiểm; (iv) bổ sung hoa văn gạch chéo/chấm (hatching) cho cột Hình 3b để đọc rõ khi in đen trắng; (v) bổ sung tuyên bố minh bạch về công cụ hỗ trợ biên tập ngôn ngữ và định dạng; (vi) xuất kèm bản ẩn danh phản biện kín VN_V7_Blind.docx (0 rò rỉ danh tính).",
            "Toàn văn VN_V7.docx, VN_V7_Blind.docx, Hình 3b, Lời cảm ơn & Tuyên bố."
        ],
    ]
    build_table(doc, ["Mã nhận xét", "Nội dung chỉnh sửa đã thực hiện cho VN_V7", "Vị trí / Bằng chứng trong hồ sơ V7"], rows, [2.8, 10.2, 4.6], center_cols=(0,), font_size=8.6)

    cp = doc.core_properties
    cp.author = "Đinh Thị Tâm"
    cp.last_modified_by = "Đinh Thị Tâm"
    cp.created = datetime.datetime(2026, 12, 27, 10, 25, 0)
    cp.modified = datetime.datetime(2026, 12, 27, 10, 25, 0)
    doc.save(TARGET_REBUTTAL)
    if os.path.basename(PARENT_BAIBAO) == "BaiBao":
        shutil.copy2(TARGET_REBUTTAL, os.path.join(PARENT_BAIBAO, "Bang_tra_loi_phan_bien_V7.docx"))
    print("Built rebuttal:", TARGET_REBUTTAL)

def build_supplementary():
    doc = init_doc()
    add_p(doc, "TÀI LIỆU BỔ SUNG (SUPPLEMENTARY MATERIAL: VN_V7)", size=12.0, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=3)
    add_p(
        doc,
        "Bảng S1: Đầy đủ 40 phép kiểm định cặp đôi theo hạt giống tại E1 (MC4: 24 khẳng định và 16 thăm dò) và Bảng S2: Kiểm chứng mở rộng K₀ > 260 (MC1)",
        size=9.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6,
    )

    add_p(doc, "Bảng S1. Đầy đủ 40 phép kiểm định cặp đôi trên E1 (200 hạt giống 50001–50200, df = 199; hiệu chỉnh Holm–Bonferroni trên đủ họ 24 phép kiểm định khẳng định của RMSE_avg)", size=9.5, bold=True, before=3, after=3)
    mc4_rows = []
    with open(os.path.join(RES_DIR, "E1_paired_full_mc4.csv"), encoding="utf-8") as f:
        for r in csv.DictReader(f):
            fam = "Khẳng định (24)" if r["family"] == "confirmatory_24" else "Thăm dò (16)"
            cond_map = {"informative": "Informative", "weak": "Weak", "shuffled_null": "Shuffled/Null", "rapid_guessing": "RG 20%"}
            mc4_rows.append([
                fam,
                cond_map.get(r["condition"], r["condition"]),
                r["contrast"].replace(" - ", " − "),
                f"{fvs(float(r['meanDiff']))} [{fvs(float(r['ci95Low']))}; {fvs(float(r['ci95High']))}]",
                fv(float(r["tStat"]), 2),
                r["pRaw_exact"],
                "thăm dò" if r["pHolm_exact"] == "exploratory" else r["pHolm_exact"],
                f"{fvs(float(r['dRmse4_mean']))} [{fvs(float(r['dRmse4_ciL']))}; {fvs(float(r['dRmse4_ciH']))}]",
            ])
    build_table(
        doc,
        ["Nhóm", "Điều kiện", "Phép so sánh A − B", "ΔRMSE_avg [CI 95%]", "t (df=199)", "p thô", "p_Holm", "ΔRMSE_4Sk [CI 95%]"],
        mc4_rows,
        [2.05, 1.55, 2.75, 3.05, 1.25, 1.45, 1.45, 3.05],
        center_cols=(0, 1, 3, 4, 5, 6, 7),
        font_size=7.0,
    )

    add_p(doc, "Bảng S2. Kiểm chứng mở rộng tham số K₀ vượt biên 260 (MC1): Đường cong hiệu chuẩn (20 hạt giống 20001–20020) và độ nhạy độc lập trên E26 (50 hạt giống 60001–60050, τ = 5,0 s)", size=9.5, bold=True, before=8, after=3)
    k0_data = json.load(open(os.path.join(RES_DIR, "v7_k0_calibration_check.json"), encoding="utf-8"))
    s2_rows = []
    for r in k0_data["calibCurveAlpha0AtTau5"]:
        s2_rows.append([
            f"Hiệu chuẩn (α=0)", str(r["k0"]),
            fv(r["infAvg"]), fv(r["rgAvg"]), fv(r["jointScore"]),
            fv(r["inf4Sk"]), fv(r["rg4Sk"]), "Tập hiệu chuẩn 20001–20020",
        ])
    e26 = k0_data["independentE26Sensitivity"]
    for sc_key, sc_lbl in [("informative", "E26: Informative"), ("rapid_guessing_20", "E26: RG 20%"), ("high_overlap_40", "E26: Cao 40%"), ("fast_high_ability_clean", "E26: Giỏi sạch")]:
        for k0 in ("220", "260", "290", "320", "360", "400"):
            rec = e26[sc_key][k0]
            dp = rec["dP1_minus_B3_avg"]
            s2_rows.append([
                sc_lbl, k0,
                fv(rec["B3_rmseAvg"]["mean"]), fv(rec["P1_rmseAvg"]["mean"]),
                f"{fvs(dp['mean'])} [{fvs(dp['ci95Low'])}; {fvs(dp['ci95High'])}]",
                fv(rec["B3_rmse4Skills"]["mean"]), fv(rec["P1_rmse4Skills"]["mean"]),
                "Tập kiểm tra E26 (60001–60050)",
            ])
    build_table(
        doc,
        ["Kịch bản", "K₀", "Inf / B3 Avg", "RG / P1 Avg", "Joint / Δ(P1−B3) [CI 95%]", "Inf / B3 4Sk", "RG / P1 4Sk", "Phân hoạch"],
        s2_rows,
        [2.55, 0.9, 1.75, 1.75, 3.4, 1.75, 1.75, 2.75],
        center_cols=(1, 2, 3, 4, 5, 6),
        font_size=7.0,
    )

    cp = doc.core_properties
    cp.author = ""
    cp.last_modified_by = ""
    cp.created = datetime.datetime(2026, 12, 27, 10, 25, 0)
    cp.modified = datetime.datetime(2026, 12, 27, 10, 25, 0)
    doc.save(TARGET_SUPP)
    if os.path.basename(PARENT_BAIBAO) == "BaiBao":
        shutil.copy2(TARGET_SUPP, os.path.join(PARENT_BAIBAO, "Phu_luc_bo_sung_MC4_V7.docx"))
    print("Built supplementary:", TARGET_SUPP)

if __name__ == "__main__":
    build_rebuttal()
    build_supplementary()
