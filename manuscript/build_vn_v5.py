import datetime
import json
import os
import re
import shutil
import sys
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, SCRIPT_DIR)
from omml_helper import (
    mr, mtxt, msub, msup, mfrac, mdelim, mcases, macc, mbar,
    append_inline_math, add_display_equation,
)

RESEARCH_ROOT = os.path.abspath(os.path.join(SCRIPT_DIR, ".."))
RES_DIR = os.path.join(RESEARCH_ROOT, "results", "v5")
FIG_DIR = os.path.join(RESEARCH_ROOT, "figures")
TARGET_MAIN = r"D:\KLCN_UngDungHocTiengAnh\BaiBao\VN_V5.docx"
TARGET_MIRROR = os.path.join(SCRIPT_DIR, "VN_V5.docx")

bundle = json.load(open(os.path.join(RES_DIR, "v5_full_results.json"), encoding="utf-8"))
LOCK = bundle["metadata"]["lockedConfig"]
E1 = bundle["E1"]
E2 = bundle["E2"]
E3 = bundle["E3"]
E4 = bundle["E4"]["rapid_guessing"]
E5 = bundle["E5"]
E6 = bundle["E6"]

def fv(x, d=2):
    return f"{x:.{d}f}".replace(".", ",")

def fvs(x, d=2):
    return f"{x:+.{d}f}".replace(".", ",").replace("-", "\u2212")

def fi(n):
    return f"{int(round(n)):,}".replace(",", ".")

doc = docx.Document()

# ===========================================================================
# 1. PAGE SETUP & HEADERS (EXACT MAU_TapChi.doc / HUIT Journal of Science)
# ===========================================================================
sec = doc.sections[0]
sec.page_width = Cm(19.0)
sec.page_height = Cm(27.0)
sec.top_margin = Cm(1.7)
sec.bottom_margin = Cm(1.7)
sec.left_margin = Cm(2.5)
sec.right_margin = Cm(2.0)
sec.header_distance = Cm(1.27)
sec.footer_distance = Cm(1.27)
sec.different_first_page_header_footer = True
doc.settings.odd_and_even_pages_header_footer = True

def style_header_para(p, text):
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.0
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(11)
    r.italic = True
    pPr = p._p.get_or_add_pPr()
    pBdr = OxmlElement("w:pBdr")
    bottom = OxmlElement("w:bottom")
    bottom.set(qn("w:val"), "single")
    bottom.set(qn("w:sz"), "12")
    bottom.set(qn("w:space"), "2")
    bottom.set(qn("w:color"), "000000")
    pBdr.append(bottom)
    pPr.append(pBdr)

style_header_para(sec.first_page_header.paragraphs[0], "Tạp chí Khoa học Đại học Công Thương")
style_header_para(sec.header.paragraphs[0], "Tạp chí Khoa học Đại học Công Thương")
style_header_para(sec.even_page_header.paragraphs[0], "Đinh Thị Tâm")

normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(11)
normal.font.color.rgb = RGBColor(0, 0, 0)
rPr = normal.element.get_or_add_rPr()
rFonts = rPr.find(qn("w:rFonts"))
if rFonts is None:
    rFonts = OxmlElement("w:rFonts")
    rPr.insert(0, rFonts)
for attr in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
    rFonts.set(qn(attr), "Times New Roman")

# ===========================================================================
# 2. INLINE NATIVE WORD OMML MATH REGISTRY & COMPACT MAU HELPERS (<= 12 PAGES)
# ===========================================================================
INLINE_MATH = {
    "ri_vec": lambda: [
        msub(mr("r", bold=True, size_pt=10.5), mr("i", size_pt=10.5)), mr(" = ", size_pt=10.5),
        mdelim([msub(mr("r", size_pt=10.5), mr("i1", size_pt=10.5)), mr(", ", size_pt=10.5),
                msub(mr("r", size_pt=10.5), mr("i2", size_pt=10.5)), mr(", ", size_pt=10.5),
                msub(mr("r", size_pt=10.5), mr("i3", size_pt=10.5)), mr(", ", size_pt=10.5),
                msub(mr("r", size_pt=10.5), mr("i4", size_pt=10.5))]),
    ],
    "kj": lambda: [mr("k", size_pt=10.5), mdelim([mr("j", size_pt=10.5)])],
    "bj": lambda: [msub(mr("b", size_pt=10.5), mr("j", size_pt=10.5))],
    "Sij": lambda: [msub(mr("S", size_pt=10.5), mr("ij", size_pt=10.5)), mr(" ∈ ", size_pt=10.5), mdelim([mr("0, 1", size_pt=10.5)], "{", "}")],
    "rik_init": lambda: [msub(mr("r", size_pt=10.5), mr("ik", size_pt=10.5)), mr(" = 1250", size_pt=10.5)],
    "cj025": lambda: [msub(mr("c", size_pt=10.5), mr("j", size_pt=10.5)), mr(" = 0,25", size_pt=10.5)],
    "c025": lambda: [mr("c = 0,25", size_pt=10.5)],
    "c025en": lambda: [mr("c = 0.25", size_pt=10.5)],
    "c0": lambda: [mr("c = 0", size_pt=10.5)],
    "tau": lambda: [mr("τ", size_pt=10.5)],
    "tau5": lambda: [mr("τ = 5,0", size_pt=10.5), mtxt(" s", size_pt=10.5)],
    "alpha": lambda: [mr("α", size_pt=10.5)],
    "alpha0": lambda: [mr("α = 0", size_pt=10.5)],
    "alpha01": lambda: [mr("α = 0,1", size_pt=10.5)],
    "alpha_range": lambda: [mr("α ∈ [0, 1]", size_pt=10.5)],
    "w1": lambda: [mr("w = 1", size_pt=10.5)],
    "w0": lambda: [mr("w = 0", size_pt=10.5)],
    "wt_range": lambda: [mr("w", size_pt=10.5), mdelim([mr("t", size_pt=10.5)]), mr(" ∈ [0, 1]", size_pt=10.5)],
    "K0": lambda: [msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5))],
    "K0_260": lambda: [msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5)), mr(f" = {LOCK['p1K0']}", size_pt=10.5)],
    "Kq6": lambda: [msub(mr("K", size_pt=10.5), mr("q", size_pt=10.5)), mr(" = 6", size_pt=10.5)],
    "S_bern": lambda: [mr("S ~ ", size_pt=10.5), mtxt("Bernoulli", size_pt=10.5), mdelim([mr("P", size_pt=10.5)])],
    "EwSP": lambda: [mtxt("E", size_pt=10.5), mdelim([mr("w", size_pt=10.5), mdelim([mr("t", size_pt=10.5)]), mdelim([mr("S − P", size_pt=10.5)])], "[", "]")],
    "K1_K0": lambda: [msub(mr("K", size_pt=10.5), mr("1", size_pt=10.5)), mr(" = 180, ", size_pt=10.5), msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5)), mr(" = 99", size_pt=10.5)],
    "P0394": lambda: [mr("P ≈ 0,394", size_pt=10.5)],
    "lam": lambda: [mr("λ", size_pt=10.5)],
    "lam_set": lambda: [mr("λ ∈ ", size_pt=10.5), mdelim([mr("0; 0,10; 0,25; 0,50", size_pt=10.5)], "{", "}")],
    "L2_obs": lambda: [msub(mtxt("L2", size_pt=10.5), mtxt("obs", size_pt=9.5))],
    "L2_eq": lambda: [
        mr("Δ", size_pt=10.5), msub(mr("r", size_pt=10.5), mr("l", size_pt=10.5)), mr(" = λ · ", size_pt=10.5),
        msub(macc(mr("ρ", size_pt=10.5), "\u0302"), mtxt("obs,lk", size_pt=9.5)), mr(" · ", size_pt=10.5),
        msub(mr("Δ", size_pt=10.5), mr("ij", size_pt=10.5)),
    ],
    "nk2": lambda: [msub(mr("n", size_pt=10.5), mr("k", size_pt=10.5)), mr(" ≥ 2", size_pt=10.5)],
    "W3": lambda: [mr("W = 3", size_pt=10.5)],
    "d10": lambda: [mr("δ = 10", size_pt=10.5)],
    "d40": lambda: [mr("δ = 40", size_pt=10.5)],
    "ln10_400": lambda: [mfrac([mtxt("ln", size_pt=10.0), mdelim([mr("10", size_pt=10.0)])], [mr("400", size_pt=10.0)])],
    "prior_eap": lambda: [mtxt("N", size_pt=10.5), mdelim([mr("1300, ", size_pt=10.5), msup(mr("300", size_pt=10.5), mr("2", size_pt=10.5))])],
    "pi": lambda: [mr("π", size_pt=10.5)],
    "pi_grid": lambda: [mr("π ∈ ", size_pt=10.5), mdelim([mr("0, 10, 20, 30, 40", size_pt=10.5)], "{", "}"), mr("%", size_pt=10.5)],
    "rho_grid": lambda: [mr("ρ ∈ ", size_pt=10.5), mdelim([mr("0; 0,3; 0,7", size_pt=10.5)], "{", "}")],
    "rho0": lambda: [mr("ρ = 0,0", size_pt=10.5)],
    "rho03": lambda: [mr("ρ = 0,3", size_pt=10.5)],
    "rho07": lambda: [mr("ρ = 0,7", size_pt=10.5)],
    "lam010": lambda: [mr("λ = 0,10", size_pt=10.5)],
    "lam025": lambda: [mr("λ = 0,25", size_pt=10.5)],
    "lam050": lambda: [mr("λ = 0,50", size_pt=10.5)],
    "p_holm_lt": lambda: [msub(mr("p", size_pt=10.5), mtxt("Holm", size_pt=9.5)), mr(" < 0,001", size_pt=10.5)],
    "t_lt_tau": lambda: [mr("t < τ", size_pt=10.5)],
    "t_ge_tau": lambda: [mr("t ≥ τ", size_pt=10.5)],
    "p_rg_t": lambda: [msub(macc(mr("p", size_pt=10.5), "\u0302"), mtxt("RG", size_pt=9.5)), mdelim([mr("t", size_pt=10.5)])],
    "ten_m12": lambda: [msup(mr("10", size_pt=10.5), mr("−12", size_pt=10.5))],
    "rbar_i": lambda: [msub(mbar(mr("r", size_pt=10.5)), mr("i", size_pt=10.5))],
    "b3_locked": lambda: [
        msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5)), mr(f" = {LOCK['p1K0']}, τ = ", size_pt=10.5),
        mr(fv(LOCK["p1TauSec"], 1), size_pt=10.5), mtxt(" s, ", size_pt=10.5), mr("α = 0", size_pt=10.5),
    ],
    "p2_locked": lambda: [
        msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5)), mr(f" = {LOCK['p2K0']}, λ = ", size_pt=10.5),
        mr(fv(LOCK["p2SpilloverLambda"], 2), size_pt=10.5),
    ],
}

TOKEN_RE = re.compile(
    r"\[\[M:([A-Za-z0-9_]+)\]\]"
    r"|(ΔRMSE_4Skills|ΔRMSE_avg|RMSE_4Skills|RMSE_avg|RMSE_k)"
    r"|(K_0|K_q|R_0|p_Holm|n_k|b_j|a_j|L2_obs)"
)

def add_run(p, text, size=10.5, bold=False, italic=False, sub=False, sup=False):
    if not text:
        return
    r = p.add_run(text)
    r.font.name = "Times New Roman"
    r.font.size = Pt(size)
    r.bold = bold
    r.italic = italic
    if sub:
        r.font.subscript = True
    if sup:
        r.font.superscript = True

def add_rich(p, text, size=10.5, bold=False, italic=False):
    pos = 0
    for m in TOKEN_RE.finditer(text):
        if m.start() > pos:
            add_run(p, text[pos:m.start()], size=size, bold=bold, italic=italic)
        if m.group(1) is not None:
            append_inline_math(p, INLINE_MATH[m.group(1)]())
            pos = m.end()
            continue
        tok = m.group(0)
        if "_" in tok:
            h, t = tok.split("_", 1)
            add_run(p, h, size=size, bold=bold, italic=italic)
            add_run(p, t, size=size, bold=bold, italic=italic, sub=True)
        else:
            add_run(p, tok, size=size, bold=bold, italic=italic)
        pos = m.end()
    if pos < len(text):
        add_run(p, text[pos:], size=size, bold=bold, italic=italic)

def make_para(text=None, size=10.5, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
              before=2.5, after=1.5, first_line=None, hanging=None, left_indent=None, right_indent=None,
              keep_with_next=False):
    p = doc.add_paragraph()
    p.alignment = align
    pf = p.paragraph_format
    pf.line_spacing = 1.0
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    if left_indent is not None:
        pf.left_indent = Cm(left_indent)
    if right_indent is not None:
        pf.right_indent = Cm(right_indent)
    if first_line is not None:
        pf.first_line_indent = Cm(first_line)
    elif hanging is not None:
        pf.left_indent = Cm(hanging)
        pf.first_line_indent = Cm(-hanging)
    pf.keep_with_next = keep_with_next
    if text is not None:
        add_rich(p, text, size=size, bold=bold, italic=italic)
    return p

def body_para(text):
    return make_para(text, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2.5, after=1.5, first_line=0.75)

def h1(text, before=9, after=5):
    return make_para(text, size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after, keep_with_next=True)

def h2(text):
    return make_para(text, size=10.5, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=7, after=4, hanging=0.6, keep_with_next=True)

def set_table_borders_mau(table):
    tblPr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "bottom", "insideH", "left", "right", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "4")
        el.set(qn("w:space"), "0")
        el.set(qn("w:color"), "000000")
        borders.append(el)
    tblPr.append(borders)

def set_cell_margins(cell, top=16, bottom=16, left=42, right=42):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def add_mau_table(label, title, headers, rows, col_widths=None, center_cols=None, font_size=7.7, keep_together=True, bold_prefixes=("B3", "P2", "B6-4DMix")):
    center_cols = set(center_cols or [])
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(5)
    p_cap.paragraph_format.space_after = Pt(2.5)
    p_cap.paragraph_format.left_indent = Cm(0.8)
    p_cap.paragraph_format.right_indent = Cm(0.8)
    p_cap.paragraph_format.line_spacing = 1.0
    p_cap.paragraph_format.keep_with_next = True
    add_run(p_cap, label + " ", size=9.5, italic=True)
    add_rich(p_cap, title, size=9.5)

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    set_table_borders_mau(tbl)

    hdr_row = tbl.rows[0]
    trPr = hdr_row._tr.get_or_add_trPr()
    trPr.append(OxmlElement("w:tblHeader"))
    trPr.append(OxmlElement("w:cantSplit"))
    for ci, htext in enumerate(headers):
        cell = hdr_row.cells[ci]
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_margins(cell, top=20, bottom=20)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.keep_with_next = True
        add_rich(p, htext, size=font_size, bold=True)
        if col_widths:
            cell.width = Cm(col_widths[ci])

    for ri, rdata in enumerate(rows):
        row = tbl.rows[ri + 1]
        r_trPr = row._tr.get_or_add_trPr()
        r_trPr.append(OxmlElement("w:cantSplit"))
        is_last = (ri == len(rows) - 1)

        if len(rdata) == 1:
            merged = row.cells[0]
            for ci in range(1, len(headers)):
                merged = merged.merge(row.cells[ci])
            merged.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(merged, top=16, bottom=16)
            p = merged.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            p.paragraph_format.keep_with_next = True
            add_rich(p, rdata[0], size=font_size, bold=True, italic=True)
            continue

        is_bold_row = any(rdata[0].startswith(pref) for pref in bold_prefixes)
        for ci, val in enumerate(rdata):
            cell = row.cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=14, bottom=14)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0.8)
            p.paragraph_format.space_after = Pt(0.8)
            if keep_together and not is_last:
                p.paragraph_format.keep_with_next = True
            add_rich(p, val, size=font_size, bold=is_bold_row)
            if col_widths:
                cell.width = Cm(col_widths[ci])

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(2)
    sp.paragraph_format.line_spacing = 1.0
    return tbl

def add_mau_figure(filename, fig_label, fig_title, width_cm=13.5):
    img_path = os.path.join(FIG_DIR, filename)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(4)
    p_img.paragraph_format.space_after = Pt(2)
    p_img.paragraph_format.line_spacing = 1.0
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(1)
    p_cap.paragraph_format.space_after = Pt(5)
    p_cap.paragraph_format.left_indent = Cm(0.8)
    p_cap.paragraph_format.right_indent = Cm(0.8)
    p_cap.paragraph_format.line_spacing = 1.0
    add_run(p_cap, fig_label + " ", size=9.5, italic=True)
    add_rich(p_cap, fig_title, size=9.5)

# Shorthands from V5 verified JSON
M_INF = E1["informative"]["models"]
M_WEAK = E1["weak"]["models"]
M_NULL = E1["shuffled_null"]["models"]
M_RG = E1["rapid_guessing"]["models"]
P_RG = E1["rapid_guessing"]["paired"]
P_INF = E1["informative"]["paired"]
P_WEAK = E1["weak"]["paired"]
P_NULL = E1["shuffled_null"]["paired"]
MIX = LOCK["rtMixCalib"]

# ===========================================================================
# FRONT MATTER (HUIT MAU_TapChi.doc Page 1)
# ===========================================================================
p_title = make_para(None, size=13.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=12, after=10)
add_run(p_title, "ĐÁNH GIÁ ĐỘ VỮNG CỦA ELO ĐA CHIỀU TRƯỚC HÀNH VI ĐOÁN NHANH TRONG ĐÁNH GIÁ NĂNG LỰC TIẾNG ANH ĐẦU VÀO: NGHIÊN CỨU MÔ PHỎNG", size=13.5, bold=True)

p_auth = make_para(None, size=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
add_run(p_auth, "Đinh Thị Tâm", size=11.5, bold=True)
add_run(p_auth, "*", size=11.5, bold=True, sup=True)
add_run(p_auth, ", Đào Thanh Trọng, Lê Cường Quốc, Võ Nguyễn Khánh Quỳnh", size=11.5, bold=True)
make_para("Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
p_mail = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
add_run(p_mail, "*", size=10.5, sup=True)
add_run(p_mail, "Email: tamdt@huit.edu.vn", size=10.5)
make_para("Ngày nhận bài: .../.../2026; Ngày chấp nhận đăng: .../.../2026", size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=3)

# ===========================================================================
# TÓM TẮT (<= 230 words — honest V5 findings addressing MC1-MC7)
# ===========================================================================
h1("TÓM TẮT", before=8, after=4)
make_para(
    f"Hành vi đoán nhanh trong bài kiểm tra tiếng Anh đầu vào ngắn làm sai lệch mạnh ước lượng năng lực của cả "
    f"Elo lẫn IRT 3PL. Nghiên cứu mô phỏng này đánh giá độ vững của TAME-Lite, mô hình Elo đa chiều giữa các câu "
    f"hỏi trên bốn thành phần ngữ pháp, từ vựng, nghe, đọc với cập nhật đối xứng, tham số đoán mò [[M:c025]] và "
    f"trọng số thời gian nhị phân không khuếch đại. Trên giao thức tách rời hạt giống gồm 20 hạt giống hiệu chuẩn, "
    f"200 hạt giống kiểm tra chính và 50 hạt giống mở rộng tách biệt với 1.000 học viên ảo mỗi lần lặp, tại mức "
    f"nhiễm 20% đoán nhanh, lọc cứng mặc định [[M:alpha0]] đạt RMSE_avg {fv(M_RG['B3_MultiEloHardRG']['rmseAvg']['mean'])}, "
    f"giảm {fv(abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']))} điểm so với Elo không thời gian và chỉ lệch "
    f"{fvs(P_INF['B3_Hard - B2_NoRT']['dRmseAvg']['mean'])} điểm ở điều kiện sạch. Lọc cứng vượt trọng số mềm "
    f"[[M:alpha01]] ở mọi mức đoán nhanh dương; trọng số mềm chỉ nhỉnh hơn ở điều kiện sạch khi nhóm giỏi bị gắn "
    f"cờ nhầm. So với đối chứng 4×IRT 3PL đúng chiều, Elo lọc cứng ngang hoặc nhỉnh hơn nhẹ trên RMSE_avg ở chồng "
    f"lấn thấp nhưng kém 4×IRT lọc cứng và 4×IRT hỗn hợp hai trạng thái ở RMSE_4Skills và chồng lấn cao 40% đoán "
    f"nhanh. Thực nghiệm cũng làm rõ giới hạn lan tỏa quan sát, dừng sớm và co biên ở 5 mức nội bộ M1–M5.",
    size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, first_line=0.75
)
p_kw = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=3)
add_run(p_kw, "Từ khóa: ", size=10.5, italic=True)
add_run(p_kw, "Elo đa chiều, đoán nhanh, trọng số thời gian phản xạ, 4×IRT 3PL, nghiên cứu mô phỏng.", size=10.5)

# ===========================================================================
# 1. MỞ ĐẦU
# ===========================================================================
h1("1. MỞ ĐẦU")
body_para(
    "Trong ứng dụng tự học tiếng Anh trên di động, bài kiểm tra đầu vào ngắn cần ước lượng đồng thời bốn thành "
    "phần ngữ pháp, từ vựng, nghe và đọc trong giới hạn 10–15 câu hỏi. Các báo cáo khảo sát quốc tế cho thấy năng "
    "lực tiếng Anh của người học tại Việt Nam phân hóa rõ giữa các thành phần kỹ năng [1]–[3], nên quy kết quả về "
    "một điểm tổng đơn lẻ dễ che khuất thành phần yếu. Tuy nhiên, do bài kiểm tra đầu vào thường ít áp lực điểm số, "
    "hành vi bấm đoán nhanh xuất hiện phổ biến và kéo sai lệch ước lượng năng lực ở cả IRT 3PL lẫn Elo [4]–[7]."
)
body_para(
    "Nhiều công trình đã tích hợp tốc độ trả lời, hệ số K động hoặc năng lực đa chiều vào Elo giáo dục [8]–[11], "
    "[14]–[16]. Tuy vậy, ba vấn đề thực nghiệm vẫn chưa được làm sáng tỏ đầy đủ trong bối cảnh kiểm tra đầu vào "
    "ngắn có đoán nhanh: thứ nhất, nên dùng lọc cứng [[M:alpha0]] hay giảm trọng số mềm [[M:alpha01]] khi đối mặt "
    "đồng thời với tỷ lệ đoán nhanh cao và lỗi gắn cờ nhầm người giỏi làm nhanh; thứ hai, khi đặt Elo đa chiều cạnh "
    "các đối chứng IRT đúng chiều (4×IRT 3PL lọc ngưỡng và 4×IRT hỗn hợp hai trạng thái theo Wise và DeMars [17]) "
    "trên cùng lượt hỏi phân tầng và cùng thông tin thời gian, ranh giới hơn kém thực sự nằm ở đâu; thứ ba, cơ chế "
    "lan tỏa ước lượng thuần từ dữ liệu quan sát và dừng sớm có/không ràng buộc bao phủ hoạt động ra sao trên đề "
    "15 câu. Nghiên cứu mô phỏng này giải quyết bốn câu hỏi: (RQ1) Giảm trọng số đoán nhanh trong Elo đa chiều đối "
    "xứng cải thiện sai số bao nhiêu so với Elo không thời gian và các đối chứng 4×IRT cùng thông tin; (RQ2) Lọc "
    "cứng và trọng số mềm khác nhau ra sao qua điều kiện sạch, điều kiện rỗng, chồng lấn thời gian và nhóm giỏi "
    "làm nhanh; (RQ3) Lan tỏa cố định và lan tỏa ước lượng từ dữ liệu quan sát có ích hay gây hại trên cả RMSE_avg "
    "và RMSE_4Skills khi tương quan thay đổi; và (RQ4) Ràng buộc bao phủ từng thành phần ảnh hưởng thế nào đến "
    "dừng sớm ở đề 15 câu. Giả thuyết định hướng gồm: (H1) lọc đoán nhanh giảm sai số mạnh khi có nhiễu đoán nhanh; "
    "(H2) cập nhật đối xứng không khuếch đại loại bỏ chệch dương của K bất đối xứng; (H3) lan tỏa chỉ tạo cải thiện "
    "nhất quán trên cả hai thước đo khi tương quan dương phù hợp, còn lan tỏa mạnh gây hại ở tương quan thấp hoặc "
    "hồ sơ lệch; và (H4) dừng sớm không hữu ích trong ngân sách 15 câu có đoán nhanh, trong khi bỏ ràng buộc bao "
    "phủ làm trầm trọng thêm tình trạng thiếu bằng chứng. Toàn bộ kết quả thuộc phạm vi mô phỏng có kiểm soát với "
    "lấy mẫu phân tầng cố định, sử dụng RMSE liên tục làm chỉ số chính và phân nhóm nội bộ M1–M5 không tương đương "
    "CEFR ngoại sinh [12]."
)

# ===========================================================================
# 2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU
# ===========================================================================
h1("2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU")
h2("2.1. Tổng quan nghiên cứu liên quan và định vị đóng góp")
body_para(
    "Trong tâm lý trắc lượng học, mô hình IRT 3PL [4], [5] ước lượng năng lực theo xác suất phản hồi có đoán mò "
    "và làm nền tảng cho chọn câu thích nghi CAT theo thông tin Fisher. Để khai thác thời gian phản xạ, van der "
    "Linden [6] xây dựng mô hình log-normal phân cấp; Wise và Kong [7] cùng Kong và cộng sự [13] đề xuất tách "
    "ngưỡng lượt đoán nhanh; còn Wise và DeMars [17] phát triển mô hình Effort-Moderated IRT chuyển xác suất đúng "
    "của lượt đoán nhanh về mức đoán mò ngẫu nhiên. Ở nhánh Elo giáo dục, Klinkenberg và cộng sự [8] cùng "
    "Vermeiren và cộng sự [9] khai thác tốc độ trả lời và K động trong Elo một chiều; Pelánek [14], Abdelrahman "
    "và cộng sự [15] cùng Bolsinova và cộng sự [16] tổng kết tính chất đo lường và độ ổn định chuỗi Elo; còn "
    "Vermeiren và cộng sự [10] (MERS/MELO, EDM 2025) và Zhang và cộng sự [11] đề xuất Elo đa chiều cho học tập "
    "trực tuyến và hiệu chỉnh câu hỏi. Điểm khác biệt cốt lõi cần phân rõ là bài toán ở đây thuộc loại đa chiều "
    "giữa các câu hỏi (mỗi câu đo đúng một trong bốn thành phần), khác với cấu trúc đa chiều trong từng câu hỏi "
    "của MERS/MELO [10] hay ma trận tải trọng của [11]. Nghiên cứu này không tuyên bố một thuật toán đột phá mới "
    "mà định vị là nghiên cứu mô phỏng về độ vững, lượng hóa ranh giới giữa lọc cứng và trọng số mềm trong Elo đa "
    "chiều đối xứng trước các đối chứng 1D-IRT, 4×IRT 3PL lọc ngưỡng và 4×IRT hỗn hợp hai trạng thái cùng thông tin."
)

h2("2.2. Đặc tả mô hình TAME-Lite, đối chứng 4×IRT 3PL và IRT hỗn hợp hai trạng thái")
body_para(
    "Ký hiệu [[M:ri_vec]] là vector năng lực bốn thành phần ngữ pháp, từ vựng, nghe, đọc của người học i, khởi tạo "
    "tại [[M:rik_init]]; câu hỏi j thuộc thành phần [[M:kj]] có độ khó [[M:bj]], đáp án [[M:Sij]]. Xác suất đúng "
    "kỳ vọng dạng Elo gắn giả định đoán mò [[M:cj025]] cho trắc nghiệm bốn lựa chọn được viết tại công thức (1):"
)
add_display_equation(
    doc,
    [
        msub(mr("P"), mr("ij")), mr(" = "), msub(mr("c"), mr("j")), mr(" + "),
        mfrac(
            [mr("1 − "), msub(mr("c"), mr("j"))],
            [mr("1 + "), msup(mr("10"), mfrac([msub(mr("b"), mr("j")), mr(" − "), msub(mr("r"), mr("ik"))], [mr("400")]))],
        ),
    ],
    eq_num="(1)",
)
body_para(
    "Thay cho hàm bốn vùng có khuếch đại 1,5 của phiên bản nội bộ trước đây, TAME-Lite dùng hàm trọng số thời gian "
    "nhị phân không khuếch đại [[M:wt_range]] tại công thức (2) và quy tắc cập nhật đối xứng bằng số thực tại công "
    "thức (3), trong đó biên độ cập nhật tối đa bị chặn tự nhiên bởi [[M:K0]] mà không cần thêm cơ chế trần "
    "độc lập nào khác:"
)
add_display_equation(
    doc,
    [
        mr("w"), mdelim([mr("t")]), mr(" = "),
        mcases([
            ([mr("α")], [mtxt("nếu "), mr("t < τ")]),
            ([mr("1")], [mtxt("nếu "), mr("t ≥ τ"), mtxt(" hoặc thiếu RT")]),
        ]),
        mr(";     "),
        msub(mr("K"), mr("ij")), mr(" = "), msub(mr("K"), mr("0")), mr(" · w"), mdelim([msub(mr("t"), mr("ij"))]),
    ],
    eq_num="(2)",
)
add_display_equation(
    doc,
    [
        msub(mr("Δ"), mr("ij")), mr(" = "), msub(mr("K"), mr("ij")), mdelim([msub(mr("S"), mr("ij")), mr(" − "), msub(mr("P"), mr("ij"))]),
        mr(";     "),
        msub(mr("r"), mr("ik")), mr(" ← "), msub(mr("r"), mr("ik")), mr(" + "), msub(mr("Δ"), mr("ij")),
    ],
    eq_num="(3)",
)
body_para(
    "Khi dữ liệu thời gian bị thiếu hoặc không hợp lệ, hệ thống giữ [[M:w1]] kèm cờ đánh dấu thiếu RT và đối chiếu "
    "với phương án loại bỏ ở mục 3.4. Mọi thí nghiệm đơn phiên E1–E6 (kể cả độ khó khởi tạo nhiễu ở E6) giữ cố định "
    "ngân hàng độ khó [[M:bj]] để cô lập năng lực ước lượng học viên; bước cập nhật độ khó tham khảo [[M:Kq6]] chỉ "
    "dành cho hiệu chuẩn dài hạn ngoài phạm vi bài thi đơn phiên. Về mặt kỳ vọng có điều kiện, nếu P đã hiệu chuẩn, "
    "[[M:S_bern]] và hệ số K độc lập với đáp án S thì kỳ vọng biến thiên bằng 0; ngược lại, hệ số bất đối xứng theo "
    "đáp án gây độ chệch hệ thống theo công thức (4) (ví dụ với [[M:P0394]] và [[M:K1_K0]], kỳ vọng trôi dương đạt "
    "+19,34 Elo). Tuy vậy, do thời gian phản xạ trong mô phỏng có thể phụ thuộc đáp án S nên [[M:EwSP]] không mặc "
    "nhiên bằng 0 tổng quát; vì vậy độ chệch được kiểm chứng trực tiếp theo từng phân nhóm."
)
add_display_equation(
    doc,
    [
        mtxt("E"), mdelim([mr("Δ ∣ P")], "[", "]"), mr(" = P"), mdelim([mr("1 − P")]), mdelim([msub(mr("K"), mr("1")), mr(" − "), msub(mr("K"), mr("0"))]),
    ],
    eq_num="(4)",
)
body_para(
    "Để kiểm định H3 không rò rỉ năng lực tiềm ẩn, cơ chế lan tỏa gồm ba mức: L0 độc lập; L1 lan tỏa cố định có "
    "chặn với [[M:lam_set]]; và [[M:L2_obs]] theo công thức [[M:L2_eq]], trong đó ma trận tương quan thực nghiệm "
    "được ước lượng hoàn toàn từ các ước lượng Elo L0 quan sát được trên tập hiệu chuẩn riêng (20101–20120) chứ "
    "không dùng năng lực thật tiềm ẩn. Để kiểm định H4, quy tắc dừng sớm xét độ dao động lớn nhất trên bốn thành "
    "phần trong cửa sổ [[M:W3]] lượt hợp lệ (công thức 5) ở hai chế độ cùng ngưỡng δ: có ràng buộc bao phủ "
    "[[M:nk2]] mỗi thành phần và không có ràng buộc bao phủ (tổng lượt hợp lệ không dưới 8). Quy trình đầy đủ "
    "được minh họa tại Hình 1."
)
add_display_equation(
    doc,
    [
        msub(mr("d"), mr("k")), mr(" = "), mtxt("max"), mdelim([msub(mr("r"), mr("k")), mtxt(" trong "), mr("W")]),
        mr(" − "), mtxt("min"), mdelim([msub(mr("r"), mr("k")), mtxt(" trong "), mr("W")]),
        mr(";     "),
        msub(mtxt("max"), mr("k")), mr(" "), msub(mr("d"), mr("k")), mr(" ≤ δ"),
    ],
    eq_num="(5)",
)
add_mau_figure(
    "fig1_tame_lite_pipeline_v5.png",
    "Hình 1.",
    "Sơ đồ quy trình TAME-Lite với cập nhật đối xứng không khuếch đại, lan tỏa quan sát tùy chọn và cờ thiếu bao phủ",
    width_cm=13.8,
)
body_para(
    "Nhằm khắc phục lỗi đối chứng một chiều ở phiên bản trước, nghiên cứu triển khai rõ hai họ đối chứng IRT 3PL "
    "cùng lưới EAP 151 điểm [600; 2100] bước 10, tiên nghiệm [[M:prior_eap]], độ dốc [[M:ln10_400]] và [[M:c025]]: "
    "(i) họ 1D-IRT (B5-1D, B6-1D+RG ở chế độ phân tầng và CAT chọn câu theo thông tin Fisher, vốn là chính sách "
    "chọn câu khác nên chỉ dùng làm mốc tham chiếu), xuất một đại lượng đơn sao chép sang cả bốn thành phần khi "
    "tính RMSE_4Skills; và (ii) họ 4×IRT 3PL đa chiều giữa các câu hỏi trên đúng cùng 15 câu phân tầng gồm B5-4D "
    "không lọc, B6-4DHard lọc cứng Effort-Moderated ([[M:w0]] khi [[M:t_lt_tau]] theo Wise và DeMars [17]), "
    "B6-4DSoft giảm trọng số 0,1 và B6-4DMix dùng mô hình hỗn hợp hai trạng thái (công thức 6), trong đó xác suất "
    "hậu nghiệm đoán nhanh [[M:p_rg_t]] được khớp hoàn toàn không giám sát bằng EM log-normal hai thành phần trên "
    "dữ liệu RT hiệu chuẩn mà tuyệt đối không dùng nhãn đoán nhanh thật khi kiểm tra:"
)
add_display_equation(
    doc,
    [
        mr("L"), mdelim([msub(mr("S"), mr("ij")), mr(" = 1 ∣ "), msub(mr("θ"), mr("k")), mr(", "), msub(mr("t"), mr("ij"))]),
        mr(" = "), mdelim([mr("1 − "), msub(macc(mr("p"), "\u0302"), mtxt("RG")), mdelim([msub(mr("t"), mr("ij"))])]),
        msub(mr("P"), mtxt("3PL")), mdelim([msub(mr("θ"), mr("k")), mr(", "), msub(mr("b"), mr("j"))]),
        mr(" + "), msub(macc(mr("p"), "\u0302"), mtxt("RG")), mdelim([msub(mr("t"), mr("ij"))]), mr(" · "), msub(mr("c"), mr("j")),
    ],
    eq_num="(6)",
)

h2("2.3. Thiết kế mô phỏng tái lập, phân tách hạt giống và chỉ số đánh giá")
body_para(
    "Toàn bộ đặc tả sinh dữ liệu, lưới hiệu chuẩn, cấu hình đã khóa trước kiểm tra và phân tách hạt giống rời "
    "nhau hoàn toàn giữa hiệu chuẩn (20001–20020), ước lượng tương quan quan sát (20101–20120), kiểm tra chính E1 "
    "(50001–50200) và mở rộng E2–E6 (60001–60050) được tóm lược tại Bảng 1 nhằm bảo đảm tái lập đầy đủ và không "
    "chỉnh sửa thuật toán sau khi xem tập kiểm tra. Chỉ số chính là RMSE_avg, RMSE_4Skills, Bias và RMSE từng "
    "thành phần (công thức 7–8); các mức nội bộ M1–M5 phân theo trung bình thật [[M:rbar_i]] tại bốn mốc 1000, "
    "1200, 1400, 1600 chỉ phục vụ chẩn đoán thứ cấp. Trước khi chạy thực nghiệm, bộ 10 kiểm thử đơn vị gồm cả ví dụ "
    "tay xác minh công thức (7)–(8) (sai số dưới [[M:ten_m12]], khớp đẳng thức phương sai nội cá thể của 1D và "
    "hậu nghiệm 4 chiều tách biệt của 4×IRT) đều đạt 10/10."
)

t1_spec = [
    ["Ngân hàng & lấy câu", "100 câu trắc nghiệm 4 chọn (25 câu/thành phần; 20 câu/mức độ khó 900–1870, TB 1395,7). Lấy phân tầng 15 câu (3 câu/mức độ khó, cân bằng tối đa 4 thành phần) rồi xáo trộn theo hạt giống; CAT và phân tầng dùng chung hàm kết quả tiềm năng theo (seed, học viên, câu)."],
    ["Sinh năng lực thật", "Mặc định V3: nền chuẩn cắt cụt N(1280, 265²) trên [760; 1780], mỗi thành phần cộng N(0, 95²) và kẹp [700; 1790] (tương quan ngầm ≈ 0,89 trước kẹp). E3: MVN Cholesky 4D chuẩn N(1280, 265²) với ρ ∈ {0; 0,3; 0,7} và hồ sơ lệch Spiky (±220 Elo giữa cặp Ngữ pháp–Đọc và Từ vựng–Nghe)."],
    ["Sinh RT & đoán nhanh", "Lượt thường: log(t) = 2,95 + β_d·z_b − τ_i + γ·|z_b − z_r| + δ_err·I(S=0) + ε; Informative/RG: β_d=0,18, σ_τ=0,28, ρ(r,τ)=0,55, γ=0,35, δ_err=0,22, σ_ε=0,35; Weak: β_d=0,08, σ_τ=0,25, ρ=0,15, γ=0,10, δ_err=0,05, σ_ε=0,45; chặn dưới 0,5 s. Lượt đoán nhanh: Bernoulli(π), S~Bernoulli(0,25), log(t)~N(ln m, σ²); 3 chồng lấn: Thấp (2,59 s; 0,35), TB (5,0 s; 0,55), Cao (8,0 s; 0,70)."],
    ["Phân tách hạt giống", "Hiệu chuẩn: 20001–20020 (20×500); L2_obs quan sát: 20101–20120 (20×500); Kiểm tra chính E1: 50001–50200 (200×1.000); Mở rộng E2–E6: 60001–60050 (50×1.000, hoàn toàn rời nhau với E1)."],
    ["Lưới & cấu hình khóa", "Lưới: B1 K∈{25..80}; B2 K∈{75..260}; Elo-RG K_0∈{110..260}, τ∈{4,0; 5,0; 5,6; 6,5}, α∈{0; 0,1; 0,2}; IRT w∈{0; 0,1; 0,2; 0,4}; P2 K_0∈{110..220}, λ∈{0,10; 0,25; 0,50}. Tiêu chí: tối thiểu trung bình RMSE Inf & RG. Khóa: B1 K=45; B2 K=260; B3 K_0=260, τ=5,0 s, α=0 (P1 giữ α=0,1 để đối chiếu); B6-1D/4D w=0; P2 K_0=160, λ=0,50; EM hỗn hợp không giám sát: π̂=0,194, m̂_RG=2,53 s, m̂_Sol=25,34 s."],
    ["Thống kê & thiếu RT", "Suy luận ghép cặp theo hạt giống, khoảng tin cậy 95% phân phối t, hiệu chỉnh Holm-Bonferroni cho so sánh khẳng định. Thiếu RT: mặc định w=1 kèm cờ đánh dấu (đối chiếu loại bỏ ở E5). Nhãn RG thật chỉ dùng cho mốc Oracle chẩn đoán."],
]
add_mau_table(
    "Bảng 1.",
    "Đặc tả tái lập quy trình mô phỏng, phân tách hạt giống và cấu hình đã khóa trước kiểm tra (V5)",
    ["Hạng mục", "Đặc tả kỹ thuật và tham số khóa"],
    t1_spec,
    col_widths=[3.2, 11.3],
    center_cols=[],
    font_size=7.4,
    keep_together=True,
    bold_prefixes=(),
)

add_display_equation(
    doc,
    [
        msub(mtxt("RMSE"), mtxt("avg")), mr(" = "),
        msup(mdelim([mfrac([mr("1")], [mr("N")]), mr(" "), msub(mr("∑"), mr("i")), msup(mdelim([msub(macc(mbar(mr("r")), "\u0302"), mr("i")), mr(" − "), msub(mbar(mr("r")), mr("i"))]), mr("2"))], "[", "]"), mr("1/2")),
        mr(";     "),
        msub(mtxt("RMSE"), mtxt("4Skills")), mr(" = "),
        msup(mdelim([mfrac([mr("1")], [mr("4N")]), mr(" "), msub(mr("∑"), mr("i")), msub(mr("∑"), mr("k")), msup(mdelim([msub(macc(mr("r"), "\u0302"), mr("ik")), mr(" − "), msub(mr("r"), mr("ik"))]), mr("2"))], "[", "]"), mr("1/2")),
    ],
    eq_num="(7)",
)
add_display_equation(
    doc,
    [
        mtxt("Bias = "), mfrac([mr("1")], [mr("N")]), mr(" "), msub(mr("∑"), mr("i")), mdelim([msub(macc(mbar(mr("r")), "\u0302"), mr("i")), mr(" − "), msub(mbar(mr("r")), mr("i"))]),
        mr(";     "),
        msub(mtxt("RMSE"), mr("k")), mr(" = "),
        msup(mdelim([mfrac([mr("1")], [mr("N")]), mr(" "), msub(mr("∑"), mr("i")), msup(mdelim([msub(macc(mr("r"), "\u0302"), mr("ik")), mr(" − "), msub(mr("r"), mr("ik"))]), mr("2"))], "[", "]"), mr("1/2")),
    ],
    eq_num="(8)",
)

# ===========================================================================
# 3. KẾT QUẢ VÀ THẢO LUẬN
# ===========================================================================
h1("3. KẾT QUẢ VÀ THẢO LUẬN")
h2("3.1. Kết quả chính E1 trên 200 hạt giống mới và đối chứng IRT đúng chiều (4×IRT 3PL)")
body_para(
    "Bảng 2 tổng hợp hiệu năng (gồm RMSE_avg, RMSE_4Skills và dải RMSE từng thành phần ngữ pháp–từ vựng–nghe–đọc) "
    "trên 200 hạt giống mới (50001–50200) tại điều kiện sạch Informative và nhiễm 20% đoán nhanh, còn Bảng 3 trình "
    "bày các phép so sánh cặp đôi định trước kèm khoảng tin cậy 95% trên cả bốn điều kiện thời gian."
)

E1_SHOW = [
    ("B1_Classic1D", "B1: Classic Elo 1D (K = 45)"),
    ("B2_MultiEloNoRT", "B2: Multi-Elo c = 0,25, không RT"),
    ("B3_MultiEloHardRG", "B3: TAME-Lite lọc cứng (α = 0, mặc định)"),
    ("P1_SoftRG", "P1: TAME-Lite mềm (α = 0,1)"),
    ("P1_NoGuessing", "Cắt bỏ: TAME-Lite không đoán mò (c = 0)"),
    ("P2_Hard_L1", "P2: TAME-Lite lọc cứng + L1 (15 câu)"),
    ("B5_Irt4DStrat", "B5-4D: 4×IRT 3PL phân tầng (không RG)"),
    ("B6_Irt4DHardStrat", "B6-4DHard: 4×IRT 3PL lọc cứng (w = 0)"),
    ("B6_Irt4DMixStrat", "B6-4DMix: 4×IRT 3PL hỗn hợp 2 trạng thái"),
    ("B5_Irt1DStrat", "B5-1D: IRT 3PL 1D phân tầng (không RG)"),
    ("B6_Irt1DRgStrat", "B6-1D: IRT 3PL 1D phân tầng + RG"),
    ("B6_Irt1DRgCAT", "B6-1D-CAT: IRT 3PL 1D chọn câu Fisher + RG"),
    ("B7_TameFullV3", "B7: TAME-full V3 (mốc nội bộ cũ)"),
    ("B7_TameNoAsymK", "B7-noAsymK: V3 tắt K bất đối xứng"),
    ("O_OracleRG", "O: Oracle biết nhãn RG thật"),
]

t2_rows = []
for ckey, ctitle in [
    ("informative", "Điều kiện 1: Informative RT (0% đoán nhanh; mức đa số M3: 30,67% đúng, 77,57% trong ±1 mức)"),
    ("rapid_guessing", f"Điều kiện 4: Rapid-guessing 20% (trung vị RG 2,59 s; Precision = {fv(M_RG['B3_MultiEloHardRG']['rgPrecision']['mean']*100)}%, Recall = {fv(M_RG['B3_MultiEloHardRG']['rgRecall']['mean']*100)}%, FPR = {fv(M_RG['B3_MultiEloHardRG']['rgFpr']['mean']*100)}%)"),
]:
    t2_rows.append([ctitle])
    cm = E1[ckey]["models"]
    for mk, mlbl in E1_SHOW:
        s = cm[mk]
        sk_vals = [s["rmsePerSkill"][sk]["mean"] for sk in ("Grammar", "Vocabulary", "Listening", "Reading")]
        sk_rng = f"{fv(min(sk_vals), 1)}–{fv(max(sk_vals), 1)}"
        t2_rows.append([
            mlbl,
            f"{fv(s['rmseAvg']['mean'])} ± {fv(s['rmseAvg']['sd'])}",
            fv(s["rmse4Skills"]["mean"]),
            sk_rng,
            fvs(s["biasAvg"]["mean"], 1),
            fv(s["macroF1"]["mean"], 3),
            fv(s["weightedKappa"]["mean"], 3),
        ])

add_mau_table(
    "Bảng 2.",
    "Kết quả thực nghiệm chính E1 trên 200 hạt giống độc lập (50001–50200; N = 1.000 học viên ảo mỗi lần lặp; 15 câu cố định trừ B7 V3)",
    ["Mô hình", "RMSE_avg ± SD", "RMSE_4Skills", "Dải RMSE_k", "Bias", "Macro-F1", "w-Kappa"],
    t2_rows,
    col_widths=[5.25, 2.05, 1.5, 2.0, 1.15, 1.3, 1.25],
    center_cols=[1, 2, 3, 4, 5, 6],
    font_size=7.4,
    keep_together=False,
    bold_prefixes=("B3:", "P2:", "B6-4DMix:"),
)

t3_spec = [
    ("rapid_guessing", "RG 20%", "B3_Hard - B2_NoRT", "B3 (α = 0) − B2 (không RT)"),
    ("rapid_guessing", "RG 20%", "P1_Soft - B3_Hard", "P1 (α = 0,1) − B3 (α = 0)"),
    ("rapid_guessing", "RG 20%", "B3_Hard - B6_4DHard", "B3 (α = 0) − B6-4DHard"),
    ("rapid_guessing", "RG 20%", "B3_Hard - B6_4DMix", "B3 (α = 0) − B6-4DMix"),
    ("rapid_guessing", "RG 20%", "B3_Hard - P1_NoGuess", "B3 (c = 0,25) − Cắt bỏ (c = 0)"),
    ("rapid_guessing", "RG 20%", "P2_L1 - B7_V3", "P2 (L1) − B7 (V3)"),
    ("informative", "Informative", "B3_Hard - B2_NoRT", "B3 (α = 0) − B2 (không RT)"),
    ("informative", "Informative", "P1_Soft - B3_Hard", "P1 (α = 0,1) − B3 (α = 0)"),
    ("weak", "Weak", "B3_Hard - B2_NoRT", "B3 (α = 0) − B2 (không RT)"),
    ("shuffled_null", "Shuffled/Null", "B3_Hard - B2_NoRT", "B3 (α = 0) − B2 (không RT)"),
]
t3_rows = []
for ckey, clbl, pkey, plbl in t3_spec:
    pr = E1[ckey]["paired"][pkey]
    r = pr["dRmseAvg"]
    r4 = pr["dRmse4Skills"]
    ph = "< 0,001" if r.get("pValueHolm", "exploratory") != "exploratory" and float(r["pValueHolm"]) < 0.001 else "thăm dò"
    t3_rows.append([
        clbl,
        plbl,
        f"{fvs(r['mean'])} [{fvs(r['ci95Low'])}; {fvs(r['ci95High'])}]",
        f"{fvs(r4['mean'])} [{fvs(r4['ci95Low'])}; {fvs(r4['ci95High'])}]",
        ph,
    ])

add_mau_table(
    "Bảng 3.",
    "So sánh cặp đôi theo hạt giống (A − B; giá trị âm có lợi cho A) kèm khoảng tin cậy 95% trên 200 hạt giống",
    ["Điều kiện", "Phép so sánh A − B", "ΔRMSE_avg [CI 95%]", "ΔRMSE_4Skills [CI 95%]", "p_Holm"],
    t3_rows,
    col_widths=[1.85, 3.85, 3.7, 3.7, 1.4],
    center_cols=[2, 3, 4],
    font_size=7.6,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    f"Bảng 2 và Bảng 3 làm sáng tỏ bốn kết quả trọng tâm cho RQ1 và RQ2. Thứ nhất, tách bạch đối chứng IRT theo "
    f"đúng số chiều thay đổi hoàn toàn góc nhìn so sánh: các mô hình IRT 1D (B5-1D, B6-1D) gộp cả 15 câu vào một "
    f"năng lực đơn rồi sao chép sang bốn thành phần nên tận dụng trực tiếp tương quan ngầm cao của V3 (hiệu bình "
    f"phương RMSE_4Skills và RMSE_avg bằng đúng phương sai nội cá thể ≈ 6.578). Ngược lại, khi đối chứng đúng chiều "
    f"bằng 4×IRT 3PL trên cùng 15 câu phân tầng ở RG 20%, B3 lọc cứng đạt RMSE_avg {fv(M_RG['B3_MultiEloHardRG']['rmseAvg']['mean'])}, "
    f"giảm {fv(abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']))} điểm (9,56%, [[M:p_holm_lt]]) so với B2 không RT, "
    f"nhỉnh hơn nhẹ B6-4DHard ({fvs(P_RG['B3_Hard - B6_4DHard']['dRmseAvg']['mean'])}) và B6-4DMix "
    f"({fvs(P_RG['B3_Hard - B6_4DMix']['dRmseAvg']['mean'])}) trên RMSE_avg; tuy nhiên trên RMSE_4Skills, 4×IRT 3PL "
    f"({fv(M_RG['B6_Irt4DHardStrat']['rmse4Skills']['mean'])}–{fv(M_RG['B6_Irt4DMixStrat']['rmse4Skills']['mean'])}) vẫn "
    f"vượt B3 ({fv(M_RG['B3_MultiEloHardRG']['rmse4Skills']['mean'])}) tới 14,7–15,3 điểm nhờ điều chuẩn hậu nghiệm "
    f"về tiên nghiệm trên mỗi thành phần chỉ có 3–4 câu."
)
body_para(
    f"Thứ hai, kết quả bác bỏ giả định ưu thế của trọng số mềm: cả giai đoạn hiệu chuẩn lẫn kiểm tra E1 đều cho "
    f"thấy lọc cứng B3 ([[M:alpha0]]) vượt trọng số mềm P1 ([[M:alpha01]]) ở RG 20% với chênh lệch P1 − B3 bằng "
    f"{fvs(P_RG['P1_Soft - B3_Hard']['dRmseAvg']['mean'])} điểm RMSE_avg và {fvs(P_RG['P1_Soft - B3_Hard']['dRmse4Skills']['mean'])} "
    f"điểm RMSE_4Skills ([[M:p_holm_lt]]), chỉ kém trần Oracle {fv(P_RG['B3_Hard - O_Oracle']['dRmseAvg']['mean'])} điểm. "
    f"Thứ ba, các kiểm định cắt bỏ xác nhận rõ vai trò từng thành phần: bỏ đoán mò [[M:c0]] làm sai số tăng vọt "
    f"+32,89 điểm ở Informative và +21,17 điểm ở RG 20%; tắt K bất đối xứng trên B7 kéo Bias giảm từ +34,5 xuống "
    f"+3,5 ở Informative và từ +17,4 xuống −6,8 ở RG 20% (xác nhận H2); còn ở Informative, Weak và Shuffled/Null, "
    f"chênh lệch B3 − B2 nằm trong +0,10 đến +0,28 điểm (không có lợi thế ảo)."
)

h2("3.2. Độ vững theo tỷ lệ đoán nhanh và chồng lấn thời gian trước 4×IRT và IRT hỗn hợp (E2)")
body_para(
    "Hình 2 và Bảng 4 báo cáo thí nghiệm E2 trên 50 hạt giống tách biệt hoàn toàn với E1 (60001–60050), biến thiên "
    "tỷ lệ đoán nhanh [[M:pi_grid]] qua ba mức chồng lấn thời gian phản xạ, kèm khoảng tin cậy 95% ghép cặp cho "
    "P1 − B3 và B3 − B6-4DMix."
)
add_mau_figure(
    "fig2_rg_robustness_v5.png",
    "Hình 2.",
    "Diễn biến RMSE_avg theo tỷ lệ đoán nhanh π qua ba mức chồng lấn RT trên 50 hạt giống tách biệt (60001–60050)",
    width_cm=13.8,
)

t4_rows = []
for ov, ov_lbl in [("low", "Thấp (2,59 s)"), ("medium", "Trung bình (5,0 s)"), ("high", "Cao (8,0 s)")]:
    for pi_pct in (0, 20, 40):
        r = [x for x in E2 if x["overlap"] == ov and x["rgRatePct"] == pi_pct][0]
        dp = r["paired"]["dP1_B3_avg"]
        dm = r["paired"]["dB3_4M_avg"]
        t4_rows.append([
            ov_lbl,
            f"{pi_pct}%",
            f"{fv(r['B3']['avg']['mean'], 1)} / {fv(r['B3']['r4']['mean'], 1)}",
            f"{fv(r['B6_4DHard']['avg']['mean'], 1)} / {fv(r['B6_4DMix']['avg']['mean'], 1)}",
            f"{fv(r['B6_1DStrat']['avg']['mean'], 1)} / {fv(r['B6_1DCAT']['avg']['mean'], 1)}",
            f"{fvs(dp['mean'], 2)} [{fvs(dp['ci95Low'], 2)}; {fvs(dp['ci95High'], 2)}]",
            f"{fvs(dm['mean'], 2)} [{fvs(dm['ci95Low'], 2)}; {fvs(dm['ci95High'], 2)}]",
        ])

add_mau_table(
    "Bảng 4.",
    "Độ vững E2 trên 50 hạt giống độc lập (60001–60050): RMSE_avg / RMSE_4Skills và khoảng tin cậy 95% cặp đôi",
    ["Chồng lấn RT", "π RG", "B3 (Avg / 4Sk)", "B6-4DHard / 4DMix", "B6-1D / CAT", "Δ(P1 − B3) Avg [CI]", "Δ(B3 − 4DMix) Avg [CI]"],
    t4_rows,
    col_widths=[2.25, 0.85, 2.25, 2.35, 2.15, 2.3, 2.35],
    center_cols=[1, 2, 3, 4, 5, 6],
    font_size=7.4,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    "Hình 2 và Bảng 4 cho thấy hai kết luận sắc nét và bác bỏ suy rộng vội vàng về ưu thế phổ quát của Elo. "
    "Thứ nhất, ở mọi mức nhiễm dương (10–40%) qua cả ba mức chồng lấn, lọc cứng B3 ([[M:alpha0]]) đều vượt P1 "
    "([[M:alpha01]]) từ 0,09 đến 1,55 điểm Elo (CI 95% hoàn toàn dương). Thứ hai, tại chồng lấn cao và 40% đoán "
    "nhanh (Recall ngưỡng chỉ còn 25,1%), chỉ có các mô hình IRT 1D mới suy sụp mạnh (B6-1D vọt lên 249,8 và "
    "B6-1D-CAT lên 248,3, kém B3 tới 38–39 điểm) do tích lũy dày đặc lượt đoán nhanh lọt ngưỡng vào một hậu nghiệm "
    "duy nhất. Trái lại, các mô hình IRT 4 chiều giữ độ bền cao hơn hẳn: B6-4DHard đạt 204,6 và đặc biệt B6-4DMix "
    "hỗn hợp hai trạng thái đạt 200,7 (vượt B3 ở mức 210,8 tới 10,07 [9,54; 10,61] điểm RMSE_avg và 26,2 điểm "
    "RMSE_4Skills) nhờ chia đều hậu nghiệm trên bốn tiên nghiệm độc lập và giảm trọng số mềm ở vùng chồng lấn "
    "5–10 giây theo xác suất hậu nghiệm RT. Do đó, ưu thế của B3 chỉ mang tính có điều kiện so với B2 không RT "
    "(giảm 12,5–41,4 điểm) và so với cấu hình 1D-IRT khảo sát ở chồng lấn cao, chứ không vượt IRT 4 chiều hỗn hợp."
)

h2("3.3. Hiệu ứng lan tỏa với tương quan quan sát L2_obs (E3) và dừng sớm có/không bao phủ (E4)")
body_para(
    "Bảng 5 và Hình 3b trình bày thí nghiệm E3 trên bốn cấu trúc năng lực ở RG 20% (50 hạt giống 60001–60050), "
    "báo cáo đồng thời cả ΔRMSE_avg và ΔRMSE_4Skills kèm CI 95% cho L1 và [[M:L2_obs]] ước lượng thuần từ Elo L0 "
    "hiệu chuẩn (tương quan quan sát suy giảm do sai số đo lường ngắn 15 câu: −0,005; 0,066; 0,161; 0,050)."
)

t5_rows = []
for pk, plbl in [("rho_00", "Độc lập (ρ = 0,0)"), ("rho_03", "Tương quan vừa (ρ = 0,3)"), ("rho_07", "Tương quan cao (ρ = 0,7)"), ("spiky", "Hồ sơ lệch (Spiky)")]:
    sub = [x for x in E3 if x["condition"] == "rapid_guessing" and x["profile"] == pk]
    t5_rows.append([f"{plbl}: ρ thật = {fv(sub[0]['realizedRho'], 3)}; ρ̂ quan sát (từ L0 hiệu chuẩn) = {fv(sub[0]['obsCalibRho'], 3)}"])
    for vk, vlbl in [("L0_none", "L0 (λ = 0)"), ("L1_010", "L1 (λ = 0,10)"), ("L1_025", "L1 (λ = 0,25)"), ("L1_050", "L1 (λ = 0,50)"), ("L2_obs", "L2_obs (từ L0 hiệu chuẩn)")]:
        r = [x for x in sub if x["variant"] == vk][0]
        da = r["dAvgVsL0"]
        d4 = r["d4SkVsL0"]
        t5_rows.append([
            vlbl,
            fv(r["rmseAvg"]["mean"]),
            fv(r["rmse4Skills"]["mean"]),
            "Mốc chuẩn" if vk == "L0_none" else f"{fvs(da['mean'])} [{fvs(da['ci95Low'])}; {fvs(da['ci95High'])}]",
            "Mốc chuẩn" if vk == "L0_none" else f"{fvs(d4['mean'])} [{fvs(d4['ci95Low'])}; {fvs(d4['ci95High'])}]",
        ])

add_mau_table(
    "Bảng 5.",
    "Hiệu ứng lan tỏa L0, L1 và L2_obs (ước lượng từ dữ liệu quan sát) ở điều kiện Rapid-guessing 20% (50 hạt giống 60001–60050)",
    ["Cấu hình", "RMSE_avg", "RMSE_4Skills", "ΔRMSE_avg vs L0 [CI 95%]", "ΔRMSE_4Skills vs L0 [CI 95%]"],
    t5_rows,
    col_widths=[3.2, 1.55, 1.65, 4.05, 4.05],
    center_cols=[1, 2, 3, 4],
    font_size=7.4,
    keep_together=False,
    bold_prefixes=("L2_obs",),
)

body_para(
    "Bảng 5 xác nhận tinh tế giả thuyết H3 và cho thấy sự cần thiết phải báo cáo đồng thời hai chỉ số: tại "
    "[[M:rho0]], L1 với [[M:lam010]] giảm nhẹ RMSE_4Skills −1,55 điểm nhưng lại làm tăng RMSE_avg +5,30 điểm, còn "
    "[[M:lam050]] gây hại nghiêm trọng trên cả hai chỉ số (+40,76 RMSE_avg và +22,79 RMSE_4Skills; ở Spiky là "
    "+21,72 và +14,21). Lan tỏa L1 chỉ cải thiện nhất quán cả hai chỉ số khi tương quan đủ cao ([[M:rho07]], "
    "[[M:lam025]]: −3,61 RMSE_avg và −23,61 RMSE_4Skills). Đáng chú ý, [[M:L2_obs]] ước lượng hoàn toàn từ dữ liệu "
    "quan sát trên tập hiệu chuẩn tránh được hoàn toàn tổn hại ở [[M:rho0]] (−0,10 và +0,01), đồng thời cải thiện "
    "an toàn cả hai chỉ số ở Spiky (−0,14 và −0,64) lẫn [[M:rho07]] (−2,94 và −5,56)."
)

add_mau_figure(
    "fig3_frontier_and_corr_v5.png",
    "Hình 3.",
    "Đường biên độ dài và dừng sớm có/không ràng buộc bao phủ ở RG 20% (a) và hiệu ứng lan tỏa L1 vs L2_obs (b)",
    width_cm=13.8,
)

# Combined Table 6: Part A = E4 Guarded vs Unguarded ES; Part B = M1-M5 internal band recovery
e4m = {r["config"]: r for r in E4}
t6_rows = [
    ["Phần A: Đường biên độ dài và so sánh dừng sớm có vs không ràng buộc bao phủ (RG 20%, 50 hạt giống)"],
]
for k, lbl, show_cov in [
    ("B3_fixed_12", "B3 cố định 12 câu", True),
    ("B3_fixed_15", "B3 cố định 15 câu (khuyến nghị)", True),
    ("B3_ES_guard_d40", "B3 dừng sớm có bao phủ (δ = 40, n_k ≥ 2)", True),
    ("B3_ES_noguard_d40", "B3 dừng sớm không bao phủ (δ = 40, n_k ≥ 0)", True),
    ("P2_ES_guard_d40", "P2 (L1) dừng sớm có bao phủ (δ = 40)", True),
    ("P2_ES_noguard_d40", "P2 (L1) dừng sớm không bao phủ (δ = 40)", True),
    ("B6_4DHard_fixed_15", "B6-4DHard (4×IRT) cố định 15 câu", True),
]:
    r = e4m[k]
    es = "Không áp dụng" if "fixed" in k else f"{fv(r['earlyStopPct'], 2)}%"
    t6_rows.append([
        lbl,
        f"{fv(r['avgQ'])} ± {fv(r['sdQ'])}",
        fv(r["rmseAvg"]),
        fv(r["rmse4Skills"]),
        f"{fv(r['insuffCovPct'], 1)}%",
        es,
    ])
t6_rows.append(["Phần B: Độ nhạy Recall và độ chệch Bias theo 5 mức nội bộ M1–M5 (Informative, 200.000 học viên ảo; không tương đương CEFR)"])
cm_b3 = M_INF["B3_MultiEloHardRG"]["confusionMatrixTotal"]
cnts = [sum(row) for row in cm_b3]
band_defs = ["M1 (< 1000)", "M2 (1000–1199)", "M3 (1200–1399)", "M4 (1400–1599)", "M5 (≥ 1600)"]
for bi, bd in enumerate(band_defs):
    t6_rows.append([
        f"{bd}; N = {fi(cnts[bi])}",
        f"B3: {fv(M_INF['B3_MultiEloHardRG']['recallByBand'][bi]['mean'], 1)}%",
        f"P2: {fv(M_INF['P2_Hard_L1']['recallByBand'][bi]['mean'], 1)}%",
        f"4D: {fv(M_INF['B6_Irt4DHardStrat']['recallByBand'][bi]['mean'], 1)}%",
        f"Bias B3: {fvs(M_INF['B3_MultiEloHardRG']['biasByBand'][bi]['mean'], 1)}",
        f"Bias P2: {fvs(M_INF['P2_Hard_L1']['biasByBand'][bi]['mean'], 1)}",
    ])

add_mau_table(
    "Bảng 6.",
    "So sánh dừng sớm có/không ràng buộc bao phủ (Phần A) và hiện tượng co biên theo 5 mức nội bộ M1–M5 (Phần B)",
    ["Cấu hình / Mức nội bộ", "Câu TB / Rec B3", "RMSE_avg / Rec P2", "RMSE_4Skills / Rec 4D", "Thiếu bao phủ / Bias B3", "Dừng sớm / Bias P2"],
    t6_rows,
    col_widths=[4.45, 2.05, 1.9, 1.9, 2.1, 2.1],
    center_cols=[1, 2, 3, 4, 5],
    font_size=7.3,
    keep_together=True,
    bold_prefixes=("B3 cố định 15",),
)

add_mau_figure(
    "fig4_band_shrinkage_v5.png",
    "Hình 4.",
    "Ma trận nhầm lẫn chuẩn hóa theo hàng trên 5 mức nội bộ M1–M5 của B3 (a) và P2 (b) ở điều kiện Informative (200.000 học viên ảo)",
    width_cm=13.4,
)

body_para(
    "Phần A Bảng 6 và Hình 3a trả lời đầy đủ RQ4 và H4: dừng sớm không hữu ích trong ngân sách 15 câu có 20% đoán "
    "nhanh (ở [[M:d40]], B3 có bao phủ chỉ dừng 3,36%, tiết kiệm 0,06 câu; P2 dừng 9,24%, tiết kiệm 0,18 câu), "
    "đồng thời cả B3 lẫn B6-4DHard đều chịu cùng tỷ lệ 21,0% học viên thiếu tối thiểu 2 lượt hợp lệ trên ít nhất "
    "một thành phần (tăng lên 59,1% ở đề 12 câu). Khi gỡ bỏ ràng buộc bao phủ ở cùng [[M:d40]], tỷ lệ thiếu bao phủ "
    f"tăng thêm lên 23,5% ở B3 và 27,3% ở P2 kèm sai số tăng thêm +0,65 đến +1,28 điểm. Phần B Bảng 6 và Hình 4 "
    f"cũng cho thấy hiện tượng co biên rất rõ trên 5 mức nội bộ M1–M5 (Recall M5 của B3 chỉ "
    f"{fv(M_INF['B3_MultiEloHardRG']['recallByBand'][4]['mean'], 1)}%, Bias "
    f"{fvs(M_INF['B3_MultiEloHardRG']['biasByBand'][4]['mean'], 1)} Elo; kể cả 4×IRT cũng chỉ đạt Recall M5 rất "
    f"thấp do mỗi thành phần chỉ có 3–4 câu), xác nhận đề 15 câu chưa đủ bằng chứng để phân loại dứt khoát hai "
    f"biên mà chỉ nên dùng điểm liên tục kèm khoảng bất định hoặc cờ thiếu bao phủ."
)

h2("3.4. Độ nhạy tham số, xử lý thiếu thời gian phản xạ và kiểm định áp lực (E5–E6)")
e5m = {(r["param"], r["value"]): r for r in E5}
t7_rows = [
    ["Phần A: Độ nhạy tham số và thiếu RT của cấu hình B3 (50 hạt giống 60001–60050)"],
    ["Ngưỡng τ = 3,0 / 5,0 / 5,6 / 9,0 s", f"{fv(e5m[('tauSec','3')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','5')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','5.6')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','9')]['infRmseAvg'],1)}",
     f"{fv(e5m[('tauSec','3')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','5')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','5.6')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','9')]['rgRmseAvg'],1)}",
     "FPR: 0,00 / 0,17 / 0,34 / 3,97%"],
    ["Khởi tạo R_0 = 1100 / 1250 / 1350", f"{fv(e5m[('R0','1100')]['infRmseAvg'],1)} / {fv(e5m[('R0','1250')]['infRmseAvg'],1)} / {fv(e5m[('R0','1350')]['infRmseAvg'],1)}",
     f"{fv(e5m[('R0','1100')]['rgRmseAvg'],1)} / {fv(e5m[('R0','1250')]['rgRmseAvg'],1)} / {fv(e5m[('R0','1350')]['rgRmseAvg'],1)}",
     "Bias RG: −106,1 / −14,2 / +45,2"],
    ["Thiếu RT 10% & 30%: w = 1 vs loại bỏ", f"10%: {fv(e5m[('missingRT_weight1','10%')]['infRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','10%')]['infRmseAvg'],1)} | 30%: {fv(e5m[('missingRT_weight1','30%')]['infRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','30%')]['infRmseAvg'],1)}",
     f"10%: {fv(e5m[('missingRT_weight1','10%')]['rgRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','10%')]['rgRmseAvg'],1)} | 30%: {fv(e5m[('missingRT_weight1','30%')]['rgRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','30%')]['rgRmseAvg'],1)}",
     "w = 1 vượt 3,6–18,6 Elo (nhưng giữ cờ thiếu RT)"],
    ["Phần B: Kiểm định áp lực E6 (50 hạt giống 60001–60050; báo cáo B3, P1, B6-4DHard, B6-4DMix và Δ(P1 − B3))"],
    ["Độ khó nhiễu (±120 Elo, RG 20%)", f"B2: {fv(E6['cold_start_noisy_b120']['models']['B2']['rmseAvg']['mean'],1)} | B3: {fv(E6['cold_start_noisy_b120']['models']['B3']['rmseAvg']['mean'],1)}",
     f"4DHard: {fv(E6['cold_start_noisy_b120']['models']['B6_4DHard']['rmseAvg']['mean'],1)} | 4DMix: {fv(E6['cold_start_noisy_b120']['models']['B6_4DMix']['rmseAvg']['mean'],1)}",
     f"P1−B3: {fvs(E6['cold_start_noisy_b120']['paired_P1_minus_B3_avg']['mean'])} [{fvs(E6['cold_start_noisy_b120']['paired_P1_minus_B3_avg']['ci95Low'])}; {fvs(E6['cold_start_noisy_b120']['paired_P1_minus_B3_avg']['ci95High'])}]"],
    ["Giỏi làm nhanh (RG 20%; FPR 2,24%)", f"B2: {fv(E6['fast_high_ability']['models']['B2']['rmseAvg']['mean'],1)} | B3: {fv(E6['fast_high_ability']['models']['B3']['rmseAvg']['mean'],1)}",
     f"4DHard: {fv(E6['fast_high_ability']['models']['B6_4DHard']['rmseAvg']['mean'],1)} | 4DMix: {fv(E6['fast_high_ability']['models']['B6_4DMix']['rmseAvg']['mean'],1)}",
     f"P1−B3: {fvs(E6['fast_high_ability']['paired_P1_minus_B3_avg']['mean'])} [{fvs(E6['fast_high_ability']['paired_P1_minus_B3_avg']['ci95Low'])}; {fvs(E6['fast_high_ability']['paired_P1_minus_B3_avg']['ci95High'])}]"],
    ["Giỏi làm nhanh (Sạch 0%; FPR 2,27%)", f"B2: {fv(E6['fast_high_ability_clean']['models']['B2']['rmseAvg']['mean'],1)} | B3: {fv(E6['fast_high_ability_clean']['models']['B3']['rmseAvg']['mean'],1)}",
     f"4DHard: {fv(E6['fast_high_ability_clean']['models']['B6_4DHard']['rmseAvg']['mean'],1)} | 4DMix: {fv(E6['fast_high_ability_clean']['models']['B6_4DMix']['rmseAvg']['mean'],1)}",
     f"P1−B3: {fvs(E6['fast_high_ability_clean']['paired_P1_minus_B3_avg']['mean'])} [{fvs(E6['fast_high_ability_clean']['paired_P1_minus_B3_avg']['ci95Low'])}; {fvs(E6['fast_high_ability_clean']['paired_P1_minus_B3_avg']['ci95High'])}]"],
    ["Độ phân biệt biến thiên (RG 20%)", f"B2: {fv(E6['varying_disc_035']['models']['B2']['rmseAvg']['mean'],1)} | B3: {fv(E6['varying_disc_035']['models']['B3']['rmseAvg']['mean'],1)}",
     f"4DHard: {fv(E6['varying_disc_035']['models']['B6_4DHard']['rmseAvg']['mean'],1)} | 4DMix: {fv(E6['varying_disc_035']['models']['B6_4DMix']['rmseAvg']['mean'],1)}",
     f"P1−B3: {fvs(E6['varying_disc_035']['paired_P1_minus_B3_avg']['mean'])} [{fvs(E6['varying_disc_035']['paired_P1_minus_B3_avg']['ci95Low'])}; {fvs(E6['varying_disc_035']['paired_P1_minus_B3_avg']['ci95High'])}]"],
]
add_mau_table(
    "Bảng 7.",
    "Phân tích độ nhạy, xử lý thiếu RT (E5) và kiểm định áp lực (E6) trên 50 hạt giống độc lập (60001–60050)",
    ["Hạng mục khảo sát", "Informative / B2–B3", "RG 20% / 4×IRT", "Ghi nhận & Δ(P1 − B3) [CI 95%]"],
    t7_rows,
    col_widths=[4.0, 3.4, 3.55, 3.55],
    center_cols=[1, 2],
    font_size=7.3,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    "Bảng 7 làm rõ thêm điều kiện lựa chọn giữa lọc cứng và trọng số mềm: ở cả độ khó nhiễu ±120 Elo, độ phân biệt "
    "biến thiên lẫn nhóm giỏi làm nhanh có 20% đoán nhanh, B3 ([[M:alpha0]]) vẫn vượt nhẹ P1 ([[M:alpha01]]) và "
    "nhỉnh hơn 4×IRT trên RMSE_avg (kém 4×IRT khoảng 14–16 điểm trên RMSE_4Skills). Trọng số mềm P1 chỉ chứng tỏ "
    "lợi thế rõ ở kịch bản sạch không có đoán nhanh nhưng nhóm giỏi bị gắn cờ nhầm (FPR 2,27%, P1 − B3 = −0,56 Elo). "
    "Ở kịch bản thiếu RT 10–30%, đặt [[M:w1]] kèm cờ đánh dấu tốt hơn loại bỏ tới 11,8–18,6 điểm RMSE_avg do không "
    "mất tín hiệu đúng sai thật, song cần lưu ý giới hạn khi thiếu RT mang tính không ngẫu nhiên trong thực tế."
)

# ===========================================================================
# 4. KẾT LUẬN VÀ GIỚI HẠN
# ===========================================================================
h1("4. KẾT LUẬN VÀ GIỚI HẠN")
body_para(
    "Nghiên cứu đã đánh giá có kiểm soát độ vững của Elo đa chiều đối xứng giữa các câu hỏi (TAME-Lite) trước hành "
    "vi đoán nhanh trên giao thức tách rời hạt giống và đối chứng IRT đúng chiều. Bốn kết luận chính gồm: (1) lọc "
    "cứng đoán nhanh ([[M:alpha0]]) ở ngưỡng 5,0 giây là lựa chọn mặc định hiệu quả hơn trọng số mềm ([[M:alpha01]]) "
    "ở mọi mức đoán nhanh dương, giảm 17,72 điểm RMSE_avg (9,56%) so với Elo không thời gian ở RG 20% mà chỉ tổn "
    "thất 0,10–0,28 điểm ở các điều kiện sạch và rỗng; trọng số mềm chỉ hữu ích có điều kiện khi đoán nhanh rất hiếm "
    "nhưng tỷ lệ gắn cờ nhầm người giỏi cao; (2) khi đối chứng đúng 4 chiều độc lập trên cùng 15 câu phân tầng, Elo "
    "lọc cứng ngang hoặc nhỉnh hơn nhẹ 4×IRT 3PL trên RMSE_avg ở chồng lấn thấp, nhưng kém 4×IRT lọc cứng và đặc biệt "
    "4×IRT hỗn hợp hai trạng thái ở RMSE_4Skills và vùng chồng lấn cao 40% đoán nhanh (trái với 1D-IRT vốn suy sụp "
    "do dồn nhiễu vào một hậu nghiệm đơn); (3) lan tỏa cố định mạnh gây hại khi tương quan thấp hoặc hồ sơ lệch, còn "
    "[[M:L2_obs]] ước lượng thuần từ Elo L0 hiệu chuẩn giữ an toàn trên cả hai thước đo; và (4) dừng sớm không hữu "
    "ích ở đề 15 câu có 20% đoán nhanh do 21,0% học viên thiếu bao phủ tối thiểu từng thành phần."
)
body_para(
    "Bốn giới hạn cần nêu rõ: thứ nhất, toàn bộ bằng chứng thuộc phạm vi mô phỏng, điểm liên tục là đầu ra chính và "
    "5 mức nội bộ M1–M5 không phải bậc CEFR ngoại sinh hay căn cứ phân loại chính thức do co biên mạnh; thứ hai, "
    "kết quả so sánh với IRT chỉ áp dụng cho các cấu hình 1D-IRT, 4×IRT lọc ngưỡng và 4×IRT hỗn hợp EM đã khảo sát, "
    "chưa bao gồm MIRT tương quan đa chiều có hiệu chỉnh tham số câu hỏi đồng thời; thứ ba, ngưỡng thời gian dùng "
    "chung cho cả bốn thành phần chưa phân biệt độ dài đoạn đọc hay tệp nghe, và thiếu RT trong thực tế có thể không "
    "ngẫu nhiên; thứ tư, chưa đo thời gian thực thi trên thiết bị thật nên không suy luận về tốc độ phần cứng ngoài "
    "cấu trúc cập nhật giải tích gọn nhẹ của Elo. Nghiên cứu tiếp theo sẽ thí điểm trên người học thực tế có bài thi "
    "tham chiếu độc lập và ước lượng ngưỡng thời gian thích nghi theo từng dạng câu hỏi."
)

# ===========================================================================
# LỜI CẢM ƠN & TUYÊN BỐ THEO CHÍNH SÁCH HUIT (MC8)
# ===========================================================================
h1("LỜI CẢM ƠN VÀ CÁC TUYÊN BỐ", before=7, after=3)
body_para(
    "Nhóm tác giả xin cảm ơn Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh đã tạo điều "
    "kiện thuận lợi về môi trường học thuật trong quá trình thực hiện nghiên cứu. "
    "Tuyên bố về khả năng truy cập dữ liệu: toàn bộ dữ liệu tổng hợp theo hạt giống, tệp cấu hình khóa và kịch bản "
    "mô phỏng được lưu trữ bởi nhóm tác giả và sẵn sàng cung cấp cho Ban Biên tập cùng người phản biện khi có yêu "
    "cầu đối chiếu. Đóng góp của tác giả: Đinh Thị Tâm định hướng nghiên cứu, rà soát phương pháp và hiệu đính bản "
    "thảo; Đào Thanh Trọng thiết kế mô phỏng, thực thi thực nghiệm và phân tích kết quả; Lê Cường Quốc và Võ Nguyễn "
    "Khánh Quỳnh hỗ trợ chuẩn bị ngân hàng câu hỏi mô phỏng, kiểm tra số liệu và tổng quan tài liệu. Xung đột lợi "
    "ích: nhóm tác giả tuyên bố không có xung đột lợi ích nào liên quan đến nghiên cứu này."
)

# ===========================================================================
# TÀI LIỆU THAM KHẢO (17 verified DOIs incl. Wise & DeMars 2006)
# ===========================================================================
h1("TÀI LIỆU THAM KHẢO", before=7, after=3)
REFS = [
    ("[1]. EF Education First - EF English Proficiency Index 2024: A Ranking of 116 Countries and Regions by English Skills, EF Education First, Zurich, 2024.", None, ""),
    ("[2]. IELTS Partners (British Council, IDP: IELTS Australia, Cambridge University Press & Assessment) - Test Taker Performance 2023-2024, IELTS Research Reports, 2024.", None, ""),
    ("[3]. Educational Testing Service (ETS) - TOEFL iBT Test and Score Data Summary 2023, ETS, Princeton, NJ, 2024.", None, ""),
    ("[4]. Lord F. M. - Applications of Item Response Theory to Practical Testing Problems, Lawrence Erlbaum Associates, Hillsdale, NJ, 1980.", None, ""),
    ("[5]. van der Linden W. J. and Glas C. A. W. (Eds.) - Elements of Adaptive Testing, Springer, New York, 2010, https://doi.org/10.1007/978-0-387-85461-8.", None, ""),
    ("[6]. van der Linden W. J. - A hierarchical framework for modeling speed and accuracy on test items, Psychometrika ", "72", " (3) (2007) 287-308, https://doi.org/10.1007/s11336-006-1478-z."),
    ("[7]. Wise S. L. and Kong X. - Response time effort: A new measure of examinee motivation in computer-based tests, Applied Measurement in Education ", "18", " (2) (2005) 163-183, https://doi.org/10.1207/s15324818ame1802_2."),
    ("[8]. Klinkenberg S., Straatemeier M., and van der Maas H. L. J. - Computer adaptive practice of maths ability using a new item response model for on the fly ability and difficulty estimation, Computers & Education ", "57", " (2) (2011) 1813-1824, https://doi.org/10.1016/j.compedu.2011.02.003."),
    ("[9]. Vermeiren H., Hofman A. D., Bolsinova M., van der Maas H. L. J., and Van den Noortgate W. - Balancing stability and flexibility: investigating a dynamic K value approach for the Elo rating system in adaptive learning environments, User Modeling and User-Adapted Interaction ", "36", " (1) (2026) 4, https://doi.org/10.1007/s11257-025-09439-z."),
    ("[10]. Vermeiren H., Hofman A. D., and Bolsinova M. - Evaluating multidimensional extensions of the Elo rating systems for tracking ability in online learning environments, Proceedings of the International Conference on Educational Data Mining (EDM) (2025), https://zenodo.org/records/15870211.", None, ""),
    ("[11]. Zhang J., Yuan Y., Zhang F., and Li F. - A multidimensional Elo method for online item calibration, Frontiers in Psychology ", "17", " (2026) 1849155, https://doi.org/10.3389/fpsyg.2026.1849155."),
    ("[12]. Council of Europe - Common European Framework of Reference for Languages: Learning, Teaching, Assessment - Companion Volume, Council of Europe Publishing, Strasbourg, 2020.", None, ""),
    ("[13]. Kong X. J., Wise S. L., and Bhola D. S. - Setting the response time threshold parameter to differentiate solution behavior from rapid-guessing behavior, Educational and Psychological Measurement ", "67", " (4) (2007) 606-619, https://doi.org/10.1177/0013164406294779."),
    ("[14]. Pelánek R. - Applications of the Elo rating system in adaptive educational systems, Computers & Education ", "98", " (2016) 169-179, https://doi.org/10.1016/j.compedu.2016.03.017."),
    ("[15]. Abdelrahman G., Wang Q., and Nunes B. - Knowledge tracing: A survey, ACM Computing Surveys ", "55", " (11) (2023) 1-37, https://doi.org/10.1145/3569576."),
    ("[16]. Bolsinova M., Gergely B., and Brinkhuis M. J. S. - Keeping Elo alive: Evaluating and improving measurement properties of learning systems based on Elo ratings, British Journal of Mathematical and Statistical Psychology ", "79", " (1) (2026) 95-110, https://doi.org/10.1111/bmsp.12395."),
    ("[17]. Wise S. L. and DeMars C. E. - An application of item response time: The effort-moderated IRT model, Journal of Educational Measurement ", "43", " (1) (2006) 19-38, https://doi.org/10.1111/j.1745-3984.2006.00002.x."),
]
for pre, vol, suf in REFS:
    p = make_para(None, size=9.5, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0.6, left_indent=0.92)
    p.paragraph_format.first_line_indent = Cm(-0.70)
    add_run(p, pre, size=9.5)
    if vol:
        add_run(p, vol, size=9.5, bold=True)
        add_run(p, suf, size=9.5)

# ===========================================================================
# ABSTRACT & COMMITMENT BLOCK
# ===========================================================================
h1("ABSTRACT", before=8, after=4)
make_para(
    "ROBUSTNESS OF MULTIDIMENSIONAL ELO TO RAPID GUESSING IN ENGLISH PLACEMENT ASSESSMENT: A SIMULATION STUDY",
    size=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=1, after=5, keep_with_next=True
)
p_auth_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1, keep_with_next=True)
add_run(p_auth_en, "Dinh Thi Tam", size=10.5)
add_run(p_auth_en, "*", size=10.5, sup=True)
add_run(p_auth_en, ", Dao Thanh Trong, Le Cuong Quoc, Vo Nguyen Khanh Quynh", size=10.5)
make_para("Faculty of Information Technology, Ho Chi Minh City University of Industry and Trade", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1, keep_with_next=True)
p_mail_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=4, keep_with_next=True)
add_run(p_mail_en, "*", size=10.5, sup=True)
add_run(p_mail_en, "Email: tamdt@huit.edu.vn", size=10.5)

make_para(
    f"Rapid-guessing behavior in short, low-stakes English placement tests severely distorts ability estimates in "
    f"both Elo rating systems and three-parameter item response theory (IRT 3PL). This simulation study evaluates "
    f"TAME-Lite, a between-item four-component multidimensional Elo model covering grammar, vocabulary, listening, "
    f"and reading with symmetric updates, guessing-aware expectation ([[M:c025en]]), and binary response-time "
    f"weighting without amplification. Under a strictly disjoint seed protocol (20 calibration seeds, 200 main test "
    f"seeds, and 50 separate extended test seeds of 1,000 virtual learners each), default hard filtering (α = 0) "
    f"lowers RMSE_avg to {M_RG['B3_MultiEloHardRG']['rmseAvg']['mean']:.2f} under 20% rapid guessing, improving by "
    f"{abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']):.2f} Elo points over Elo without response times while "
    f"limiting clean-condition loss to {P_INF['B3_Hard - B2_NoRT']['dRmseAvg']['mean']:+.2f} points. Hard filtering "
    f"outperforms soft weighting (α = 0.1) across all positive rapid-guessing rates, whereas soft weighting helps "
    f"only under clean tests with falsely flagged fast high-ability learners. Against dimension-matched 4×IRT 3PL "
    f"baselines using the same response-time information, hard-filtered Elo matches or slightly edges 4×IRT on "
    f"RMSE_avg at low overlap but trails 4×IRT and unsupervised two-state mixture 4×IRT on RMSE_4Skills and under "
    f"40% rapid guessing with high overlap. Additional experiments delineate observable spillover limits, early-stopping "
    f"coverage constraints in 15-item tests, and boundary shrinkage across internal levels M1-M5.",
    size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=1, after=3, first_line=0.75
)
p_kw_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=3, after=5)
add_run(p_kw_en, "Keywords: ", size=10.5, italic=True)
add_run(p_kw_en, "multidimensional Elo, rapid guessing, response-time weighting, 4×IRT 3PL, simulation study.", size=10.5)

make_para("Tôi xin cam kết bài báo này chưa được đăng và gửi đăng ở bất kỳ tạp chí nào khác.", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=4, after=2, keep_with_next=True)
make_para("Tác giả:", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=1, keep_with_next=True)
make_para("\tHọ và tên: Đinh Thị Tâm", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=1, keep_with_next=True)
make_para("\tSố điện thoại liên hệ: ................................................", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=0)

cp = doc.core_properties
cp.author = "Đinh Thị Tâm"
cp.last_modified_by = "Đinh Thị Tâm"
cp.comments = ""
cp.title = "Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng"
cp.keywords = "Elo đa chiều, đoán nhanh, trọng số thời gian phản xạ, 4×IRT 3PL, nghiên cứu mô phỏng"
cp.created = datetime.datetime(2026, 12, 22, 22, 0, 0)
cp.modified = datetime.datetime(2026, 12, 22, 22, 10, 0)

doc.save(TARGET_MAIN)
shutil.copy2(TARGET_MAIN, TARGET_MIRROR)
print("Successfully built VN_V5.docx at:", TARGET_MAIN)
