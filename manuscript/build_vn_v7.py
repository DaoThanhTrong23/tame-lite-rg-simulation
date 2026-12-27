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
TARGET_MAIN = os.path.join(SCRIPT_DIR, "VN_V7.docx")
TARGET_BLIND = os.path.join(SCRIPT_DIR, "VN_V7_Blind.docx")

bundle = json.load(open(os.path.join(RES_DIR, "v5_full_results.json"), encoding="utf-8"))
v6_alpha = json.load(open(os.path.join(RES_DIR, "v6_alpha_sweep.json"), encoding="utf-8"))
v7_k0 = json.load(open(os.path.join(RES_DIR, "v7_k0_calibration_check.json"), encoding="utf-8"))
LOCK = bundle["metadata"]["lockedConfig"]
E1 = bundle["E1"]
E2 = bundle["E2"]
E3 = bundle["E3"]
E4 = bundle["E4"]["rapid_guessing"]
E5 = bundle["E5"]
E6 = bundle["E6"]
SW = v6_alpha["sweep"]
K0_E26 = v7_k0["independentE26Sensitivity"]
MIX = LOCK["rtMixCalib"]

M_INF = E1["informative"]["models"]
M_RG = E1["rapid_guessing"]["models"]
P_RG = E1["rapid_guessing"]["paired"]
P_INF = E1["informative"]["paired"]

def fv(x, d=2):
    return f"{x:.{d}f}".replace(".", ",")

def fvs(x, d=2):
    return f"{x:+.{d}f}".replace(".", ",").replace("-", "\u2212")

def fi(n):
    return f"{int(round(n)):,}".replace(",", ".")

def build_manuscript(out_path, blind=False):
    doc = docx.Document()

    # 1. PAGE SETUP & HEADERS (EXACT MAU_TapChi.doc / HUIT Journal of Science)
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
    even_hdr = "Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh" if blind else "Đinh Thị Tâm"
    style_header_para(sec.even_page_header.paragraphs[0], even_hdr)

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

    # 2. INLINE NATIVE WORD OMML MATH REGISTRY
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
        "alpha_grid": lambda: [mr("α ∈ ", size_pt=10.5), mdelim([mr("0; 0,05; 0,10; 0,20; 0,40; 1,00", size_pt=10.5)], "{", "}")],
        "w1": lambda: [mr("w = 1", size_pt=10.5)],
        "w0": lambda: [mr("w = 0", size_pt=10.5)],
        "wt_range": lambda: [mr("w", size_pt=10.5), mdelim([mr("t", size_pt=10.5)]), mr(" ∈ [0, 1]", size_pt=10.5)],
        "K0": lambda: [msub(mr("K", size_pt=10.5), mr("0", size_pt=10.5))],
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
        "d40": lambda: [mr("δ = 40", size_pt=10.5)],
        "ln10_400": lambda: [mfrac([mtxt("ln", size_pt=10.0), mdelim([mr("10", size_pt=10.0)])], [mr("400", size_pt=10.0)])],
        "prior_eap": lambda: [mtxt("N", size_pt=10.5), mdelim([mr("1300, ", size_pt=10.5), msup(mr("300", size_pt=10.5), mr("2", size_pt=10.5))])],
        "pi_grid": lambda: [mr("π ∈ ", size_pt=10.5), mdelim([mr("0, 10, 20, 30, 40", size_pt=10.5)], "{", "}"), mr("%", size_pt=10.5)],
        "rho0": lambda: [mr("ρ = 0,0", size_pt=10.5)],
        "rho07": lambda: [mr("ρ = 0,7", size_pt=10.5)],
        "lam010": lambda: [mr("λ = 0,10", size_pt=10.5)],
        "lam025": lambda: [mr("λ = 0,25", size_pt=10.5)],
        "lam050": lambda: [mr("λ = 0,50", size_pt=10.5)],
        "p_holm_lt": lambda: [msub(mr("p", size_pt=10.5), mtxt("Holm", size_pt=9.5)), mr(" < 0,001", size_pt=10.5)],
        "t_lt_tau": lambda: [mr("t < τ", size_pt=10.5)],
        "p_rg_t": lambda: [msub(macc(mr("p", size_pt=10.5), "\u0302"), mtxt("RG", size_pt=9.5)), mdelim([mr("t", size_pt=10.5)])],
        "ten_m12": lambda: [msup(mr("10", size_pt=10.5), mr("−12", size_pt=10.5))],
        "ten_m5": lambda: [msup(mr("10", size_pt=10.5), mr("−5", size_pt=10.5))],
        "rbar_i": lambda: [msub(mbar(mr("r", size_pt=10.5)), mr("i", size_pt=10.5))],
        "L_s0": lambda: [
            mr("L", size_pt=10.5), mdelim([msub(mr("S", size_pt=10.5), mr("ij", size_pt=10.5)), mr(" = 0 ∣ ", size_pt=10.5), msub(mr("θ", size_pt=10.5), mr("k", size_pt=10.5)), mr(", ", size_pt=10.5), msub(mr("t", size_pt=10.5), mr("ij", size_pt=10.5))]),
            mr(" = 1 − ", size_pt=10.5),
            mr("L", size_pt=10.5), mdelim([msub(mr("S", size_pt=10.5), mr("ij", size_pt=10.5)), mr(" = 1 ∣ ", size_pt=10.5), msub(mr("θ", size_pt=10.5), mr("k", size_pt=10.5)), mr(", ", size_pt=10.5), msub(mr("t", size_pt=10.5), mr("ij", size_pt=10.5))]),
        ],
        "L2_cap": lambda: [
            mr("∣Δ", size_pt=10.5), msub(mr("r", size_pt=10.5), mr("l", size_pt=10.5)),
            mr("∣ ≤ ∣", size_pt=10.5), msub(mr("Δ", size_pt=10.5), mr("ij", size_pt=10.5)), mr("∣", size_pt=10.5),
        ],
    }

    TOKEN_RE = re.compile(
        r"\[\[M:([A-Za-z0-9_]+)\]\]"
        r"|(ΔRMSE_4Skills|ΔRMSE_avg|RMSE_4Skills|RMSE_avg|RMSE_k)"
        r"|(K_0|K_q|R_0|p_Holm|n_k|b_j|L2_obs)"
    )

    def add_run(p, text, size=11, bold=False, italic=False, sub=False, sup=False):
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

    def add_rich(p, text, size=11, bold=False, italic=False):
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

    def make_para(text=None, size=11, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.JUSTIFY,
                  before=1.8, after=1.0, first_line=None, hanging=None, left_indent=None, right_indent=None,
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
        return make_para(text, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2.2, after=1.3, first_line=0.75)

    def h1(text, before=8, after=4):
        return make_para(text, size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after, keep_with_next=True)

    def h2(text):
        return make_para(text, size=10.5, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=3.5, hanging=0.6, keep_with_next=True)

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

    def set_cell_margins(cell, top=14, bottom=14, left=38, right=38):
        tcPr = cell._tc.get_or_add_tcPr()
        tcMar = OxmlElement("w:tcMar")
        for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
            node = OxmlElement(f"w:{m}")
            node.set(qn("w:w"), str(val))
            node.set(qn("w:type"), "dxa")
            tcMar.append(node)
        tcPr.append(tcMar)

    def add_mau_table(label, title, headers, rows, col_widths=None, center_cols=None, font_size=7.4, keep_together=True, bold_prefixes=("B3:", "P2:", "B6-4DMix:")):
        center_cols = set(center_cols or [])
        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(4.5)
        p_cap.paragraph_format.space_after = Pt(2)
        p_cap.paragraph_format.left_indent = Cm(0.7)
        p_cap.paragraph_format.right_indent = Cm(0.7)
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
            set_cell_margins(cell, top=18, bottom=18)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(0.8)
            p.paragraph_format.space_after = Pt(0.8)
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
                set_cell_margins(merged, top=14, bottom=14)
                p = merged.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0.8)
                p.paragraph_format.space_after = Pt(0.8)
                p.paragraph_format.keep_with_next = True
                add_rich(p, rdata[0], size=font_size, bold=True, italic=True)
                continue

            is_bold_row = any(rdata[0].startswith(pref) for pref in bold_prefixes)
            for ci, val in enumerate(rdata):
                cell = row.cells[ci]
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_margins(cell, top=8, bottom=8)
                p = cell.paragraphs[0]
                p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT
                p.paragraph_format.line_spacing = 1.0
                p.paragraph_format.space_before = Pt(0.4)
                p.paragraph_format.space_after = Pt(0.4)
                if keep_together and not is_last:
                    p.paragraph_format.keep_with_next = True
                add_rich(p, val, size=font_size, bold=is_bold_row)
                if col_widths:
                    cell.width = Cm(col_widths[ci])

        sp = doc.add_paragraph()
        sp.paragraph_format.space_before = Pt(0)
        sp.paragraph_format.space_after = Pt(1.5)
        sp.paragraph_format.line_spacing = 1.0
        return tbl

    def add_mau_figure(filename, fig_label, fig_title, width_cm=13.4):
        img_path = os.path.join(FIG_DIR, filename)
        p_img = doc.add_paragraph()
        p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_img.paragraph_format.space_before = Pt(3.5)
        p_img.paragraph_format.space_after = Pt(1.5)
        p_img.paragraph_format.line_spacing = 1.0
        p_img.paragraph_format.keep_with_next = True
        p_img.add_run().add_picture(img_path, width=Cm(width_cm))

        p_cap = doc.add_paragraph()
        p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p_cap.paragraph_format.space_before = Pt(1)
        p_cap.paragraph_format.space_after = Pt(4)
        p_cap.paragraph_format.left_indent = Cm(0.7)
        p_cap.paragraph_format.right_indent = Cm(0.7)
        p_cap.paragraph_format.line_spacing = 1.0
        add_run(p_cap, fig_label + " ", size=9.5, italic=True)
        add_rich(p_cap, fig_title, size=9.5)

    # =========================================================================
    # FRONT MATTER (HUIT MAU_TapChi.doc Page 1)
    # =========================================================================
    p_title = make_para(None, size=13.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=10, after=8)
    add_run(p_title, "ĐÁNH GIÁ ĐỘ VỮNG CỦA ELO ĐA CHIỀU TRƯỚC HÀNH VI ĐOÁN NHANH TRONG ĐÁNH GIÁ NĂNG LỰC TIẾNG ANH ĐẦU VÀO: NGHIÊN CỨU MÔ PHỎNG", size=13.5, bold=True)

    if blind:
        make_para("[Bản ẩn danh phục vụ phản biện kín: thông tin tác giả và đơn vị công tác đã được lược bỏ]",
                  size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=4)
    else:
        p_auth = make_para(None, size=11.5, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
        add_run(p_auth, "Đinh Thị Tâm", size=11.5, bold=True)
        add_run(p_auth, "*", size=11.5, bold=True, sup=True)
        add_run(p_auth, ", Đào Thanh Trọng, Lê Cường Quốc, Võ Nguyễn Khánh Quỳnh", size=11.5, bold=True)
        make_para("Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
        p_mail = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1)
        add_run(p_mail, "*", size=10.5, sup=True)
        add_run(p_mail, "Email: tamdt@huit.edu.vn", size=10.5)
        make_para("Ngày nhận bài: .../.../2026; Ngày chấp nhận đăng: .../.../2026", size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=2)

    # =========================================================================
    # TÓM TẮT (<= 10 lines AND 100-250 words per HUIT checklist!)
    # =========================================================================
    h1("TÓM TẮT", before=5, after=2.5)
    make_para(
        f"Hành vi đoán nhanh (RG) trong bài kiểm tra tiếng Anh đầu vào ngắn làm sai lệch ước lượng năng lực của cả "
        f"Elo và IRT 3PL. Nghiên cứu mô phỏng này xác định ranh giới hiệu quả giữa lọc cứng ([[M:alpha0]]) và trọng "
        f"số mềm theo thời gian phản xạ (RT) trong mô hình Elo đa chiều giữa các câu hỏi TAME-Lite (ngữ pháp, từ vựng, "
        f"nghe, đọc; [[M:c025]]), đối chiếu với 4×IRT 3PL độc lập và 4×IRT hỗn hợp hai trạng thái cùng thông tin RT. "
        f"Trên 200 hạt giống chính và tập mở rộng 50 hạt giống tách biệt (1.000 học viên ảo mỗi lần lặp), tại 20% RG, "
        f"lọc cứng đạt RMSE_avg {fv(M_RG['B3_MultiEloHardRG']['rmseAvg']['mean'])} (RMSE_4Skills "
        f"{fv(M_RG['B3_MultiEloHardRG']['rmse4Skills']['mean'])}), giảm "
        f"{fv(abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']))} điểm so với Elo không RT, vượt nhẹ [[M:alpha01]] "
        f"chỉ 0,64 điểm (0,38%) và lệch +0,22 điểm ở điều kiện sạch. So với 4×IRT độc lập, lọc cứng chỉ chênh nhỏ về "
        f"thực tiễn trên RMSE_avg ở chồng lấn thấp nhưng kém 14,7–15,3 điểm ở RMSE_4Skills và ở 40% RG chồng lấn cao; "
        f"giới hạn K_0, lan tỏa quan sát, dừng sớm và mức M1–M5 cũng được lượng hóa.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, first_line=0.75
    )
    p_kw = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=3, after=2)
    add_run(p_kw, "Từ khóa: ", size=10.5, italic=True)
    add_run(p_kw, "Elo đa chiều, đoán nhanh, thời gian phản xạ, 4×IRT 3PL, nghiên cứu mô phỏng.", size=10.5)

    # =========================================================================
    # 1. MỞ ĐẦU (Citations strictly in order: [1]-[3], [4]-[7], [8]-[14], [15]-[16], [17])
    # =========================================================================
    h1("1. MỞ ĐẦU")
    body_para(
        "Trong các ứng dụng tự học tiếng Anh trên thiết bị di động, bài kiểm tra đầu vào ngắn cần ước lượng đồng "
        "thời bốn thành phần ngữ pháp, từ vựng, nghe và đọc trong giới hạn 10–15 câu hỏi. Các báo cáo khảo sát quốc "
        "tế cho thấy năng lực tiếng Anh của người học tại Việt Nam phân hóa rõ giữa các kỹ năng [1]–[3], nên quy kết "
        "quả về một điểm tổng duy nhất dễ che khuất thành phần yếu. Tuy nhiên, vì bài kiểm tra đầu vào ít áp lực điểm "
        "số, hành vi bấm đoán nhanh (Rapid Guessing, viết tắt RG) xuất hiện phổ biến và kéo sai lệch ước lượng năng "
        "lực ở cả mô hình lý thuyết phản ứng câu hỏi ba tham số (IRT 3PL) lẫn hệ thống xếp hạng Elo [4]–[7]."
    )
    body_para(
        "Nhiều công trình đã tích hợp thời gian phản xạ (Response Time, viết tắt RT), hệ số K động hoặc năng lực đa "
        "chiều vào Elo giáo dục [8]–[14], trong khi hướng tâm lý trắc lượng đã phát triển quy tắc đặt ngưỡng RT [15] "
        "và mô hình IRT điều tiết theo nỗ lực (Effort-Moderated IRT) [16]. Dù vậy, vẫn tồn tại ba câu hỏi thực nghiệm "
        "chưa được lượng hóa đầy đủ trong bài kiểm tra đầu vào ngắn bốn thành phần: (i) ranh giới áp dụng giữa lọc "
        "cứng ([[M:alpha0]]) và các mức trọng số mềm [[M:alpha_grid]] khi đồng thời có RG cao và lỗi gắn cờ nhầm người "
        "giỏi làm nhanh; (ii) tương quan hiệu năng giữa Elo đa chiều đối xứng với đối chứng 4×IRT 3PL độc lập và "
        "4×IRT hỗn hợp hai trạng thái dùng chung thông tin RT; và (iii) điều kiện mà lan tỏa giữa các thành phần hoặc "
        "dừng sớm không còn hữu ích. Nghiên cứu mô phỏng này trả lời bốn câu hỏi: (RQ1) Giảm trọng số RG trong Elo "
        "đa chiều đối xứng cải thiện căn bậc hai sai số bình phương trung bình (RMSE) bao nhiêu so với Elo không RT "
        "và các đối chứng 4×IRT cùng thông tin; (RQ2) Lọc cứng và trọng số mềm khác nhau ra sao về cả ý nghĩa thống kê "
        "lẫn thực tiễn qua điều kiện sạch, điều kiện rỗng, chồng lấn RT và nhóm giỏi làm nhanh; (RQ3) Lan tỏa cố định "
        "và lan tỏa ước lượng từ dữ liệu quan sát tác động thế nào đến cả RMSE_avg và RMSE_4Skills khi tương quan "
        "thay đổi; và (RQ4) Ràng buộc bao phủ ảnh hưởng ra sao đến dừng sớm ở đề 15 câu. Bốn giả thuyết tương ứng gồm: "
        "(H1) lọc RG giảm sai số mạnh khi có RG; (H2) cập nhật đối xứng loại bỏ độ chệch dương của K bất đối xứng; "
        "(H3) lan tỏa chỉ tạo cải thiện nhất quán trên cả hai thước đo khi tương quan dương phù hợp, còn lan tỏa mạnh "
        "gây hại khi tương quan thấp hoặc hồ sơ lệch; và (H4) dừng sớm không hữu ích ở đề 15 câu có RG, trong khi bỏ "
        "ràng buộc bao phủ làm tăng thiếu bằng chứng. Toàn bộ kết quả nằm trong phạm vi mô phỏng với lấy mẫu phân tầng "
        "cố định, ưu tiên RMSE liên tục và năm mức nội bộ M1–M5 không tương đương khung CEFR ngoại sinh [17]."
    )

    # =========================================================================
    # 2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU
    # =========================================================================
    h1("2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU")
    h2("2.1. Tổng quan nghiên cứu liên quan và định vị đóng góp")
    body_para(
        "Trong tâm lý trắc lượng học, mô hình IRT 3PL [4], [5] làm nền tảng cho kiểm tra thích nghi trên máy tính "
        "(CAT) theo thông tin Fisher. Để khai thác RT, van der Linden [6] đề xuất mô hình log-normal phân cấp; Wise "
        "và Kong [7] cùng Kong và cộng sự [15] xây dựng phương pháp đặt ngưỡng RT tách hành vi giải bài khỏi RG; còn "
        "Wise và DeMars [16] đề xuất Effort-Moderated IRT chuyển xác suất đúng của lượt RG về mức đoán mò ngẫu nhiên. "
        "Ở nhánh Elo giáo dục, Klinkenberg và cộng sự [8] cùng Vermeiren và cộng sự [9] khai thác tốc độ trả lời và "
        "K động trong Elo một chiều; Pelánek [12], Abdelrahman và cộng sự [13] cùng Bolsinova và cộng sự [14] tổng "
        "kết đặc tính đo lường của Elo; còn Vermeiren và cộng sự [10] (MERS/MELO, EDM 2025) và Zhang và cộng sự [11] "
        "phát triển Elo đa chiều trong từng câu hỏi và hiệu chỉnh câu hỏi trực tuyến. Cần phân biệt rõ bài toán ở đây "
        "thuộc dạng đa chiều giữa các câu hỏi (mỗi câu chỉ đo một trong bốn thành phần), khác với cấu trúc đa chiều "
        "trong từng câu của [10] hay ma trận tải trọng của [11]. Do ý tưởng nhận diện RG theo RT đã có tiền lệ rõ "
        "tại [15], [16], bài báo không xem riêng hàm trọng số nhị phân hay lọc cứng là phát minh nền tảng; đóng góp "
        "chính là nghiên cứu mô phỏng có kiểm soát nhằm xác định bằng thực nghiệm ranh giới áp dụng giữa lọc cứng và "
        "trọng số mềm trong Elo đa chiều ngắn, đối chiếu công bằng với 4×IRT độc lập và 4×IRT hỗn hợp hai trạng thái "
        "cùng thông tin RT, đồng thời lượng hóa điều kiện mà lan tỏa hoặc dừng sớm mất hiệu lực."
    )

    h2("2.2. Đặc tả TAME-Lite, 4×IRT 3PL độc lập và 4×IRT hỗn hợp hai trạng thái")
    body_para(
        "Ký hiệu [[M:ri_vec]] là vector năng lực bốn thành phần ngữ pháp, từ vựng, nghe, đọc của người học i, khởi "
        "tạo tại [[M:rik_init]]; câu hỏi j thuộc thành phần [[M:kj]] có độ khó [[M:bj]], đáp án [[M:Sij]]. Xác suất "
        "đúng kỳ vọng dạng Elo gắn giả định đoán mò [[M:cj025]] cho câu trắc nghiệm bốn lựa chọn được viết tại (1):"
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
        "Thay cho hàm bốn vùng có hệ số khuếch đại 1,5 của phiên bản nội bộ cũ, TAME-Lite dùng trọng số RT nhị phân "
        "không khuếch đại [[M:wt_range]] tại công thức (2) và cập nhật đối xứng bằng số thực tại công thức (3), với "
        "biên độ tối đa bị chặn tự nhiên bởi [[M:K0]] mà không cần cơ chế trần độc lập:"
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
        "Khi RT bị thiếu hoặc không hợp lệ, hệ thống đặt [[M:w1]] kèm cờ đánh dấu thiếu RT và đối chiếu với phương "
        "án loại bỏ ở mục 3.4. Toàn bộ thí nghiệm đơn phiên E1–E6 (kể cả độ khó khởi tạo nhiễu ở E6) giữ cố định ngân "
        "hàng độ khó [[M:bj]]; bước cập nhật độ khó tham khảo [[M:Kq6]] chỉ dành cho hiệu chuẩn dài hạn ngoài phạm vi "
        "bài thi đơn phiên. Nếu P đã hiệu chuẩn, [[M:S_bern]] và K độc lập với đáp án S thì kỳ vọng cập nhật bằng 0; "
        "ngược lại, K bất đối xứng theo đáp án gây độ chệch theo công thức (4) (với [[M:P0394]] và [[M:K1_K0]], kỳ "
        "vọng trôi dương đạt +19,34 Elo). Tuy nhiên, do RT mô phỏng có thể phụ thuộc đáp án S nên [[M:EwSP]] không "
        "mặc nhiên bằng 0 tổng quát; vì vậy độ chệch được kiểm chứng trực tiếp theo phân nhóm."
    )
    add_display_equation(
        doc,
        [
            mtxt("E"), mdelim([mr("Δ ∣ P")], "[", "]"), mr(" = P"), mdelim([mr("1 − P")]), mdelim([msub(mr("K"), mr("1")), mr(" − "), msub(mr("K"), mr("0"))]),
        ],
        eq_num="(4)",
    )
    body_para(
        "Để kiểm định H3 không rò rỉ năng lực tiềm ẩn, lan tỏa gồm L0 (độc lập), L1 (cố định có chặn một chiều theo "
        "hướng cập nhật: kéo thành phần thấp hơn lên khi S = 1, Δ > 0 hoặc kéo thành phần cao hơn xuống khi S = 0, "
        "Δ < 0 với bước λ·Δ không vượt quá thành phần chính, [[M:lam_set]]) và [[M:L2_obs]] theo công thức "
        "[[M:L2_eq]] với hệ số cố định λ = 0,35 và chặn [[M:L2_cap]], trong đó ma trận tương quan ước lượng hoàn "
        "toàn từ đầu ra Elo L0 quan sát trên tập hiệu chuẩn riêng (20101–20120) cho từng cấu trúc tương quan (cần hiệu "
        "chuẩn lại khi chuyển sang cấu trúc chưa biết). Với H4, lượt hợp lệ là lượt không bị gắn cờ RG và không bị loại "
        "do thiếu RT (nên dưới chính sách mặc định w = 1, lượt thiếu RT vẫn tính vào bao phủ và cửa sổ W, còn chính "
        "sách loại bỏ sẽ loại khỏi cả cập nhật lẫn bao phủ); quy tắc dừng sớm xét độ dao động lớn nhất trên bốn thành "
        "phần trong cửa sổ [[M:W3]] lượt hợp lệ (công thức 5) ở hai chế độ cùng ngưỡng δ: có ràng buộc bao phủ "
        "[[M:nk2]] mỗi thành phần và không có ràng buộc bao phủ (tổng lượt hợp lệ ≥ 8). Hình 1 tóm lược quy trình."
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
        width_cm=12.6,
    )
    body_para(
        "Hai họ đối chứng IRT 3PL dùng cùng lưới kỳ vọng hậu nghiệm (EAP) 151 điểm [600; 2100] bước 10, tiên nghiệm "
        "[[M:prior_eap]], độ dốc [[M:ln10_400]] và [[M:c025]]: (i) họ 1D-IRT (B5-1D, B6-1D+RG phân tầng và B6-1D-CAT "
        "chọn câu Fisher là chính sách chọn câu khác) xuất một năng lực đơn sao chép sang cả bốn thành phần khi tính "
        "RMSE_4Skills; và (ii) họ 4×IRT 3PL độc lập giữa các câu hỏi trên cùng 15 câu phân tầng gồm B5-4D (không lọc), "
        "B6-4DHard lọc cứng Effort-Moderated ([[M:w0]] khi [[M:t_lt_tau]] [16]), B6-4DSoft (w = 0,1 khi [[M:t_lt_tau]]) "
        "và B6-4DMix dùng mô hình hỗn hợp hai trạng thái (công thức 6). Vì RT sinh ra còn phụ thuộc năng lực và đáp án, "
        "mô hình hỗn hợp RT đơn biến là một xấp xỉ có điều kiện, được khớp một lần duy nhất bằng thuật toán kỳ vọng–cực "
        "đại hóa (EM) không giám sát trên dữ liệu RT tập hiệu chuẩn (20001–20020) rồi khóa cố định, không hiệu chỉnh "
        "lại theo từng kịch bản kiểm tra nhằm phản ánh trung thực tác động lệch phân phối RT ở E2:"
    )
    add_display_equation(
        doc,
        [
            msub(macc(mr("p"), "\u0302"), mtxt("RG")), mdelim([mr("t")]), mr(" = "),
            mfrac(
                [macc(mr("π"), "\u0302"), mr(" · φ"), mdelim([mtxt("ln "), mr("t; "), msub(macc(mr("μ"), "\u0302"), mtxt("RG")), mr(", "), msup(msub(macc(mr("σ"), "\u0302"), mtxt("RG")), mr("2"))])],
                [macc(mr("π"), "\u0302"), mr(" · φ"), mdelim([mtxt("ln "), mr("t; "), msub(macc(mr("μ"), "\u0302"), mtxt("RG")), mr(", "), msup(msub(macc(mr("σ"), "\u0302"), mtxt("RG")), mr("2"))]),
                 mr(" + "), mdelim([mr("1 − "), macc(mr("π"), "\u0302")]), mr("φ"), mdelim([mtxt("ln "), mr("t; "), msub(macc(mr("μ"), "\u0302"), mtxt("Sol")), mr(", "), msup(msub(macc(mr("σ"), "\u0302"), mtxt("Sol")), mr("2"))])],
            ),
        ],
        eq_num="(6a)",
    )
    add_display_equation(
        doc,
        [
            mr("L"), mdelim([msub(mr("S"), mr("ij")), mr(" = 1 ∣ "), msub(mr("θ"), mr("k")), mr(", "), msub(mr("t"), mr("ij"))]),
            mr(" = "), mdelim([mr("1 − "), msub(macc(mr("p"), "\u0302"), mtxt("RG")), mdelim([msub(mr("t"), mr("ij"))])]),
            msub(mr("P"), mtxt("3PL")), mr(" + "), msub(macc(mr("p"), "\u0302"), mtxt("RG")), mdelim([msub(mr("t"), mr("ij"))]), mr(" · "), msub(mr("c"), mr("j")),
        ],
        eq_num="(6b)",
    )
    body_para(
        "Trong công thức (6a)–(6b), với đáp án sai đặt [[M:L_s0]], và nếu thiếu RT, hệ thống đặt [[M:p_rg_t]] = 0 để "
        "không phạt oan. Cần lưu ý 4×IRT độc lập không chia sẻ tiên nghiệm tương quan như MIRT tương quan đa chiều nên "
        "phạm vi đối chứng giới hạn trong các cấu hình đã thực nghiệm."
    )

    h2("2.3. Thiết kế mô phỏng tái lập, phân tách hạt giống và chỉ số đánh giá")
    body_para(
        "Bảng 1 đặc tả đầy đủ cơ chế sinh dữ liệu, thuật toán EM, lưới hiệu chuẩn và cấu hình khóa trước kiểm tra. "
        "Cần nêu rõ E1 dùng 200 hạt giống (50001–50200), còn các thí nghiệm mở rộng E2–E6 dùng chung một tập kiểm tra "
        "mở rộng 50 hạt giống (60001–60050) tách biệt hoàn toàn với cả tập hiệu chuẩn lẫn E1 (không phải năm tập kiểm "
        "tra độc lập lẫn nhau). Chỉ số đánh giá chính là RMSE_avg, RMSE_4Skills, Bias và RMSE từng thành phần (công "
        "thức 7–8); năm mức nội bộ M1–M5 phân theo trung bình thật [[M:rbar_i]] tại mốc 1000, 1200, 1400, 1600 chỉ "
        "dùng cho chẩn đoán thứ cấp. Trước khi chạy thí nghiệm, bộ 10 kiểm thử đơn vị (gồm ví dụ tay kiểm chứng công "
        "thức 7–8 sai số dưới [[M:ten_m12]], đẳng thức phương sai nội cá thể của 1D và 4 hậu nghiệm độc lập của 4×IRT) "
        "đạt 10/10."
    )

    t1_spec = [
        ["Ngân hàng & lấy câu", "100 câu trắc nghiệm 4 chọn (25 câu/thành phần; 20 câu/mức độ khó 900–1870, TB 1395,7). Lấy phân tầng 15 câu (3 câu/mức, cân bằng 4 thành phần) rồi xáo trộn theo hạt giống; CAT và phân tầng dùng chung hàm kết quả tiềm năng theo (seed, học viên, câu)."],
        ["Sinh năng lực thật", "Mặc định V3: nền chuẩn cắt cụt N(1280, 265²) trên [760; 1780], mỗi thành phần cộng N(0, 95²) và kẹp [700; 1790] (tương quan ngầm ≈ 0,89 trước kẹp). E3: MVN Cholesky 4D N(1280, 265²) với ρ ∈ {0; 0,3; 0,7} và Spiky (nền cắt cụt N(1280, 210²) trên [860; 1700], hoán vị ngẫu nhiên [+220, +220, −220, −220] + N(0, 40²), kẹp [700; 1790])."],
        ["Sinh đáp án, RT & E6", "Lượt không RG: S_ij ~ Bernoulli(P_3PL(r_ik, b_j, c=0,25, a_j)), P_3PL = c + (1−c)/(1+10^(a_j(b_j−r_ik)/400)) với a_j=1 mặc định; ln(t) = 2,95 + β_d·z_b − τ_i + γ·max(0, (b_j−r_ik)/400) + δ_err·I(S=0) + ε, z_b=(b_j−1400)/400, z_r=(r̄_i−1280)/250, τ_i=σ_τ[ρ(r,τ)·z_r+√(1−ρ²)·u_i], u_i~N(0,1); Inf/RG: β_d=0,18, σ_τ=0,28, ρ=0,55, γ=0,35, δ_err=0,22, σ_ε=0,35; Weak: 0,08; 0,25; 0,15; 0,10; 0,05; 0,45; chặn dưới 0,5 s. RG: Bernoulli(π), S~Bern(0,25), ln(t)~N(ln m, σ²); 3 chồng lấn: Thấp (2,59 s; 0,35), TB (5,0 s; 0,55), Cao (8,0 s; 0,70). E6: độ khó nhiễu b̃_j=clip(b_j+N(0,120²),600,2400); giỏi nhanh cộng +0,55 vào τ_i khi r̄_i≥1400; độ phân biệt a_j=clip(exp(N(0,0,35²)),0,45,2,2)."],
        ["Phân tách hạt giống", "Hiệu chuẩn: 20001–20020 (20×500); L2_obs quan sát (λ=0,35): 20101–20120 (20×500); Kiểm tra chính E1: 50001–50200 (200×1.000); Tập mở rộng dùng chung E2–E6: 60001–60050 (50×1.000, tách rời hoàn toàn với E1 và hiệu chuẩn)."],
        ["Hiệu chuẩn, K_0 & EM", "Lưới chính: B1 K∈{25;35;45;60;80}; B2 K∈{75;110;150;190;220;260}; Elo-RG K_0∈{110;140;170;200;230;260} (trần thiết kế kiểm soát phương sai từng kỹ năng; khảo sát mở rộng {290;320;360;400;450} ở Mục 3.4), τ∈{4,0;5,0;5,6;6,5}, α∈{0;0,05;0,1;0,2;0,4}; IRT w∈{0;0,1;0,2;0,4}; P2 K_0∈{110;140;160;180;220}, λ∈{0,10;0,25;0,50}. Tiêu chí: min(0,5·RMSE_Inf+0,5·RMSE_RG). Khóa: B1 K=45; B2 K=260; B3 K_0=260, τ=5,0 s, α=0; B6-1D/4D w=0; P2 K_0=160, λ=0,50. EM 2 thành phần (π=0,15, μ_RG=Q_10, μ_Sol=Q_65, σ_RG=0,40, σ_Sol=0,50; kẹp [0,18;1,0]/[0,22;1,0]; dừng |Δ|<10⁻⁵ hoặc 80 vòng): khóa một lần đạt π̂=0,194, μ̂_RG=0,928 (2,53 s), σ̂_RG=0,335, μ̂_Sol=3,232 (25,34 s), σ̂_Sol=0,653."],
        ["Thống kê & tổng hợp", "Tổng hợp theo hạt giống (mean ± SD); so sánh cặp đôi lấy mean(A_s−B_s) từ số chưa làm tròn kèm CI 95% phân phối t (df=199/49). Hiệu chỉnh Holm-Bonferroni (p_Holm) áp dụng cho đủ họ 24 phép kiểm định khẳng định định trước trên RMSE_avg (6 cặp × 4 điều kiện, gồm cả P2−B2); 16 cặp còn lại gắn nhãn thăm dò (bảng đủ 40 kiểm định ở Tài liệu bổ sung). Thiếu RT: w=1 tính lượt hợp lệ kèm cờ; drop loại khỏi cập nhật và bao phủ."],
    ]
    add_mau_table(
        "Bảng 1.",
        "Đặc tả tái lập quy trình mô phỏng, phân tách hạt giống, EM không giám sát và cấu hình khóa (V7)",
        ["Hạng mục", "Đặc tả kỹ thuật và tham số khóa"],
        t1_spec,
        col_widths=[2.95, 11.55],
        center_cols=[],
        font_size=7.0,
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

    # =========================================================================
    # 3. KẾT QUẢ VÀ THẢO LUẬN
    # =========================================================================
    h1("3. KẾT QUẢ VÀ THẢO LUẬN")
    h2("3.1. Kết quả chính E1 trên 200 hạt giống mới và đối chứng 4×IRT 3PL độc lập")
    body_para(
        "Bảng 2 báo cáo hiệu năng trên 200 hạt giống (50001–50200), bổ sung đầy đủ cả B6-4DSoft (w = 0,1) cùng dải "
        "RMSE bốn thành phần; Bảng 3 trình bày so sánh cặp đôi định trước kèm khoảng tin cậy (CI) 95% và p_Holm."
    )

    E1_SHOW = [
        ("B1_Classic1D", "B1: Classic Elo 1D (K = 45)"),
        ("B2_MultiEloNoRT", "B2: Multi-Elo c = 0,25, không RT"),
        ("B3_MultiEloHardRG", "B3: TAME-Lite lọc cứng (α = 0, mặc định)"),
        ("P1_SoftRG", "P1: TAME-Lite mềm (α = 0,1)"),
        ("P1_NoGuessing", "Cắt bỏ: TAME-Lite không đoán mò (c = 0)"),
        ("P2_Hard_L1", "P2: TAME-Lite lọc cứng + L1 (15 câu)"),
        ("B5_Irt4DStrat", "B5-4D: 4×IRT 3PL độc lập (không RG)"),
        ("B6_Irt4DHardStrat", "B6-4DHard: 4×IRT 3PL lọc cứng (w = 0)"),
        ("B6_Irt4DSoftStrat", "B6-4DSoft: 4×IRT 3PL giảm mềm (w = 0,1)"),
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
        ("informative", "Điều kiện 1: Informative RT (0% RG; mức đa số M3: 30,67% đúng, 77,57% trong ±1 mức)"),
        ("rapid_guessing", f"Điều kiện 4: Rapid-guessing 20% (trung vị RG 2,59 s; Precision = {fv(M_RG['B3_MultiEloHardRG']['rgPrecision']['mean']*100)}%, Recall = {fv(M_RG['B3_MultiEloHardRG']['rgRecall']['mean']*100)}%, FPR = {fv(M_RG['B3_MultiEloHardRG']['rgFpr']['mean']*100)}%)"),
    ]:
        t2_rows.append([ctitle])
        cm = E1[ckey]["models"]
        for mk, mlbl in E1_SHOW:
            s = cm[mk]
            sk_vals = [s["rmsePerSkill"][sk]["mean"] for sk in ("Grammar", "Vocabulary", "Listening", "Reading")]
            t2_rows.append([
                mlbl,
                f"{fv(s['rmseAvg']['mean'])} ± {fv(s['rmseAvg']['sd'])}",
                fv(s["rmse4Skills"]["mean"]),
                f"{fv(min(sk_vals), 1)}–{fv(max(sk_vals), 1)}",
                fvs(s["biasAvg"]["mean"], 1),
                fv(s["macroF1"]["mean"], 3),
                fv(s["weightedKappa"]["mean"], 3),
            ])
    add_mau_table(
        "Bảng 2.",
        "Kết quả thực nghiệm chính E1 trên 200 hạt giống (50001–50200; N = 1.000/hạt giống; 15 câu cố định trừ B7 V3)",
        ["Mô hình", "RMSE_avg ± SD", "RMSE_4Skills", "Dải RMSE_k", "Bias", "Macro-F1", "w-Kappa"],
        t2_rows,
        col_widths=[5.25, 2.05, 1.5, 2.0, 1.15, 1.3, 1.25],
        center_cols=[1, 2, 3, 4, 5, 6],
        font_size=7.2,
        keep_together=False,
        bold_prefixes=("B3:", "P2:", "B6-4DMix:"),
    )

    t3_spec = [
        ("rapid_guessing", "RG 20%", "B3_Hard - B2_NoRT", "B3 (α = 0) − B2 (không RT)"),
        ("rapid_guessing", "RG 20%", "P1_Soft - B3_Hard", "P1 (α = 0,1) − B3 (α = 0)"),
        ("rapid_guessing", "RG 20%", "B3_Hard - B6_4DHard", "B3 (α = 0) − B6-4DHard"),
        ("rapid_guessing", "RG 20%", "B3_Hard - B6_4DMix", "B3 (α = 0) − B6-4DMix"),
        ("rapid_guessing", "RG 20%", "P2_L1 - B2_NoRT", "P2 (L1) − B2 (không RT)"),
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
        "So sánh cặp đôi theo hạt giống từ số chưa làm tròn (A − B; âm có lợi cho A; p_Holm hiệu chỉnh trên đủ 24 cặp khẳng định của RMSE_avg; bảng đủ 40 kiểm định kèm t và p thô ở Tài liệu bổ sung)",
        ["Điều kiện", "Phép so sánh A − B", "ΔRMSE_avg [CI 95%]", "ΔRMSE_4Skills [CI 95%]", "p_Holm (Avg)"],
        t3_rows,
        col_widths=[1.8, 3.8, 3.7, 3.7, 1.5],
        center_cols=[2, 3, 4],
        font_size=7.2,
        keep_together=True,
        bold_prefixes=(),
    )

    body_para(
        f"Bảng 2 và Bảng 3 (chênh lệch cặp đôi có thể khác ±0,01 so với hiệu hai số đã làm tròn ở Bảng 2 do tính từ "
        f"giá trị gốc từng hạt giống; bảng bổ sung cung cấp đầy đủ cả 24 phép kiểm định khẳng định và 16 cặp thăm dò) "
        f"rút ra bốn nhận định chính cho RQ1–RQ2. Thứ nhất, các mô hình 1D-IRT (B6-1D đạt RMSE_avg 154,94 và "
        f"RMSE_4Skills 174,88 ở RG 20%) tận dụng mạnh tương quan ngầm cao (≈ 0,89) của bộ sinh V3 nhờ gộp cả 15 câu "
        f"vào một năng lực đơn (hiệu bình phương RMSE_4Skills và RMSE_avg bằng đúng phương sai nội cá thể ≈ 6.578), "
        f"song không chẩn đoán được sự lệch kỹ năng ở hồ sơ không đồng đều. Khi đối chứng cùng bốn chiều độc lập bằng "
        f"4×IRT 3PL trên cùng 15 câu phân tầng ở RG 20%, B3 lọc cứng đạt RMSE_avg "
        f"{fv(M_RG['B3_MultiEloHardRG']['rmseAvg']['mean'])} và RMSE_4Skills "
        f"{fv(M_RG['B3_MultiEloHardRG']['rmse4Skills']['mean'])}, giảm "
        f"{fv(abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']))} điểm RMSE_avg (9,56%, [[M:p_holm_lt]]) và 25,99 "
        f"điểm RMSE_4Skills so với B2 không RT; so với B6-4DHard (−1,51), B6-4DSoft (169,28) và B6-4DMix (−1,29), B3 "
        f"tạo chênh lệch nhỏ về thực tiễn trên RMSE_avg nhưng kém cả ba biến thể 4×IRT (213,08–213,65) tới 14,7–15,3 "
        f"điểm trên RMSE_4Skills nhờ điều chuẩn hậu nghiệm về tiên nghiệm trên mỗi thành phần chỉ có 3–4 câu."
    )
    body_para(
        f"Thứ hai, khi đối chiếu lọc cứng [[M:alpha0]] với trọng số mềm [[M:alpha01]] (cả hai cùng khóa K_0 = 260, "
        f"[[M:tau5]] và kiểm chứng hiệu chuẩn độc lập từng α trong miền khóa đều chọn chung bộ tham số này), chênh "
        f"lệch P1 − B3 ở RG 20% là +0,64 [+0,61; +0,67] điểm RMSE_avg ([[M:p_holm_lt]]). Tuy có ý nghĩa thống kê rất "
        f"cao do cỡ mẫu 200 hạt giống, mức chênh thực tiễn chỉ bằng 0,38% RMSE của B3, rất nhỏ so với lợi ích 17,72 "
        f"điểm trước B2. Thứ ba, kiểm định cắt bỏ xác nhận vai trò từng thành phần: bỏ [[M:c025]] làm tăng sai số "
        f"+32,89 điểm ở Informative và +21,17 điểm ở RG 20%; cập nhật đối xứng loại bỏ thành phần độ chệch dương do "
        f"hệ số K bất đối xứng theo giả định tại Mục 2.2 (tắt K bất đối xứng trên B7 kéo Bias giảm từ +34,5 xuống "
        f"+3,5 ở Informative và từ +17,4 xuống −6,8 ở RG 20%, xác nhận H2), song không bảo đảm độ chệch tổng thể bằng "
        f"0 khi RT phụ thuộc đáp án hoặc có co về khởi tạo; còn ở Informative, Weak và Shuffled/Null, chênh lệch "
        f"B3 − B2 chỉ từ +0,10 đến +0,28 điểm (không có lợi thế ảo)."
    )

    h2("3.2. Độ vững theo tỷ lệ đoán nhanh và mức chồng lấn thời gian phản xạ (E2)")
    body_para(
        "Hình 2 và Bảng 4 trình bày kết quả E2 trên tập mở rộng 50 hạt giống (60001–60050) qua đủ năm mức "
        "[[M:pi_grid]] và ba mức chồng lấn RT (mức 0% giống nhau giữa ba chồng lấn nên ghi một lần), tách bạch rõ "
        "RMSE_avg và RMSE_4Skills của các mô hình cùng CI 95% cặp đôi."
    )
    add_mau_figure(
        "fig2_rg_robustness_v5.png",
        "Hình 2.",
        "Diễn biến RMSE_avg theo tỷ lệ đoán nhanh π qua ba mức chồng lấn RT trên tập mở rộng 50 hạt giống (60001–60050)",
        width_cm=12.6,
    )

    t4_rows = []
    # Single 0% row + 10/20/30/40% across 3 overlaps (13 clean rows — zero omitted rates!)
    r0 = [x for x in E2 if x["overlap"] == "low" and x["rgRatePct"] == 0][0]
    t4_rows.append([
        "Mọi mức (sạch)", "0%",
        f"{fv(r0['B3']['avg']['mean'],1)} / {fv(r0['B3']['r4']['mean'],1)}",
        f"{fv(r0['B6_4DHard']['avg']['mean'],1)} / {fv(r0['B6_4DMix']['avg']['mean'],1)}",
        fv(r0["B6_4DMix"]["r4"]["mean"], 1),
        f"{fv(r0['B6_1DStrat']['avg']['mean'],1)} / {fv(r0['B6_1DCAT']['avg']['mean'],1)}",
        f"{fvs(r0['paired']['dP1_B3_avg']['mean'],2)} [{fvs(r0['paired']['dP1_B3_avg']['ci95Low'],2)}; {fvs(r0['paired']['dP1_B3_avg']['ci95High'],2)}]",
        f"{fvs(r0['paired']['dB3_4M_avg']['mean'],2)} [{fvs(r0['paired']['dB3_4M_avg']['ci95Low'],2)}; {fvs(r0['paired']['dB3_4M_avg']['ci95High'],2)}]",
    ])
    for ov, ov_lbl in [("low", "Thấp (2,59 s)"), ("medium", "Trung bình (5,0 s)"), ("high", "Cao (8,0 s)")]:
        for pi_pct in (10, 20, 30, 40):
            r = [x for x in E2 if x["overlap"] == ov and x["rgRatePct"] == pi_pct][0]
            dp = r["paired"]["dP1_B3_avg"]
            dm = r["paired"]["dB3_4M_avg"]
            t4_rows.append([
                ov_lbl, f"{pi_pct}%",
                f"{fv(r['B3']['avg']['mean'],1)} / {fv(r['B3']['r4']['mean'],1)}",
                f"{fv(r['B6_4DHard']['avg']['mean'],1)} / {fv(r['B6_4DMix']['avg']['mean'],1)}",
                fv(r["B6_4DMix"]["r4"]["mean"], 1),
                f"{fv(r['B6_1DStrat']['avg']['mean'],1)} / {fv(r['B6_1DCAT']['avg']['mean'],1)}",
                f"{fvs(dp['mean'],2)} [{fvs(dp['ci95Low'],2)}; {fvs(dp['ci95High'],2)}]",
                f"{fvs(dm['mean'],2)} [{fvs(dm['ci95Low'],2)}; {fvs(dm['ci95High'],2)}]",
            ])

    add_mau_table(
        "Bảng 4.",
        "Độ vững E2 qua đủ 5 mức π và 3 mức chồng lấn RT (50 hạt giống 60001–60050; tách rõ RMSE_avg và RMSE_4Skills)",
        ["Chồng lấn RT", "π", "B3 (Avg / 4Sk)", "4DHard / 4DMix (Avg)", "4DMix (4Sk)", "1D / CAT (Avg)", "Δ(P1−B3) Avg [CI]", "Δ(B3−4DMix) Avg [CI]"],
        t4_rows,
        col_widths=[2.05, 0.7, 2.05, 2.1, 1.1, 1.9, 2.25, 2.35],
        center_cols=[1, 2, 3, 4, 5, 6, 7],
        font_size=7.0,
        keep_together=True,
        bold_prefixes=(),
    )

    body_para(
        "Hình 2 và Bảng 4 cho thấy hai ranh giới thực nghiệm rõ ràng. Thứ nhất, trong phạm vi các mức nhiễm dương "
        "10–40% và ba chồng lấn đã khảo sát, lọc cứng B3 ([[M:alpha0]]) luôn thấp hơn trọng số mềm P1 ([[M:alpha01]]) "
        "từ 0,09 đến 1,55 điểm RMSE_avg (CI 95% hoàn toàn dương), dù độ lớn thực tiễn vẫn nhỏ so với mức giảm của B3 "
        "trước B2 không RT là 12,5–41,4 điểm tại mức 40% RG qua ba chồng lấn (và 2,0–41,4 điểm tính chung đủ 10–40% RG "
        "qua ba chồng lấn). Thứ hai, ở chồng lấn cao và 40% RG (Recall ngưỡng còn 25,1%), chỉ họ 1D-IRT suy sụp mạnh "
        "(B6-1D lên 249,8; B6-1D-CAT lên 248,3) do dồn lượt RG lọt ngưỡng vào một hậu nghiệm duy nhất; trái lại, cả "
        "B6-4DHard (204,6) lẫn B6-4DMix (200,7; RMSE_4Skills 248,4) đều bền hơn B3 (210,8; 274,7) từ 6,2 đến 10,1 "
        "điểm RMSE_avg (CI [+9,54; +10,61]) dù EM của 4DMix được khóa cố định từ tập hiệu chuẩn chồng lấn thấp. Điều "
        "này khẳng định không có ưu thế phổ quát của Elo trước họ 4×IRT."
    )

    h2("3.3. Lan tỏa với tương quan quan sát L2_obs (E3) và dừng sớm có/không bao phủ (E4)")
    body_para(
        "Bảng 5 và Hình 3b đánh giá E3 trên bốn cấu trúc tương quan ở RG 20% (50 hạt giống 60001–60050), đối chiếu "
        "L1 cố định với [[M:L2_obs]] ước lượng thuần từ đầu ra Elo L0 hiệu chuẩn (tương quan quan sát bị suy giảm đo "
        "lường: −0,005; 0,066; 0,161; 0,050)."
    )

    t5_rows = []
    for pk, plbl in [("rho_00", "Độc lập (ρ = 0,0)"), ("rho_03", "Tương quan vừa (ρ = 0,3)"), ("rho_07", "Tương quan cao (ρ = 0,7)"), ("spiky", "Hồ sơ lệch (Spiky)")]:
        sub = [x for x in E3 if x["condition"] == "rapid_guessing" and x["profile"] == pk]
        t5_rows.append([f"{plbl}: ρ thật = {fv(sub[0]['realizedRho'], 3)}; ρ̂ quan sát (từ L0 hiệu chuẩn) = {fv(sub[0]['obsCalibRho'], 3)}"])
        for vk, vlbl in [("L0_none", "L0 (λ = 0)"), ("L1_010", "L1 (λ = 0,10)"), ("L1_025", "L1 (λ = 0,25)"), ("L1_050", "L1 (λ = 0,50)"), ("L2_obs", "L2_obs (từ L0 hiệu chuẩn)")]:
            r = [x for x in sub if x["variant"] == vk][0]
            da, d4 = r["dAvgVsL0"], r["d4SkVsL0"]
            t5_rows.append([
                vlbl,
                fv(r["rmseAvg"]["mean"]),
                fv(r["rmse4Skills"]["mean"]),
                "Mốc chuẩn" if vk == "L0_none" else f"{fvs(da['mean'])} [{fvs(da['ci95Low'])}; {fvs(da['ci95High'])}]",
                "Mốc chuẩn" if vk == "L0_none" else f"{fvs(d4['mean'])} [{fvs(d4['ci95Low'])}; {fvs(d4['ci95High'])}]",
            ])
    add_mau_table(
        "Bảng 5.",
        "Hiệu ứng lan tỏa L0, L1 và L2_obs (ước lượng từ L0 quan sát) ở RG 20% (50 hạt giống 60001–60050)",
        ["Cấu hình", "RMSE_avg", "RMSE_4Skills", "ΔRMSE_avg vs L0 [CI 95%]", "ΔRMSE_4Skills vs L0 [CI 95%]"],
        t5_rows,
        col_widths=[3.2, 1.55, 1.65, 4.05, 4.05],
        center_cols=[1, 2, 3, 4],
        font_size=7.2,
        keep_together=False,
        bold_prefixes=("L2_obs",),
    )

    body_para(
        "Bảng 5 xác nhận giả thuyết H3: tại [[M:rho0]], L1 với [[M:lam010]] giảm nhẹ RMSE_4Skills −1,55 điểm nhưng "
        "làm tăng RMSE_avg +5,30 điểm, còn [[M:lam050]] gây hại nặng trên cả hai thước đo (+40,76 và +22,79; ở Spiky "
        "là +21,72 và +14,21). Lan tỏa L1 chỉ cải thiện nhất quán cả hai thước đo khi tương quan cao ([[M:rho07]], "
        "[[M:lam025]]: −3,61 RMSE_avg và −23,61 RMSE_4Skills). Trong khi đó, [[M:L2_obs]] tỏ ra tương đối ổn định "
        "trong các kịch bản đã khảo sát: gần như không gây sai lệch thêm ở [[M:rho0]] (−0,10 và +0,01), cải thiện nhẹ "
        "ở Spiky (−0,14 và −0,64) và giảm rõ hơn ở [[M:rho07]] (−2,94 và −5,56)."
    )

    add_mau_figure(
        "fig3_frontier_and_corr_v5.png",
        "Hình 3.",
        "Đường biên độ dài và dừng sớm có/không ràng buộc bao phủ ở RG 20% (a) và hiệu ứng lan tỏa L1 vs L2_obs (b)",
        width_cm=12.5,
    )

    # Table 6: Part A = E4 Guarded vs Unguarded ES; Part B = M1-M5 pooled Recall (exact match to Fig 4!) + Bias
    e4m = {r["config"]: r for r in E4}
    t6_rows = [
        ["Phần A: Đường biên độ dài và dừng sớm có vs không ràng buộc bao phủ (RG 20%, 50 hạt giống 60001–60050)"],
    ]
    for k, lbl in [
        ("B3_fixed_12", "B3 cố định 12 câu"),
        ("B3_fixed_15", "B3 cố định 15 câu (khuyến nghị)"),
        ("B3_ES_guard_d40", "B3 dừng sớm có bao phủ (δ = 40, n_k ≥ 2)"),
        ("B3_ES_noguard_d40", "B3 dừng sớm không bao phủ (δ = 40, n_k ≥ 0)"),
        ("P2_ES_guard_d40", "P2 (L1) dừng sớm có bao phủ (δ = 40)"),
        ("P2_ES_noguard_d40", "P2 (L1) dừng sớm không bao phủ (δ = 40)"),
        ("B6_4DHard_fixed_15", "B6-4DHard (4×IRT) cố định 15 câu"),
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
    t6_rows.append(["Phần B: Recall gộp (khớp Hình 4) và Bias trung bình theo 5 mức nội bộ M1–M5 (Informative, 200.000 học viên; không tương đương CEFR)"])
    cm_b3 = M_INF["B3_MultiEloHardRG"]["confusionMatrixTotal"]
    cm_p2 = M_INF["P2_Hard_L1"]["confusionMatrixTotal"]
    cm_4d = M_INF["B6_Irt4DHardStrat"]["confusionMatrixTotal"]
    band_defs = ["M1 (< 1000)", "M2 (1000–1199)", "M3 (1200–1399)", "M4 (1400–1599)", "M5 (≥ 1600)"]
    for bi, bd in enumerate(band_defs):
        n_b = sum(cm_b3[bi])
        rec_b3 = (cm_b3[bi][bi] / n_b) * 100.0
        rec_p2 = (cm_p2[bi][bi] / sum(cm_p2[bi])) * 100.0
        rec_4d = (cm_4d[bi][bi] / sum(cm_4d[bi])) * 100.0
        t6_rows.append([
            f"{bd}; N = {fi(n_b)}",
            f"B3: {fv(rec_b3, 1)}%",
            f"P2: {fv(rec_p2, 1)}%",
            f"4D: {fv(rec_4d, 1)}%",
            f"Bias B3: {fvs(M_INF['B3_MultiEloHardRG']['biasByBand'][bi]['mean'], 1)}",
            f"Bias P2: {fvs(M_INF['P2_Hard_L1']['biasByBand'][bi]['mean'], 1)}",
        ])
    add_mau_table(
        "Bảng 6.",
        "Dừng sớm có/không ràng buộc bao phủ (Phần A) và hiện tượng co biên theo 5 mức nội bộ M1–M5 (Phần B)",
        ["Cấu hình / Mức nội bộ", "Câu TB / Rec B3", "RMSE_avg / Rec P2", "RMSE_4Skills / Rec 4D", "Thiếu bao phủ / Bias B3", "Dừng sớm / Bias P2"],
        t6_rows,
        col_widths=[4.45, 2.05, 1.9, 1.9, 2.1, 2.1],
        center_cols=[1, 2, 3, 4, 5],
        font_size=7.2,
        keep_together=True,
        bold_prefixes=("B3 cố định 15",),
    )

    add_mau_figure(
        "fig4_band_shrinkage_v5.png",
        "Hình 4.",
        "Ma trận nhầm lẫn chuẩn hóa theo hàng trên 5 mức nội bộ M1–M5 của B3 (a) và P2 (b) ở điều kiện Informative (gộp 200.000 học viên ảo)",
        width_cm=12.2,
    )

    body_para(
        f"Phần A Bảng 6 và Hình 3a xác nhận H4: dừng sớm không hữu ích ở đề 15 câu có 20% RG (tại [[M:d40]], B3 có "
        f"bao phủ chỉ dừng 3,36%, giảm trung bình 0,06 câu; P2 dừng 9,24%, giảm 0,18 câu), trong khi cả B3 lẫn "
        f"B6-4DHard đều có 21,0% học viên thiếu tối thiểu hai lượt hợp lệ ở ít nhất một thành phần (59,1% ở đề 12 câu). "
        f"Gỡ bỏ ràng buộc bao phủ ở cùng [[M:d40]] đẩy thiếu bao phủ lên 23,5% ở B3 và 27,3% ở P2 kèm sai số tăng thêm "
        f"+0,65 đến +1,28 điểm. Phần B Bảng 6 và Hình 4 (Recall gộp khớp hoàn toàn, M3 của P2 đạt 60,6% và M5 đạt "
        f"13,4%) cho thấy co biên rất nặng ở hai cực (Recall M5 của B3 chỉ 1,8%, Bias −221,8 Elo; 4×IRT đạt 0,0% ở M5), "
        f"khẳng định cần ưu tiên RMSE liên tục và RMSE từng thành phần thay vì phân loại cứng M1–M5."
    )

    h2("3.4. Độ nhạy K_0, α, xử lý thiếu thời gian phản xạ và kiểm định áp lực (E5–E6)")
    e5m = {(r["param"], r["value"]): r for r in E5}
    k0_rg = K0_E26["rapid_guessing_20"]
    k0_hi = K0_E26["high_overlap_40"]
    k0_fc = K0_E26["fast_high_ability_clean"]
    t7_rows = [
        ["Phần A: Quét độ nhạy K_0 (mở rộng vượt 260), α, τ, R_0 và thiếu RT của B3 (50 hạt giống 60001–60050)"],
        ["Quét K_0 = 220 / 260 / 320 / 360 / 400",
         f"RG 20% Avg: {fv(k0_rg['220']['B3_rmseAvg']['mean'],1)} / {fv(k0_rg['260']['B3_rmseAvg']['mean'],1)} / {fv(k0_rg['320']['B3_rmseAvg']['mean'],1)} / {fv(k0_rg['360']['B3_rmseAvg']['mean'],1)} / {fv(k0_rg['400']['B3_rmseAvg']['mean'],1)}",
         f"RG 4Sk: {fv(k0_rg['220']['B3_rmse4Skills']['mean'],1)}→{fv(k0_rg['360']['B3_rmse4Skills']['mean'],1)} | Cao 40%: {fv(k0_hi['260']['B3_rmseAvg']['mean'],1)}→{fv(k0_hi['360']['B3_rmseAvg']['mean'],1)}",
         f"P1−B3 bất biến: RG +0,57..+0,78; Giỏi sạch −0,51..−0,63"],
        ["Quét α = 0 / 0,05 / 0,10 / 0,20 / 0,40 / 1,00",
         f"RG 20%: {fv(SW['rapid_guessing_20']['0']['rmseAvg']['mean'],1)} / {fv(SW['rapid_guessing_20']['0.05']['rmseAvg']['mean'],1)} / {fv(SW['rapid_guessing_20']['0.1']['rmseAvg']['mean'],1)} / {fv(SW['rapid_guessing_20']['0.2']['rmseAvg']['mean'],1)} / {fv(SW['rapid_guessing_20']['0.4']['rmseAvg']['mean'],1)} / {fv(SW['rapid_guessing_20']['1']['rmseAvg']['mean'],1)}",
         f"Cao 40%: {fv(SW['high_overlap_40']['0']['rmseAvg']['mean'],1)} / {fv(SW['high_overlap_40']['0.05']['rmseAvg']['mean'],1)} / {fv(SW['high_overlap_40']['0.1']['rmseAvg']['mean'],1)} / {fv(SW['high_overlap_40']['0.2']['rmseAvg']['mean'],1)} / {fv(SW['high_overlap_40']['0.4']['rmseAvg']['mean'],1)} / {fv(SW['high_overlap_40']['1']['rmseAvg']['mean'],1)}",
         f"Giỏi sạch: {fv(SW['fast_high_ability_clean']['0']['rmseAvg']['mean'],1)}→{fv(SW['fast_high_ability_clean']['1']['rmseAvg']['mean'],1)}"],
        ["Ngưỡng τ = 3,0 / 5,0 / 5,6 / 9,0 s",
         f"Inf: {fv(e5m[('tauSec','3')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','5')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','5.6')]['infRmseAvg'],1)} / {fv(e5m[('tauSec','9')]['infRmseAvg'],1)}",
         f"RG: {fv(e5m[('tauSec','3')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','5')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','5.6')]['rgRmseAvg'],1)} / {fv(e5m[('tauSec','9')]['rgRmseAvg'],1)}",
         "FPR: 0,00 / 0,17 / 0,34 / 3,97%"],
        ["Khởi tạo R_0 = 1100 / 1250 / 1350",
         f"Inf: {fv(e5m[('R0','1100')]['infRmseAvg'],1)} / {fv(e5m[('R0','1250')]['infRmseAvg'],1)} / {fv(e5m[('R0','1350')]['infRmseAvg'],1)}",
         f"RG: {fv(e5m[('R0','1100')]['rgRmseAvg'],1)} / {fv(e5m[('R0','1250')]['rgRmseAvg'],1)} / {fv(e5m[('R0','1350')]['rgRmseAvg'],1)}",
         "Bias RG: −106,1 / −14,2 / +45,2"],
        ["Thiếu RT 10% & 30%: w = 1 vs loại bỏ",
         f"10%: {fv(e5m[('missingRT_weight1','10%')]['infRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','10%')]['infRmseAvg'],1)} | 30%: {fv(e5m[('missingRT_weight1','30%')]['infRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','30%')]['infRmseAvg'],1)}",
         f"10%: {fv(e5m[('missingRT_weight1','10%')]['rgRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','10%')]['rgRmseAvg'],1)} | 30%: {fv(e5m[('missingRT_weight1','30%')]['rgRmseAvg'],1)} vs {fv(e5m[('missingRT_drop','30%')]['rgRmseAvg'],1)}",
         "w = 1 giảm 3,6–5,8 (10%) & 11,8–18,6 (30%)"],
        ["Phần B: Kiểm định áp lực E6 (50 hạt giống 60001–60050; báo cáo RMSE_avg của B2, B3, B6-4DHard, B6-4DMix và Δ(P1 − B3))"],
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
        "Độ nhạy K_0, α, τ, R_0, thiếu RT (E5) và bốn kiểm định áp lực (E6) trên tập mở rộng 50 hạt giống (60001–60050)",
        ["Hạng mục khảo sát", "Informative / B2–B3 / RG 20%", "RG 20% / 4×IRT / Cao 40%", "Ghi nhận & Δ(P1 − B3) [CI 95%]"],
        t7_rows,
        col_widths=[3.6, 3.7, 3.65, 3.55],
        center_cols=[1, 2],
        font_size=6.9,
        keep_together=True,
        bold_prefixes=(),
    )

    body_para(
        "Bảng 7 làm rõ hai đánh đổi tham số quan trọng. Thứ nhất, khi mở rộng lưới hiệu chuẩn K_0 vượt biên 260 "
        "(lên tới 450 trên tập hiệu chuẩn riêng), điểm tối ưu nội miền theo riêng RMSE_avg là K_0 = 360 (τ = 5,0 s) "
        "cho mọi α ∈ {0..0,4}, giúp giảm RMSE_avg ở RG 20% xuống 162,0; tuy nhiên RMSE_4Skills lại tăng vọt từ 228,1 "
        "(K_0 = 260) lên 254,7 (K_0 = 360, xấu thêm 26,6 điểm) và Cao 40% cũng xấu đi từ 210,8 lên 221,2. Do đó, "
        "K_0 = 260 là trần thiết kế hợp lý để cân bằng giữa điểm tổng và sai số từng thành phần; đồng thời trên toàn "
        "dải K_0 ∈ [220; 400], chênh lệch P1 − B3 vẫn giữ nguyên dấu và độ lớn thực tiễn nhỏ. Thứ hai, ở RG 20% và "
        "Cao 40%, sai số tăng đơn điệu theo [[M:alpha]] (chênh giữa α = 0 và 0,05–0,10 chỉ 0,29–0,89 điểm), còn ở "
        "kịch bản giỏi làm nhanh sạch (FPR 2,27%), trọng số mềm giảm sai số từ 159,3 xuống 158,8 (α = 0,1) và 157,2 "
        "(α = 0,4). Trên bốn kịch bản áp lực E6, khi tách riêng từng đối chứng 4×IRT, B3 ([[M:alpha0]]) thấp hơn "
        "B6-4DHard trên RMSE_avg ở cả bốn kịch bản (dù vẫn kém 4×IRT khoảng 14–16 điểm trên RMSE_4Skills); đối với "
        "B6-4DMix, B3 thấp hơn ở độ khó nhiễu (168,4 vs 169,6) và độ phân biệt biến thiên (168,9 vs 170,3), nhưng "
        "B6-4DMix nhỉnh hơn B3 ở cả hai kịch bản giỏi làm nhanh gồm RG 20% (171,2 vs 171,5) và sạch 0% (159,2 vs "
        "159,3). Với thiếu RT 10–30%, đặt [[M:w1]] kèm cờ đánh dấu giảm 3,6–5,8 điểm (thiếu 10%) và 11,8–18,6 điểm "
        "(thiếu 30%; chung 3,6–18,6 điểm RMSE_avg) dưới giả định thiếu ngẫu nhiên."
    )

    # =========================================================================
    # 4. KẾT LUẬN VÀ GIỚI HẠN
    # =========================================================================
    h1("4. KẾT LUẬN VÀ GIỚI HẠN")
    body_para(
        "Nghiên cứu mô phỏng này lượng hóa ranh giới hiệu quả của Elo đa chiều đối xứng giữa các câu hỏi (TAME-Lite) "
        "trước hành vi đoán nhanh khi đối chiếu với 4×IRT độc lập và 4×IRT hỗn hợp hai trạng thái cùng thông tin RT. "
        "Bốn kết luận có điều kiện gồm: (1) trong giao thức mô phỏng đã khảo sát với trần thiết kế K_0 = 260 và "
        "[[M:tau5]], lọc cứng ([[M:alpha0]]) giảm 17,72 điểm RMSE_avg (9,56%) và 25,99 điểm RMSE_4Skills so với Elo "
        "không RT ở RG 20%, chỉ lệch +0,10 đến +0,28 điểm ở điều kiện sạch/rỗng; lọc cứng nhỉnh hơn các mức trọng số "
        "mềm đã thử (α = 0,05–0,40) khi có RG dù chênh lệch thực tiễn so với α = 0,10 nhỏ (0,38% RMSE) và bất biến "
        "trên dải K_0 ∈ [220; 400], còn trọng số mềm chỉ có lợi ở điều kiện sạch có FPR nhóm giỏi cao; (2) so với "
        "4×IRT 3PL độc lập, Elo lọc cứng tạo chênh lệch nhỏ về thực tiễn trên RMSE_avg ở chồng lấn thấp nhưng kém cả "
        "4×IRT lọc cứng lẫn 4×IRT hỗn hợp hai trạng thái trên RMSE_4Skills và ở vùng 40% RG chồng lấn cao (chỉ 1D-IRT "
        "mới suy sụp); (3) lan tỏa mạnh gây hại khi tương quan thấp hoặc hồ sơ lệch, còn [[M:L2_obs]] tương đối ổn "
        "định trong các kịch bản đã khảo sát nhưng cần hiệu chuẩn lại khi chuyển sang cấu trúc chưa biết; và (4) dừng "
        "sớm có bao phủ không hữu ích ở đề 15 câu có 20% RG (chỉ tiết kiệm 0,06 câu ở B3 và 0,18 câu ở P2), đồng thời "
        "xuất hiện 21,0% học viên thiếu bao phủ ở tối thiểu một thành phần (hai quan sát đồng thời, không khẳng định "
        "thiếu bao phủ là nguyên nhân duy nhất)."
    )
    body_para(
        "Bốn giới hạn cần lưu ý: thứ nhất, mọi bằng chứng thuộc phạm vi mô phỏng; cần ưu tiên RMSE liên tục và RMSE "
        "từng thành phần, không coi năm mức nội bộ M1–M5 là bậc CEFR ngoại sinh hay đủ cơ sở phân lớp hai biên; thứ "
        "hai, đối chứng 4×IRT độc lập chưa đại diện cho MIRT có tiên nghiệm tương quan; thứ ba, ngưỡng 5,0 giây chỉ là "
        "lựa chọn trong giao thức mô phỏng, không mặc định phù hợp chung cho câu ngữ pháp, đoạn đọc và tệp nghe thực "
        "tế, đồng thời thiếu RT thực tế có thể không ngẫu nhiên; thứ tư, chưa đo thời gian hay tài nguyên thực thi trên "
        "thiết bị thật nên không suy luận về ưu thế tốc độ phần cứng. Hướng nghiên cứu tiếp theo sẽ thí điểm trên "
        "người học thực tế, hiệu chỉnh ngưỡng RT theo từng dạng câu hỏi và đối chiếu với MIRT tương quan."
    )

    # =========================================================================
    # LỜI CẢM ƠN VÀ CÁC TUYÊN BỐ (Anonymized cleanly if blind=True)
    # =========================================================================
    h1("LỜI CẢM ƠN VÀ CÁC TUYÊN BỐ", before=5, after=2)
    if blind:
        body_para(
            "Lời cảm ơn và thông tin đóng góp tác giả được lược bỏ tạm thời theo quy trình phản biện kín. "
            "Khả năng tái lập và dữ liệu bổ sung: gói mã nguồn độc lập (src/, data/questionBank_schema.json, "
            "configs/final_locked_v5.json, 18/18 kiểm thử đơn vị, kịch bản thực nghiệm E1–E6, kiểm chứng K_0, bảng "
            "bổ sung đủ 40 kiểm định MC4 và kịch bản vẽ hình) đã được đóng gói sẵn sàng cung cấp ẩn danh cho Ban "
            "Biên tập và người phản biện. Khai báo công cụ hỗ trợ: công cụ hỗ trợ biên tập ngôn ngữ và kiểm tra định "
            "dạng có được sử dụng; toàn bộ thiết kế nghiên cứu, mã nguồn, phân tích số liệu và trách nhiệm học thuật "
            "thuộc về nhóm tác giả. Xung đột lợi ích: không có xung đột lợi ích."
        )
    else:
        body_para(
            "Nhóm tác giả xin cảm ơn Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh đã tạo "
            "điều kiện thuận lợi cho nghiên cứu. Khả năng tái lập và dữ liệu bổ sung: gói mã nguồn độc lập (src/, "
            "data/questionBank_schema.json, configs/final_locked_v5.json, 18/18 kiểm thử đơn vị, kịch bản E1–E6, kiểm "
            "chứng mở rộng K_0, bảng bổ sung đủ 40 kiểm định MC4 và kịch bản vẽ hình) được lưu trữ bởi nhóm tác giả "
            "và sẵn sàng cung cấp dưới dạng tài liệu bổ sung cho Ban Biên tập và người phản biện. Đóng góp tác giả: "
            "Đinh Thị Tâm định hướng, rà soát phương pháp và hiệu đính; Đào Thanh Trọng thiết kế mô phỏng, lập trình và "
            "phân tích; Lê Cường Quốc "
            "và Võ Nguyễn Khánh Quỳnh hỗ trợ chuẩn bị ngân hàng câu hỏi, kiểm tra số liệu và tổng quan tài liệu. Khai "
            "báo công cụ hỗ trợ: nhóm tác giả có sử dụng công cụ hỗ trợ biên tập ngôn ngữ và kiểm tra định dạng; toàn "
            "bộ thiết kế nghiên cứu, mã nguồn, phân tích và trách nhiệm học thuật thuộc về nhóm tác giả. Xung đột lợi "
            "ích: không có xung đột lợi ích."
        )

    # =========================================================================
    # TÀI LIỆU THAM KHẢO — STRICTLY ORDERED BY FIRST APPEARANCE [1]..[17]
    # =========================================================================
    h1("TÀI LIỆU THAM KHẢO", before=6, after=2.5)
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
        ("[12]. Pelánek R. - Applications of the Elo rating system in adaptive educational systems, Computers & Education ", "98", " (2016) 169-179, https://doi.org/10.1016/j.compedu.2016.03.017."),
        ("[13]. Abdelrahman G., Wang Q., and Nunes B. - Knowledge tracing: A survey, ACM Computing Surveys ", "55", " (11) (2023) 1-37, https://doi.org/10.1145/3569576."),
        ("[14]. Bolsinova M., Gergely B., and Brinkhuis M. J. S. - Keeping Elo alive: Evaluating and improving measurement properties of learning systems based on Elo ratings, British Journal of Mathematical and Statistical Psychology ", "79", " (1) (2026) 95-110, https://doi.org/10.1111/bmsp.12395."),
        ("[15]. Kong X. J., Wise S. L., and Bhola D. S. - Setting the response time threshold parameter to differentiate solution behavior from rapid-guessing behavior, Educational and Psychological Measurement ", "67", " (4) (2007) 606-619, https://doi.org/10.1177/0013164406294779."),
        ("[16]. Wise S. L. and DeMars C. E. - An application of item response time: The effort-moderated IRT model, Journal of Educational Measurement ", "43", " (1) (2006) 19-38, https://doi.org/10.1111/j.1745-3984.2006.00002.x."),
        ("[17]. Council of Europe - Common European Framework of Reference for Languages: Learning, Teaching, Assessment - Companion Volume, Council of Europe Publishing, Strasbourg, 2020.", None, ""),
    ]
    for pre, vol, suf in REFS:
        p = make_para(None, size=9.5, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=0.5, left_indent=0.90)
        p.paragraph_format.first_line_indent = Cm(-0.68)
        add_run(p, pre, size=9.5)
        if vol:
            add_run(p, vol, size=9.5, bold=True)
            add_run(p, suf, size=9.5)

    # =========================================================================
    # ABSTRACT & COMMITMENT BLOCK (Kept cleanly together, <= 12 pages total!)
    # =========================================================================
    h1("ABSTRACT", before=7, after=3)
    make_para(
        "ROBUSTNESS OF MULTIDIMENSIONAL ELO TO RAPID GUESSING IN ENGLISH PLACEMENT ASSESSMENT: A SIMULATION STUDY",
        size=10.5, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=1, after=4, keep_with_next=True
    )
    if blind:
        make_para("[Anonymized for double-blind peer review]", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=4, keep_with_next=True)
    else:
        p_auth_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1, keep_with_next=True)
        add_run(p_auth_en, "Dinh Thi Tam", size=10.5)
        add_run(p_auth_en, "*", size=10.5, sup=True)
        add_run(p_auth_en, ", Dao Thanh Trong, Le Cuong Quoc, Vo Nguyen Khanh Quynh", size=10.5)
        make_para("Faculty of Information Technology, Ho Chi Minh City University of Industry and Trade", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=1, keep_with_next=True)
        p_mail_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.RIGHT, before=1, after=3, keep_with_next=True)
        add_run(p_mail_en, "*", size=10.5, sup=True)
        add_run(p_mail_en, "Email: tamdt@huit.edu.vn", size=10.5)

    make_para(
        f"Rapid guessing (RG) in short, low-stakes English placement tests distorts ability estimation in both Elo "
        f"and three-parameter item response theory (IRT 3PL). This simulation study characterizes the empirical "
        f"boundaries of hard filtering (α = 0) versus soft response-time (RT) weighting in TAME-Lite, a between-item "
        f"four-component multidimensional Elo model (grammar, vocabulary, listening, reading; [[M:c025en]]), "
        f"benchmarked against independent 4×IRT 3PL and unsupervised two-state mixture 4×IRT using matched RT "
        f"information. Across 200 main test seeds and a separate 50-seed extended set (1,000 virtual learners each), "
        f"hard filtering lowers RMSE_avg to {M_RG['B3_MultiEloHardRG']['rmseAvg']['mean']:.2f} (RMSE_4Skills "
        f"{M_RG['B3_MultiEloHardRG']['rmse4Skills']['mean']:.2f}) under 20% RG, improving by "
        f"{abs(P_RG['B3_Hard - B2_NoRT']['dRmseAvg']['mean']):.2f} Elo points over no-RT Elo with only a +0.22 "
        f"clean-condition penalty and a small practical gap (0.64 points, 0.38%) over α = 0.1. Compared with "
        f"independent 4×IRT, hard-filtered Elo yields a small practical difference on RMSE_avg at low overlap while "
        f"trailing by 14.7–15.3 points on RMSE_4Skills and under 40% RG with high overlap. K_0 cap trade-offs, "
        f"observable spillover, early-stopping coverage, and M1–M5 shrinkage limits are also quantified.",
        size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=1, after=3, first_line=0.75
    )
    p_kw_en = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=4)
    add_run(p_kw_en, "Keywords: ", size=10.5, italic=True)
    add_run(p_kw_en, "multidimensional Elo, rapid guessing, response time, 4×IRT 3PL, simulation study.", size=10.5)

    if not blind:
        make_para("Tôi xin cam kết bài báo này chưa được đăng và gửi đăng ở bất kỳ tạp chí nào khác.", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=3, after=2, keep_with_next=True)
        make_para("Tác giả:", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=1, keep_with_next=True)
        make_para("\tHọ và tên: Đinh Thị Tâm", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=1, keep_with_next=True)
        make_para("\tSố điện thoại liên hệ: ................................................", size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=1, after=0)

    cp = doc.core_properties
    cp.author = "" if blind else "Đinh Thị Tâm"
    cp.last_modified_by = "" if blind else "Đinh Thị Tâm"
    cp.comments = ""
    cp.title = "Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng"
    cp.keywords = "Elo đa chiều, đoán nhanh, thời gian phản xạ, 4×IRT 3PL, nghiên cứu mô phỏng"
    cp.created = datetime.datetime(2026, 12, 27, 10, 20, 0)
    cp.modified = datetime.datetime(2026, 12, 27, 10, 25, 0)

    doc.save(out_path)
    print("Successfully built:", out_path)

if __name__ == "__main__":
    build_manuscript(TARGET_MAIN, blind=False)
    build_manuscript(TARGET_BLIND, blind=True)
    parent_dir = os.path.abspath(os.path.join(RESEARCH_ROOT, ".."))
    if os.path.basename(parent_dir) == "BaiBao":
        shutil.copy2(TARGET_MAIN, os.path.join(parent_dir, "VN_V7.docx"))
        shutil.copy2(TARGET_BLIND, os.path.join(parent_dir, "VN_V7_Blind.docx"))
        print("Mirrored V7 main & blind to:", parent_dir)
