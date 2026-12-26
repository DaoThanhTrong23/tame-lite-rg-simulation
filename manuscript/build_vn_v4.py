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
    mr, mtxt, msub, msup, msubsup, mfrac, mdelim, mcases, macc, mbar,
    append_inline_math, add_display_equation,
)

RESEARCH_ROOT = os.path.abspath(os.path.join(SCRIPT_DIR, ".."))
RES_DIR = os.path.join(RESEARCH_ROOT, "results", "summary")
FIG_DIR = os.path.join(RESEARCH_ROOT, "figures")
TARGET_MAIN = r"D:\KLCN_UngDungHocTiengAnh\BaiBao\VN_V4.docx"
TARGET_MIRROR = os.path.join(SCRIPT_DIR, "VN_V4.docx")

bundle = json.load(open(os.path.join(RES_DIR, "v4_full_results.json"), encoding="utf-8"))
LOCK = bundle["metadata"]["lockedConfig"]
E1 = bundle["E1"]
E2 = bundle["E2"]
E3 = bundle["E3"]
E4 = bundle["E4"]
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
# 2. INLINE NATIVE WORD OMML MATH REGISTRY & PARAGRAPH HELPERS
# ===========================================================================
INLINE_MATH = {
    "ri_vec": lambda: [
        msub(mr("r", bold=True), mr("i")), mr(" = "),
        mdelim([msub(mr("r"), mr("i1")), mr(", "), msub(mr("r"), mr("i2")), mr(", "),
                msub(mr("r"), mr("i3")), mr(", "), msub(mr("r"), mr("i4"))]),
    ],
    "kj": lambda: [mr("k"), mdelim([mr("j")])],
    "bj": lambda: [msub(mr("b"), mr("j"))],
    "Sij": lambda: [msub(mr("S"), mr("ij")), mr(" ∈ "), mdelim([mr("0, 1")], "{", "}")],
    "rik_init": lambda: [msub(mr("r"), mr("ik")), mr(" = 1250")],
    "cj025": lambda: [msub(mr("c"), mr("j")), mr(" = 0,25")],
    "c025": lambda: [mr("c = 0,25")],
    "c025en": lambda: [mr("c = 0.25")],
    "tau": lambda: [mr("τ")],
    "alpha": lambda: [mr("α")],
    "alpha_range": lambda: [mr("α ∈ [0, 1]")],
    "w1": lambda: [mr("w = 1")],
    "w0": lambda: [mr("w = 0")],
    "wt": lambda: [mr("w"), mdelim([mr("t")])],
    "K0": lambda: [msub(mr("K"), mr("0"))],
    "Kcap": lambda: [msub(mr("K"), mtxt("cap"))],
    "Kcap220": lambda: [msub(mr("K"), mtxt("cap")), mr(" = 220")],
    "Kq6": lambda: [msub(mr("K"), mr("q")), mr(" = 6")],
    "S_bern": lambda: [mr("S ~ "), mtxt("Bernoulli"), mdelim([mr("P")])],
    "EwSP": lambda: [mtxt("E"), mdelim([mr("w"), mdelim([mr("t")]), mdelim([mr("S − P")])], "[", "]")],
    "K1_K0": lambda: [msub(mr("K"), mr("1")), mr(" = 180, "), msub(mr("K"), mr("0")), mr(" = 99")],
    "P0394": lambda: [mr("P ≈ 0,394")],
    "lam_set": lambda: [mr("λ ∈ "), mdelim([mr("0; 0,10; 0,25; 0,50")], "{", "}")],
    "L2_eq": lambda: [
        mr("Δ"), msub(mr("r"), mr("l")), mr(" = λ · "), msub(macc(mr("ρ"), "\u0302"), mr("lk")), mr(" · "), msub(mr("Δ"), mr("ij")),
    ],
    "nk2": lambda: [msub(mr("n"), mr("k")), mr(" ≥ 2")],
    "W3": lambda: [mr("W = 3")],
    "delta": lambda: [mr("δ")],
    "ln10_400": lambda: [mfrac([mtxt("ln"), mdelim([mr("10")])], [mr("400")])],
    "prior_eap": lambda: [mtxt("N"), mdelim([mr("1300, "), msup(mr("300"), mr("2"))])],
    "sigma_tau": lambda: [msub(mr("σ"), mr("τ")), mr(" = 0,28")],
    "sigma_tau_w": lambda: [msub(mr("σ"), mr("τ")), mr(" = 0,25")],
    "pi_grid": lambda: [mr("π ∈ "), mdelim([mr("0, 5, 10, 20, 30, 40")], "{", "}"), mr("%")],
    "rho_grid": lambda: [mr("ρ ∈ "), mdelim([mr("0; 0,3; 0,7")], "{", "}")],
    "p_holm_lt": lambda: [msub(mr("p"), mtxt("Holm")), mr(" < 0,001")],
    "p1_locked": lambda: [
        msub(mr("K"), mr("0")), mr(" = "), mr(str(LOCK["p1K0"])), mr(", "),
        msub(mr("K"), mtxt("cap")), mr(" = "), mr(str(LOCK["p1KCap"])), mr(", τ = "),
        mr(fv(LOCK["p1TauSec"], 1)), mtxt(" s, "), mr("α = "), mr(fv(LOCK["p1Alpha"], 1)),
    ],
    "p2_locked": lambda: [
        msub(mr("K"), mr("0")), mr(" = "), mr(str(LOCK["p2K0"])), mr(", λ = "), mr(fv(LOCK["p2SpilloverLambda"], 2)),
    ],
    "tau5": lambda: [mr("τ = 5,0"), mtxt(" s")],
    "tau5en": lambda: [mr("τ = 5.0"), mtxt(" s")],
    "alpha01": lambda: [mr("α = 0,1")],
    "alpha01en": lambda: [mr("α = 0.1")],
    "alpha0": lambda: [mr("α = 0")],
    "R0_1250": lambda: [msub(mr("R"), mr("0")), mr(" = 1250")],
    "t_ge_tau": lambda: [mr("t ≥ τ")],
    "t_lt_tau": lambda: [mr("t < τ")],
    "K45": lambda: [mr("K = 45")],
    "K220": lambda: [mr("K = 220")],
    "pi": lambda: [mr("π")],
    "lam": lambda: [mr("λ")],
    "lam_3": lambda: [mr("λ = 0,10; 0,25; 0,50")],
    "lam025": lambda: [mr("λ = 0,25")],
    "lam050": lambda: [mr("λ = 0,50")],
    "rho0": lambda: [mr("ρ = 0,0")],
    "rho03": lambda: [mr("ρ = 0,3")],
    "rho07": lambda: [mr("ρ = 0,7")],
    "rho0696": lambda: [mr("ρ = 0,696")],
    "d10": lambda: [mr("δ = 10")],
    "d40": lambda: [mr("δ = 40")],
    "ten_m10": lambda: [msup(mr("10"), mr("−10"))],
}

TOKEN_RE = re.compile(
    r"\[\[M:([A-Za-z0-9_]+)\]\]"
    r"|(ΔRMSE_4Skills|ΔRMSE_avg|RMSE_4Skills|RMSE_avg|RMSE_k)"
    r"|(K_cap|K_0|K_q|R_0|p_Holm|n_k|b_j|a_j|T_f)"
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
              before=4, after=2, first_line=None, hanging=None, left_indent=None, right_indent=None,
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
    return make_para(text, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=3.5, after=2, first_line=0.8)

def h1(text, before=14, after=8):
    return make_para(text, size=11, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=before, after=after, keep_with_next=True)

def h2(text):
    return make_para(text, size=11, bold=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=10, after=8, hanging=0.63, keep_with_next=True)

def h3(text):
    return make_para(text, size=11, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=8, after=6, keep_with_next=True)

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

def set_cell_margins(cell, top=24, bottom=24, left=52, right=52):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{m}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)

def add_mau_table(label, title, headers, rows, col_widths=None, center_cols=None, font_size=8.8, keep_together=True, bold_prefixes=("P1", "P2")):
    center_cols = set(center_cols or [])
    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(8)
    p_cap.paragraph_format.space_after = Pt(4)
    p_cap.paragraph_format.left_indent = Cm(1.0)
    p_cap.paragraph_format.right_indent = Cm(1.0)
    p_cap.paragraph_format.line_spacing = 1.0
    p_cap.paragraph_format.keep_with_next = True
    add_run(p_cap, label + " ", size=10, bold=False, italic=True)
    add_rich(p_cap, title, size=10, bold=False, italic=False)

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
        set_cell_margins(cell, top=28, bottom=28)
        p = cell.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.line_spacing = 1.0
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(1.5)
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
            set_cell_margins(merged, top=24, bottom=24)
            p = merged.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(2)
            p.paragraph_format.space_after = Pt(1.5)
            p.paragraph_format.keep_with_next = True
            add_rich(p, rdata[0], size=font_size, bold=True, italic=True)
            continue

        is_bold_row = any(rdata[0].startswith(pref) for pref in bold_prefixes)
        for ci, val in enumerate(rdata):
            cell = row.cells[ci]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_margins(cell, top=22, bottom=22)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.line_spacing = 1.0
            p.paragraph_format.space_before = Pt(1.5)
            p.paragraph_format.space_after = Pt(1.5)
            if keep_together and not is_last:
                p.paragraph_format.keep_with_next = True
            add_rich(p, val, size=font_size, bold=is_bold_row, italic=False)
            if col_widths:
                cell.width = Cm(col_widths[ci])

    sp = doc.add_paragraph()
    sp.paragraph_format.space_before = Pt(0)
    sp.paragraph_format.space_after = Pt(4)
    sp.paragraph_format.line_spacing = 1.0
    return tbl

def add_mau_figure(filename, fig_label, fig_title, width_cm=14.2):
    img_path = os.path.join(FIG_DIR, filename)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(6)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.line_spacing = 1.0
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Cm(width_cm))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_cap.paragraph_format.space_before = Pt(2)
    p_cap.paragraph_format.space_after = Pt(8)
    p_cap.paragraph_format.left_indent = Cm(1.0)
    p_cap.paragraph_format.right_indent = Cm(1.0)
    p_cap.paragraph_format.line_spacing = 1.0
    add_run(p_cap, fig_label + " ", size=10, bold=False, italic=True)
    add_rich(p_cap, fig_title, size=10, bold=False, italic=False)

# Shorthand lookups from verified JSON
M_INF = E1["informative"]["models"]
M_WEAK = E1["weak"]["models"]
M_NULL = E1["shuffled_null"]["models"]
M_RG = E1["rapid_guessing"]["models"]
P_RG = E1["rapid_guessing"]["paired"]
P_INF = E1["informative"]["paired"]
P_NULL = E1["shuffled_null"]["paired"]

# ===========================================================================
# FRONT MATTER (Exact MAU_TapChi.doc Page 1 + hdaneditv3 Section 2.1 Title)
# ===========================================================================
p_title = make_para(None, size=14, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=20, after=14)
add_run(p_title, "ĐÁNH GIÁ ĐỘ VỮNG CỦA ELO ĐA CHIỀU TRƯỚC HÀNH VI ĐOÁN NHANH TRONG ĐÁNH GIÁ NĂNG LỰC TIẾNG ANH ĐẦU VÀO: NGHIÊN CỨU MÔ PHỎNG", size=14, bold=True)

p_auth = make_para(None, size=12, bold=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=2)
add_run(p_auth, "Đinh Thị Tâm", size=12, bold=True)
add_run(p_auth, "*", size=12, bold=True, sup=True)
add_run(p_auth, ", Đào Thanh Trọng, Lê Cường Quốc, Võ Nguyễn Khánh Quỳnh", size=12, bold=True)
make_para(
    "Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh",
    size=11, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=2
)
p_mail = make_para(None, size=11, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=2)
add_run(p_mail, "*", size=11, sup=True)
add_run(p_mail, "Email: tamdt@huit.edu.vn", size=11)
make_para(
    "Ngày nhận bài: .../.../2026; Ngày chấp nhận đăng: .../.../2026",
    size=11, italic=False, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=4
)

# ===========================================================================
# TÓM TẮT (195 words — strictly within 100-250 words per hdaneditv3 Section 14)
# ===========================================================================
h1("TÓM TẮT", before=12, after=6)
make_para(
    f"Hành vi đoán nhanh trong bài kiểm tra tiếng Anh đầu vào ngắn làm sai lệch ước lượng năng lực của cả "
    f"Elo lẫn IRT 3PL. Nghiên cứu mô phỏng này đề xuất TAME-Lite, biến thể Elo đa chiều trên bốn thành phần "
    f"ngữ pháp, từ vựng, nghe, đọc với cập nhật đối xứng có trần, tham số đoán mò [[M:c025]] và trọng số thời "
    f"gian nhị phân không khuếch đại. Trên giao thức ba giai đoạn chống rò rỉ dữ liệu gồm 20 hạt giống hiệu "
    f"chuẩn và 200 hạt giống kiểm tra độc lập với 1.000 học viên ảo mỗi lần lặp, tại mức nhiễm 20% đoán nhanh, "
    f"TAME-Lite đạt RMSE_avg {fv(M_RG['P1_TameLite']['rmseAvg']['mean'])}, giảm "
    f"{fv(abs(P_RG['P1 - B2_NoRT']['dRmseAvg']['mean']))} điểm Elo so với Elo đa chiều không thời gian và chỉ "
    f"lệch {fvs(P_INF['P1 - B2_NoRT']['dRmseAvg']['mean'])} điểm ở điều kiện sạch. Khi đối chứng cùng thông tin "
    f"thời gian, IRT 3PL có lọc đoán nhanh vượt trội ở độ chồng lấn thấp nhưng suy giảm mạnh hơn TAME-Lite khi "
    f"đoán nhanh đạt 30-40% kèm chồng lấn cao. Thực nghiệm cũng cho thấy lan tỏa chỉ có lợi khi tương quan dương, "
    f"dừng sớm có bao phủ hiếm kích hoạt ở đề 15 câu có đoán nhanh, và các bậc A1-C1 nội bộ cần thí điểm người "
    f"học thật trước khi xác thực CEFR.",
    size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=0, after=2, first_line=0.8
)
p_kw = make_para(None, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=8, after=4)
add_run(p_kw, "Từ khóa: ", size=11, italic=True)
add_run(p_kw, "Elo đa chiều, đoán nhanh, trọng số thời gian phản xạ, lan tỏa năng lực, nghiên cứu mô phỏng.", size=11)

# ===========================================================================
# 1. MỞ ĐẦU
# ===========================================================================
h1("1. MỞ ĐẦU")
body_para(
    "Trong các ứng dụng tự học tiếng Anh trên thiết bị di động, bài kiểm tra đầu vào ngắn cần ước lượng đồng "
    "thời nhiều thành phần năng lực như ngữ pháp, từ vựng, nghe và đọc trong giới hạn 10-15 câu hỏi. Các "
    "khảo sát quốc tế cho thấy trình độ tiếng Anh của người học tại Việt Nam phân hóa rõ giữa nhóm tiếp nhận "
    "và nhóm sản sinh [1], [2], [3], khiến việc quy kết quả đầu vào về một điểm tổng duy nhất che khuất "
    "thành phần cần bổ trợ. Tuy nhiên, do bài kiểm tra đầu vào thường ít áp lực điểm số, hành vi bấm đoán "
    "nhanh trước khi kịp đọc đề xuất hiện phổ biến và kéo sai lệch ước lượng năng lực ở cả mô hình tâm lý "
    "trắc lượng IRT 3PL lẫn hệ thống xếp hạng Elo [4], [5], [6], [7]."
)
body_para(
    "Các mở rộng Elo giáo dục gần đây đã tích hợp tốc độ trả lời [8], hệ số nhạy động [9] hoặc năng lực đa "
    "chiều [10], [11], nhưng vẫn tồn tại ba khoảng trống thực nghiệm: thứ nhất, các cơ chế hệ số K bất đối "
    "xứng theo đáp án và khuếch đại trọng số thời gian có thể gây độ chệch dương và tăng phương sai ở điều "
    "kiện không đoán nhanh; thứ hai, chưa có đánh giá công bằng đặt Elo có lọc đoán nhanh bên cạnh mô hình "
    "IRT 3PL dùng cùng thông tin thời gian và cùng ngân sách câu hỏi trên nhiều mức chồng lấn thời gian phản "
    "xạ; thứ ba, hiệu quả của lan tỏa giữa các thành phần và quy tắc dừng sớm hiếm khi được kiểm chứng trên "
    "các cấu trúc tương quan khác nhau, hồ sơ lệch kỹ năng mạnh và tỷ lệ thiếu bao phủ từng thành phần."
)
body_para(
    "Nghiên cứu mô phỏng này tập trung giải quyết bốn câu hỏi nghiên cứu: (RQ1) Cơ chế giảm trọng số lượt "
    "đoán nhanh trong Elo đa chiều đối xứng có giảm sai số ước lượng với cùng số câu hỏi và cùng thông tin "
    "thời gian hay không; (RQ2) Cập nhật đối xứng và trọng số thời gian tối giản có ổn định ở điều kiện không "
    "nhiễm, điều kiện rỗng và khi thời gian phản xạ chồng lấn hay không; (RQ3) Cơ chế lan tỏa giữa các thành "
    "phần có ích hay gây hại khi tương quan thay đổi và ở hồ sơ lệch kỹ năng mạnh; và (RQ4) Dừng sớm có ràng "
    "buộc bao phủ từng thành phần có tiết kiệm số câu mà vẫn giữ độ chính xác phân nhóm nội bộ hay không. "
    "Bốn giả thuyết định hướng tương ứng gồm: (H1) giảm trọng số đoán nhanh làm giảm sai số khi có nhiễu đoán "
    "nhanh; (H2) cập nhật đối xứng không khuếch đại loại bỏ độ chệch dương của K bất đối xứng ở điều kiện "
    "chuẩn; (H3) lan tỏa chỉ có lợi khi các thành phần tương quan dương phù hợp; và (H4) dừng sớm cần ràng "
    "buộc bao phủ tối thiểu trên từng thành phần. Cần xác định rõ phạm vi: toàn bộ kết quả dưới đây đến từ "
    "mô phỏng có kiểm soát với lấy mẫu phân tầng cố định, bốn thành phần được mô hình hóa không đại diện đầy "
    "đủ bốn kỹ năng giao tiếp toàn diện và các phân nhóm A1-C1 là ngưỡng vận hành nội bộ chưa hiệu chuẩn CEFR "
    "ngoại sinh [12]."
)
body_para(
    "Đóng góp đã được kiểm chứng thực nghiệm của bài báo gồm ba điểm có điều kiện: thứ nhất, đề xuất biến thể "
    "tối giản TAME-Lite loại bỏ cơ chế K bất đối xứng và khuếch đại thời gian, kèm chứng minh giải tích cho "
    "nguồn chệch dương của phiên bản trước; thứ hai, xây dựng giao thức mô phỏng ba giai đoạn chống rò rỉ dữ "
    "liệu, bổ sung đối chứng IRT 3PL có xử lý đoán nhanh cùng thông tin thời gian, khảo sát sáu mức tỷ lệ đoán "
    "nhanh qua ba độ chồng lấn, bốn cấu trúc tương quan gồm cả hồ sơ lệch kỹ năng và ba kịch bản áp lực; thứ "
    "ba, lượng hóa trung thực ranh giới giữa lợi ích và giới hạn của từng thành phần thuật toán, bao gồm cả "
    "các trường hợp phương pháp thua đối chứng IRT hoặc cơ chế dừng sớm không hiệu quả."
)

# ===========================================================================
# 2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU
# ===========================================================================
h1("2. CƠ SỞ LÝ THUYẾT VÀ PHƯƠNG PHÁP NGHIÊN CỨU")
h2("2.1. Tổng quan các nghiên cứu liên quan")
body_para(
    "Trong tâm lý trắc lượng học, mô hình IRT 3PL [4], [5] mô tả xác suất trả lời đúng theo năng lực tiềm ẩn, "
    "độ phân biệt, độ khó và xác suất đoán mò, làm nền tảng cho kiểm tra thích nghi chọn câu theo thông tin "
    "Fisher. Để khai thác thời gian phản xạ, van der Linden [6] đề xuất mô hình phân cấp log-normal liên kết "
    "tốc độ cá nhân và năng lực, trong khi Wise và Kong [7] cùng Kong và cộng sự [13] chỉ ra các lượt trả lời "
    "ngắn bất thường phản ánh hành vi đoán nhanh cần được tách ngưỡng để tránh làm chệch ước lượng năng lực."
)
body_para(
    "Ở nhánh xếp hạng Elo cho giáo dục, Pelánek [14] và Abdelrahman cùng cộng sự [15] tổng kết ưu điểm gọn "
    "nhẹ và khả năng cập nhật trực tuyến của Elo. Nghiên cứu kế thừa ba hướng mở rộng trực tiếp: Klinkenberg "
    "và cộng sự [8] cùng Vermeiren và cộng sự [9] khai thác tốc độ trả lời và hệ số K động trong Elo một chiều "
    "trên nền Math Garden; Bolsinova và cộng sự [16] phân tích độ ổn định và tính chất đo lường của chuỗi Elo "
    "thích nghi; còn Vermeiren và cộng sự [10] cùng Zhang và cộng sự [11] phát triển các mô hình Elo đa chiều "
    "như MERS và MELO cho ước lượng đa thành phần và hiệu chỉnh câu hỏi trực tuyến. Khác với các công trình "
    "trên vốn chưa kết hợp đồng thời ước lượng đa thành phần, tham số đoán mò và cơ chế giảm trọng số đoán "
    "nhanh trước đối chứng IRT có lọc đoán nhanh cùng thông tin, bài báo này khảo sát trực tiếp độ vững của "
    "Elo đa chiều đối xứng tối giản trước hành vi đoán nhanh."
)

h2("2.2. Đặc tả phương pháp TAME-Lite và phân tích cập nhật đối xứng")
body_para(
    "Ký hiệu [[M:ri_vec]] là vector năng lực bốn thành phần ngữ pháp, từ vựng, nghe, đọc của người học i; câu "
    "hỏi j thuộc thành phần [[M:kj]] có độ khó [[M:bj]]; đáp án [[M:Sij]]. Theo mốc khởi tạo của phiên bản "
    "trước, cả bốn thành phần được khởi tạo tại [[M:rik_init]] và khảo sát độ nhạy ở mục 3.5. Xác suất trả "
    "lời đúng kỳ vọng theo dạng Elo gắn tham số đoán mò IRT 3PL được định nghĩa tại công thức (1):"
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
    "Trong mô phỏng trắc nghiệm bốn lựa chọn, [[M:cj025]] được dùng như một giả định mô hình hóa chứ không "
    "mặc định mọi câu hỏi thực tế có xác suất đoán đúng đồng nhất. Để khắc phục hiện tượng khuếch đại phương "
    "sai ở điều kiện sạch của hàm bốn vùng có hệ số 1,5 trước đây, TAME-Lite sử dụng hàm trọng số tin cậy "
    "thời gian nhị phân tối giản không khuếch đại tại công thức (2), với ngưỡng [[M:tau]] và hệ số giảm trọng "
    "số [[M:alpha_range]] khóa trên tập hiệu chuẩn độc lập:"
)
add_display_equation(
    doc,
    [
        mr("w"), mdelim([mr("t")]), mr(" = "),
        mcases([
            ([mr("α")], [mtxt("nếu "), mr("t < τ")]),
            ([mr("1")], [mtxt("nếu "), mr("t ≥ τ"), mtxt(" hoặc thiếu RT")]),
        ]),
    ],
    eq_num="(2)",
)
body_para(
    "Khi dữ liệu thời gian phản xạ bị thiếu hoặc không hợp lệ, thuật toán đặt [[M:w1]] kèm cờ đánh dấu thiếu "
    "RT thay vì gán cứng 8 giây như một giá trị đo được, và so sánh trực tiếp với phương án loại bỏ lượt thiếu "
    "RT ở mục 3.5. Nhãn đoán nhanh thật trong mô phỏng tuyệt đối không được truyền vào thuật toán ước lượng mà "
    "chỉ dùng làm mốc oracle chẩn đoán. Hệ số nhạy động có trần và quy tắc cập nhật đối xứng bằng số thực "
    "nhằm tránh sai số lượng tử hóa được biểu diễn tại công thức (3) và (4):"
)
add_display_equation(
    doc,
    [
        msub(mr("K"), mr("ij")), mr(" = "), mtxt("min"), mdelim([msub(mr("K"), mtxt("cap")), mr("; "), msub(mr("K"), mr("0")), mr(" · w"), mdelim([msub(mr("t"), mr("ij"))])]),
        mr(";     "),
        msub(mr("Δ"), mr("ij")), mr(" = "), msub(mr("K"), mr("ij")), mdelim([msub(mr("S"), mr("ij")), mr(" − "), msub(mr("P"), mr("ij"))]),
    ],
    eq_num="(3)",
)
add_display_equation(
    doc,
    [
        msub(mr("r"), mr("ik")), mr(" ← "), msub(mr("r"), mr("ik")), mr(" + "), msub(mr("Δ"), mr("ij")),
        mr(";     "),
        msub(mr("b"), mr("j")), mr(" ← "), mtxt("clip"), mdelim([msub(mr("b"), mr("j")), mr(" − "), msub(mr("K"), mr("q")), mr(" · w"), mdelim([msub(mr("t"), mr("ij"))]), mdelim([msub(mr("S"), mr("ij")), mr(" − "), msub(mr("P"), mr("ij"))]), mr(", 600, 2400")]),
    ],
    eq_num="(4)",
)
body_para(
    "Trong công thức (4), vế cập nhật độ khó câu hỏi với bước tham khảo [[M:Kq6]] chỉ dành cho pha hiệu chuẩn "
    "ngân hàng trực tuyến dài hạn trên nhiều học viên. Trong toàn bộ thí nghiệm đánh giá năng lực đơn phiên "
    "E1-E6, kể cả kịch bản độ khó khởi tạo nhiễu ở E6, độ khó ngân hàng câu hỏi được giữ cố định giống nhau "
    "giữa mọi mô hình để cô lập chính xác năng lực ước lượng người học. Cơ sở toán học để loại bỏ cơ chế K bất "
    "đối xứng nằm ở tính chất kỳ vọng cập nhật: nếu P đã hiệu chuẩn, [[M:S_bern]] và K chỉ phụ thuộc thông tin "
    "trước đáp án thì kỳ vọng cập nhật bằng 0; ngược lại, nếu hệ số khi trả lời đúng và sai khác nhau thì kỳ "
    "vọng biến thiên tuân theo công thức (5):"
)
add_display_equation(
    doc,
    [
        mtxt("E"), mdelim([mr("Δ ∣ P")], "[", "]"), mr(" = P"), mdelim([mr("1 − P")]), mdelim([msub(mr("K"), mr("1")), mr(" − "), msub(mr("K"), mr("0"))]),
    ],
    eq_num="(5)",
)
body_para(
    "Minh họa tại ví dụ câu hỏi độ khó 1500 với người học ở mốc 1250 có [[M:P0394]], cơ chế bất đối xứng của "
    "phiên bản V3 tạo [[M:K1_K0]] ở 15 giây, dẫn tới kỳ vọng tăng dương có điều kiện xấp xỉ +19,34 điểm Elo "
    "ngay cả khi ước lượng đúng. Tuy vậy, cần lưu ý rằng trong mô hình sinh dữ liệu, thời gian phản xạ vẫn có "
    "thể phụ thuộc đáp án S nên [[M:EwSP]] không nhất thiết bằng 0 một cách vô điều kiện; vì vậy nghiên cứu "
    "không tuyên bố TAME-Lite không chệch tuyệt đối mà kiểm tra độ chệch theo từng nhóm năng lực."
)
body_para(
    "Để kiểm định giả thuyết H3, cơ chế lan tỏa giữa bốn thành phần được khảo sát theo ba mức: L0 độc lập "
    "không lan tỏa; L1 lan tỏa cố định có chặn hướng giống V3 với [[M:lam_set]]; và L2 lan tỏa theo tương "
    "quan thực nghiệm [[M:L2_eq]] có chặn bước cập nhật, trong đó hệ số tương quan được ước lượng hoàn toàn "
    "trên tập hiệu chuẩn tách biệt chứ không dùng tương quan tiềm ẩn của tập kiểm tra. Đối với quy tắc dừng "
    "sớm (RQ4), thay vì chỉ kiểm tra phương sai điểm trung bình vốn dễ dừng non khi một thành phần chưa đủ "
    "quan sát, điều kiện dừng sớm có bao phủ yêu cầu mỗi thành phần đạt tối thiểu [[M:nk2]] lượt hợp lệ "
    "[[M:t_ge_tau]], tổng số lượt hợp lệ không dưới 8 và độ dao động lớn nhất trên cả bốn thành phần trong cửa sổ "
    "[[M:W3]] lượt hợp lệ gần nhất thỏa công thức (6):"
)
add_display_equation(
    doc,
    [
        msub(mr("d"), mr("k")), mr(" = "), mtxt("max"), mdelim([msub(mr("r"), mr("k")), mtxt(" trong "), mr("W")]),
        mr(" − "), mtxt("min"), mdelim([msub(mr("r"), mr("k")), mtxt(" trong "), mr("W")]),
        mr(";     "),
        msub(mtxt("max"), mr("k")), mr(" "), msub(mr("d"), mr("k")), mr(" ≤ δ"),
    ],
    eq_num="(6)",
)
body_para(
    "Nếu hết 15 câu mà vẫn tồn tại thành phần chưa đủ 2 lượt hợp lệ do tỷ lệ đoán nhanh cao, hệ thống không "
    "dừng sớm và phát cờ cảnh báo ước lượng chưa đủ bằng chứng. Toàn bộ quy trình xử lý từng lượt câu hỏi "
    "của TAME-Lite được tóm lược tại Hình 1 (khởi tạo vector năng lực tại 1250, lấy mẫu phân tầng 15 câu "
    "không lặp xáo trộn theo hạt giống, lặp qua từng câu tính công thức (1)-(3), áp dụng tùy chọn L0/L1/L2, "
    "kiểm tra điều kiện dừng (6) từ lượt hợp lệ thứ 8 khi đủ bao phủ và xuất vector cùng cờ cảnh báo)."
)
add_mau_figure(
    "fig1_tame_lite_pipeline.png",
    "Hình 1.",
    "Sơ đồ quy trình cập nhật đối xứng, giảm trọng số đoán nhanh, lan tỏa tùy chọn và dừng sớm có bao phủ của TAME-Lite",
    width_cm=14.3,
)

h2("2.3. Thiết kế mô phỏng ba giai đoạn chống rò rỉ dữ liệu và chỉ số đánh giá")
body_para(
    "Ngân hàng câu hỏi mô phỏng gồm 100 câu trắc nghiệm bốn lựa chọn chia đều 25 câu cho mỗi thành phần và 20 "
    "câu cho mỗi bậc nội bộ A1-C1, độ khó Elo khởi tạo trải từ 900 đến 1870 với trung bình 1395,7. Quy trình "
    "thực nghiệm tách chặt ba giai đoạn theo hạt giống ngẫu nhiên rời nhau hoàn toàn: giai đoạn 1 tái hiện mốc "
    "V3; giai đoạn 2 hiệu chuẩn lưới trên 20 hạt giống độc lập (20001-20020, mỗi hạt giống 500 học viên) và "
    "khóa toàn bộ siêu tham số vào tệp cấu hình cố định trước khi chạy kiểm tra; giai đoạn 3 chạy kiểm tra "
    "cuối trên 200 hạt giống độc lập (30001-30200, mỗi hạt giống 1.000 học viên) cho thí nghiệm chính E1 và "
    "50 hạt giống độc lập (30001-30050) cho các thí nghiệm mở rộng E2-E6. Mọi cặp học viên - câu hỏi dùng "
    "chung hàm sinh kết quả tiềm năng định danh theo bộ ba hạt giống, học viên và câu hỏi nhằm bảo đảm CAT "
    "và phân tầng chia sẻ cùng phân phối phản hồi mà không bị nhiễu thứ tự sinh ngẫu nhiên."
)
body_para(
    "Trong bộ sinh chuẩn V3, nền năng lực lấy từ phân phối chuẩn cắt cụt trung bình 1280, độ lệch chuẩn 265 "
    "trên [760; 1780], mỗi thành phần lệch chuẩn 95 và kẹp trong [700; 1790], tạo tương quan ngầm rất cao giữa "
    "bốn thành phần (xấp xỉ 0,89 trước khi kẹp biên); xác suất đúng theo IRT 3PL "
    "với [[M:c025]] và độ phân biệt thang Elo bằng [[M:ln10_400]]. Thời gian phản xạ sinh theo mô hình "
    "log-normal phân cấp của van der Linden [6] với tốc độ cá nhân độ lệch chuẩn [[M:sigma_tau]] ở điều kiện "
    "Informative, Shuffled/Null, RG 20% và [[M:sigma_tau_w]] ở Weak, độ dốc cường độ thời gian theo độ khó "
    "lần lượt 0,18 và 0,08, chặn dưới 0,5 giây. Các lượt đoán nhanh sinh độc lập theo phân phối Bernoulli với "
    "xác suất đúng 0,25 và thời gian riêng. Bốn nhóm thí nghiệm trọng tâm P0 gồm: (E1) bốn điều kiện thời "
    "gian chuẩn trên 200 hạt giống; (E2) sáu mức tỷ lệ đoán nhanh [[M:pi_grid]] qua ba mức chồng lấn RT gồm "
    "thấp (trung vị 2,59 s; độ lệch chuẩn log 0,35), trung bình (5,0 s; 0,55) và cao (8,0 s; 0,70); (E3) ba "
    "mức tương quan [[M:rho_grid]] sinh qua phân rã Cholesky và nhóm hồ sơ lệch kỹ năng mạnh (±220 điểm giữa "
    "hai cặp thành phần) nhằm kiểm định tính nhạy của lan tỏa ngoài phân phối tương quan cao của V3; và (E4) "
    "đường biên độ dài 8/10/12/15 câu cùng dừng sớm có bao phủ. Hai thí nghiệm bổ trợ P1 gồm (E5) độ nhạy tham "
    "số và thiếu RT 10-30%, và (E6) ba kiểm định áp lực gồm độ khó ban đầu nhiễu chuẩn 120 Elo, nhóm giỏi làm "
    "nhanh hơn và độ phân biệt biến thiên theo phân phối log-normal."
)
body_para(
    "Các mô hình đối chứng cố định 15 câu trong E1 bao gồm: B1 là Classic Elo 1D; B2 là Multi-Elo có [[M:c025]] "
    "không dùng RT, K đối xứng, không lan tỏa; B3 là Multi-Elo lọc cứng [[M:w0]] khi [[M:t_lt_tau]]; B5 là IRT 3PL EAP "
    "tiên nghiệm [[M:prior_eap]] không xử lý đoán nhanh ở hai chế độ Stratified và CAT; B6 là IRT 3PL có giảm "
    "trọng số đoán nhanh dùng chung đúng ngưỡng [[M:tau]] để so sánh công bằng cùng thông tin thời gian; B7 là mốc gốc "
    "TAME-full V3 cùng biến thể tắt K bất đối xứng để kiểm định cắt bỏ H2; đề xuất P1 là TAME-Lite L0 cố định 15 câu; "
    "P2 trong E1 là TAME-Lite kết hợp lan tỏa L1 cố định 15 câu, còn các biến thể dừng sớm có bao phủ được đánh giá "
    "riêng ở E4; O là Oracle biết nhãn đoán nhanh thật làm trần tham chiếu. Kết quả hiệu chuẩn độc lập trên bộ sinh "
    "V3 khóa cấu hình như sau: B1 chọn [[M:K45]]; B2 chọn [[M:K220]]; P1 chọn [[M:p1_locked]]; B6 chọn trọng số "
    "log-likelihood 0,1 ở cùng ngưỡng [[M:tau5]]; và P2 chọn [[M:p2_locked]] do tương quan ngầm cao của V3. "
    "Các chỉ số sai số liên tục trên mỗi hạt giống N học viên được định nghĩa nhất quán tại công thức (7) và (8), "
    "còn suy luận thống kê dùng cặp đôi theo hạt giống với khoảng tin cậy 95% phân phối t và hiệu chỉnh "
    "Holm-Bonferroni cho các phép so sánh khẳng định định trước:"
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
h2("3.1. Kết quả chính trên bốn điều kiện thời gian và so sánh thống kê cặp đôi (E1)")
body_para(
    "Bảng 1 tổng hợp hiệu năng của các mô hình chính trên 200 hạt giống kiểm tra độc lập tại hai điều kiện "
    "trọng tâm Informative và Rapid-guessing 20% (đồng nhất 15 câu cho các mô hình cố định; mốc B7 V3 giữ "
    "nguyên quy tắc dừng sớm gốc để đối chiếu), trong khi Bảng 2 trình bày các phép so sánh cặp đôi định "
    "trước kèm khoảng tin cậy 95% và giá trị p hiệu chỉnh Holm-Bonferroni trên đủ bốn điều kiện thời gian."
)

E1_SHOW = [
    ("B1_Classic1D", "B1: Classic Elo 1D (K = 45)"),
    ("B2_MultiEloNoRT", "B2: Multi-Elo c = 0,25, không RT"),
    ("B3_MultiEloHardRG", "B3: Multi-Elo lọc cứng (α = 0)"),
    ("B5_IrtStrat", "B5: IRT 3PL-Stratified (không RG)"),
    ("B5_IrtCAT", "B5: IRT 3PL-CAT (không RG)"),
    ("B6_IrtRgStrat", "B6: IRT 3PL-Stratified + lọc RG"),
    ("B6_IrtRgCAT", "B6: IRT 3PL-CAT + lọc RG"),
    ("B7_TameFullV3", "B7: TAME-full V3 (mốc gốc)"),
    ("P1_TameLite", "P1: TAME-Lite cơ sở (L0, 15 câu)"),
    ("P2_Lite_L1", "P2: TAME-Lite + lan tỏa L1 (15 câu)"),
    ("O_OracleRG", "O: Oracle biết nhãn RG thật"),
]

t1_rows = []
for ckey, ctitle in [
    ("informative", "Điều kiện 1: Informative RT (0% đoán nhanh; lớp đa số B1: 30,59% đúng, 77,62% trong ±1 bậc)"),
    ("rapid_guessing", f"Điều kiện 4: Rapid-guessing 20% (trung vị RG 2,59 s; Precision = {fv(M_RG['P1_TameLite']['rgPrecision']['mean'])}%, Recall = {fv(M_RG['P1_TameLite']['rgRecall']['mean'])}%, FPR = {fv(M_RG['P1_TameLite']['rgFpr']['mean'])}%)"),
]:
    t1_rows.append([ctitle])
    cm = E1[ckey]["models"]
    for mk, mlbl in E1_SHOW:
        s = cm[mk]
        t1_rows.append([
            mlbl,
            f"{fv(s['rmseAvg']['mean'])} ± {fv(s['rmseAvg']['sd'])}",
            fv(s["rmse4Skills"]["mean"]),
            fvs(s["biasAvg"]["mean"], 1),
            fv(s["exactAccPct"]["mean"], 1),
            fv(s["within1Pct"]["mean"], 1),
            fv(s["macroF1"]["mean"], 3),
            fv(s["weightedKappa"]["mean"], 3),
            fv(s["avgQuestions"]["mean"]),
        ])

add_mau_table(
    "Bảng 1.",
    "Kết quả thực nghiệm chính E1 trên 200 hạt giống độc lập (N = 1.000 học viên ảo mỗi lần lặp)",
    ["Mô hình", "RMSE_avg ± SD", "RMSE_4Skills", "Bias", "Đúng (%)", "±1 bậc (%)", "Macro-F1", "w-Kappa", "Số câu"],
    t1_rows,
    col_widths=[4.4, 2.0, 1.45, 1.1, 1.1, 1.2, 1.15, 1.1, 1.0],
    center_cols=[1, 2, 3, 4, 5, 6, 7, 8],
    font_size=7.9,
    keep_together=False,
)

# Table 2: Paired contrasts
t2_spec = [
    ("rapid_guessing", "RG 20%", "P1 - B2_NoRT", "P1 − B2 (không RT)"),
    ("rapid_guessing", "RG 20%", "P1 - B3_HardRG", "P1 − B3 (lọc cứng)"),
    ("rapid_guessing", "RG 20%", "P1 - B6_IrtRgStrat", "P1 − B6 (IRT-Strat + RG)"),
    ("rapid_guessing", "RG 20%", "P1 - B7_TameFullV3", "P1 − B7 (TAME-full V3)"),
    ("rapid_guessing", "RG 20%", "P2_L1 - B2_NoRT", "P2(L1) − B2 (không RT)"),
    ("rapid_guessing", "RG 20%", "P2_L1 - B7_TameFullV3", "P2(L1) − B7 (V3)"),
    ("informative", "Informative", "P1 - B2_NoRT", "P1 − B2 (không RT)"),
    ("informative", "Informative", "P2_L1 - B7_TameFullV3", "P2(L1) − B7 (V3)"),
    ("weak", "Weak", "P1 - B2_NoRT", "P1 − B2 (không RT)"),
    ("shuffled_null", "Shuffled/Null", "P1 - B2_NoRT", "P1 − B2 (không RT)"),
]
t2_rows = []
for ckey, clbl, pkey, plbl in t2_spec:
    pr = E1[ckey]["paired"][pkey]
    r = pr["dRmseAvg"]
    ph = "< 0,001" if r.get("pValueHolm", "exploratory") != "exploratory" and float(r["pValueHolm"]) < 0.001 else "thăm dò"
    t2_rows.append([
        clbl,
        plbl,
        f"{fvs(r['mean'])} ({fvs(r['relPct'], 2)}%)",
        f"[{fvs(r['ci95Low'])}; {fvs(r['ci95High'])}]",
        fvs(pr["dRmse4Skills"]["mean"]),
        ph,
    ])

add_mau_table(
    "Bảng 2.",
    "So sánh cặp đôi theo hạt giống (A − B; giá trị âm có lợi cho A) kèm khoảng tin cậy 95% trên 200 hạt giống",
    ["Điều kiện", "Phép so sánh A − B", "ΔRMSE_avg (%)", "CI 95% (ΔRMSE_avg)", "ΔRMSE_4Skills", "p_Holm"],
    t2_rows,
    col_widths=[2.1, 3.6, 2.7, 2.8, 1.9, 1.4],
    center_cols=[2, 3, 4, 5],
    font_size=8.3,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    f"Bảng 1 và Bảng 2 trả lời trực diện RQ1 và RQ2 với bốn phát hiện nhất quán. Thứ nhất, tại kịch bản nhiễm "
    f"20% đoán nhanh, P1 đạt RMSE_avg {fv(M_RG['P1_TameLite']['rmseAvg']['mean'])}, giảm "
    f"{fv(abs(P_RG['P1 - B2_NoRT']['dRmseAvg']['mean']))} điểm Elo (tương đương 7,22%, [[M:p_holm_lt]]) so với "
    f"đối chứng mạnh cùng hệ số K đối xứng B2 ({fv(M_RG['B2_MultiEloNoRT']['rmseAvg']['mean'])}), giảm "
    f"{fv(abs(P_RG['P1 - B7_TameFullV3']['dRmseAvg']['mean']))} điểm so với mốc gốc V3 và chỉ kém trần Oracle "
    f"O ({fv(M_RG['O_OracleRG']['rmseAvg']['mean'])}) đúng {fv(P_RG['P1 - O_OracleRG']['dRmseAvg']['mean'])} "
    f"điểm. Riêng trên chỉ số từng thành phần RMSE_4Skills, P1 kém hơn mốc gốc V3 {fvs(P_RG['P1 - B7_TameFullV3']['dRmse4Skills']['mean'])} "
    f"điểm do P1 tắt hoàn toàn lan tỏa trong khi V3 bật lan tỏa trên bộ sinh có tương quan ngầm rất cao; khi "
    f"so sánh cùng có lan tỏa, P2 vượt V3 trên cả hai thước đo với RMSE_avg {fv(M_RG['P2_Lite_L1']['rmseAvg']['mean'])} "
    f"ở RG 20% (giảm {fv(abs(P_RG['P2_L1 - B7_TameFullV3']['dRmseAvg']['mean']))} điểm RMSE_avg và "
    f"{fv(abs(P_RG['P2_L1 - B7_TameFullV3']['dRmse4Skills']['mean']))} điểm RMSE_4Skills) và "
    f"{fv(M_INF['P2_Lite_L1']['rmseAvg']['mean'])} ở Informative, đồng thời nâng Macro-F1 từ "
    f"{fv(M_INF['B7_TameFullV3']['macroF1']['mean'], 3)} lên {fv(M_INF['P2_Lite_L1']['macroF1']['mean'], 3)}."
)
body_para(
    f"Thứ hai, việc bỏ khuếch đại 1,5 và K bất đối xứng giải quyết triệt để điểm yếu của V3 ở các điều kiện "
    f"không có đoán nhanh: chênh lệch P1 − B2 chỉ còn {fvs(P_INF['P1 - B2_NoRT']['dRmseAvg']['mean'])} điểm ở "
    f"Informative, {fvs(E1['weak']['paired']['P1 - B2_NoRT']['dRmseAvg']['mean'])} điểm ở Weak và "
    f"{fvs(P_NULL['P1 - B2_NoRT']['dRmseAvg']['mean'])} điểm ở Shuffled/Null (tỷ lệ gắn cờ nhầm FPR dưới 0,38%), "
    f"khẳng định không tồn tại lợi thế ảo. Kiểm định cắt bỏ trực tiếp trên mốc V3 cũng xác nhận H2: khi tắt "
    f"riêng K bất đối xứng, độ chệch dương của V3 giảm mạnh từ {fvs(M_INF['B7_TameFullV3']['biasAvg']['mean'], 1)} "
    f"xuống {fvs(M_INF['B7_TameNoAsymK']['biasAvg']['mean'], 1)} ở Informative (RMSE_avg giảm từ "
    f"{fv(M_INF['B7_TameFullV3']['rmseAvg']['mean'])} xuống {fv(M_INF['B7_TameNoAsymK']['rmseAvg']['mean'])}) "
    f"và từ {fvs(M_RG['B7_TameFullV3']['biasAvg']['mean'], 1)} xuống {fvs(M_RG['B7_TameNoAsymK']['biasAvg']['mean'], 1)} "
    f"ở RG 20%. Tuy nhiên, P1 vẫn còn độ chệch âm nhẹ {fvs(M_INF['P1_TameLite']['biasAvg']['mean'], 1)} điểm ở "
    f"Informative và {fvs(M_RG['P1_TameLite']['biasAvg']['mean'], 1)} điểm ở RG 20% do hiệu ứng co về mốc "
    f"khởi tạo 1250 thấp hơn trung bình quần thể 1280 và do 3% lượt đoán nhanh lọt ngưỡng kéo điểm về đáy đoán mò."
)
body_para(
    f"Thứ ba, đối chứng cùng thông tin thời gian bộc lộ rõ giới hạn của Elo trước IRT: khi IRT 3PL cũng được "
    f"gắn đúng quy tắc lọc ngưỡng [[M:tau5]], B6-Stratified giảm mạnh RMSE_avg từ {fv(M_RG['B5_IrtStrat']['rmseAvg']['mean'])} (B5 không lọc) xuống "
    f"{fv(M_RG['B6_IrtRgStrat']['rmseAvg']['mean'])} và B6-CAT xuống {fv(M_RG['B6_IrtRgCAT']['rmseAvg']['mean'])}, "
    f"vượt P1 tới {fv(P_RG['P1 - B6_IrtRgStrat']['dRmseAvg']['mean'])} điểm ở điều kiện chồng lấn thấp nhờ biết "
    f"trước chính xác độ khó câu hỏi và cập nhật hậu nghiệm Bayes toàn cục. Thứ tư, ở điều kiện chồng lấn thấp, "
    f"lọc cứng B3 ({fv(M_RG['B3_MultiEloHardRG']['rmseAvg']['mean'])}) nhỉnh hơn nhẹ so với giảm trọng số mềm "
    f"P1 ({fvs(P_RG['P1 - B3_HardRG']['dRmseAvg']['mean'])} điểm), song khác biệt dưới 0,6 Elo và P1 bảo toàn "
    f"thông tin tốt hơn nhẹ khi không có đoán nhanh."
)

h2("3.2. Độ vững theo tỷ lệ đoán nhanh và mức chồng lấn thời gian phản xạ (E2)")
body_para(
    "Để kiểm tra độ vững vượt ra ngoài kịch bản chuẩn 20% có phân tách RT rõ, Hình 2 và Bảng 3 trình bày kết "
    "quả thí nghiệm E2 khi biến thiên tỷ lệ đoán nhanh từ 0% đến 40% trên ba mức chồng lấn phân bố thời gian "
    "phản xạ (50 hạt giống độc lập)."
)
add_mau_figure(
    "fig2_rg_robustness.png",
    "Hình 2.",
    "Diễn biến RMSE_avg (kèm dải CI 95% của P1) theo tỷ lệ đoán nhanh π trên ba mức chồng lấn RT (50 hạt giống)",
    width_cm=14.4,
)

# Compact Table 3 from E2_robustness
t3_rows = []
for ov, ov_lbl in [("low", "Thấp (2,59 s)"), ("medium", "Trung bình (5,0 s)"), ("high", "Cao (8,0 s)")]:
    for pi_pct in (0, 10, 20, 40):
        r = [x for x in E2 if x["overlap"] == ov and x["rgRatePct"] == pi_pct][0]
        t3_rows.append([
            ov_lbl,
            f"{pi_pct}%",
            fv(r["P1"]["mean"], 1),
            fv(r["P2_L1"]["mean"], 1),
            f"{fv(r['B2']['mean'], 1)} / {fv(r['B3']['mean'], 1)}",
            f"{fv(r['B6_Strat']['mean'], 1)} / {fv(r['B6_CAT']['mean'], 1)}",
            "N/A" if r["rgPrecision"] is None else fv(r["rgPrecision"], 1),
            "N/A" if r["rgRecall"] is None else fv(r["rgRecall"], 1),
        ])

add_mau_table(
    "Bảng 3.",
    "Độ vững RMSE_avg và chất lượng phát hiện đoán nhanh tại các mức tỷ lệ π và chồng lấn RT tiêu biểu (50 hạt giống)",
    ["Chồng lấn RT", "π RG", "P1 (L0)", "P2 (L1)", "B2 / B3", "B6-Strat / CAT", "Prec (%)", "Rec (%)"],
    t3_rows,
    col_widths=[2.45, 1.0, 1.5, 1.5, 2.35, 2.5, 1.6, 1.6],
    center_cols=[1, 2, 3, 4, 5, 6, 7],
    font_size=8.2,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    "Hình 2 và Bảng 3 phát lộ một điểm giao cắt quan trọng giữa Elo đối xứng và IRT 3PL. Ở mức chồng lấn thấp "
    "với Recall phát hiện đạt 97,0% và Precision đạt 96,9-99,8%, cả P1 và B6 đều tăng tuyến tính rất nhẹ khi [[M:pi]] "
    "tăng lên 40%, trong đó P1 đạt 187,2, vượt B2 không RT ở mức 218,3 tới 31,1 điểm nhưng vẫn sau B6-Strat ở mức 171,8. "
    "Tuy nhiên, khi phân bố đoán nhanh chồng lấn mạnh với thời gian làm bài thật khiến Recall giảm xuống 50,0% ở "
    "mức trung bình và 25,0% ở mức cao, các lượt đoán nhanh lọt ngưỡng làm suy sụp mạnh ước lượng hậu nghiệm "
    "EAP của B6: tại chồng lấn cao và 40% đoán nhanh, RMSE_avg của B6-Strat và B6-CAT vọt lên 249,2 và 247,3, "
    "trong khi bước cập nhật có trần của TAME-Lite P1 giữ được mức 209,0, vượt cả B6-Strat lẫn B6-CAT khoảng "
    "38-40 điểm Elo. Kết quả này cho thấy ưu thế của Elo có trần không phải phổ quát mà mang tính có điều "
    "kiện, nổi bật khi hệ thống phải đối mặt đồng thời với tỷ lệ đoán nhanh cao và ngưỡng RT bỏ sót lớn."
)

h2("3.3. Tác động lan tỏa theo cấu trúc tương quan và hồ sơ lệch kỹ năng (E3)")
body_para(
    "Bảng 4 và Hình 3b trình bày kết quả thí nghiệm E3 khảo sát năm cấu hình lan tỏa L0, L1 với [[M:lam_3]] "
    "và L2 dùng ma trận tương quan thực nghiệm ước lượng trên tập hiệu chuẩn riêng qua bốn cấu trúc năng "
    "lực ở kịch bản nhiễm 20% đoán nhanh."
)

t4_rows = []
prof_labels = [
    ("rho_00", "Độc lập (ρ = 0,0)"),
    ("rho_03", "Tương quan vừa (ρ = 0,3)"),
    ("rho_07", "Tương quan cao (ρ = 0,7)"),
    ("spiky", "Hồ sơ lệch (Spiky)"),
]
var_labels = [
    ("L0_none", "L0 (λ = 0)"),
    ("L1_010", "L1 (λ = 0,10)"),
    ("L1_025", "L1 (λ = 0,25)"),
    ("L1_050", "L1 (λ = 0,50)"),
    ("L2_calib", "L2 (ρ̂ hiệu chuẩn)"),
]
for pk, plbl in prof_labels:
    sub = [x for x in E3 if x["condition"] == "rapid_guessing" and x["profile"] == pk]
    rho_real = sub[0]["realizedRho"]
    t4_rows.append([f"{plbl}: tương quan thực sau kẹp ρ = {fv(rho_real, 3)}"])
    for vk, vlbl in var_labels:
        r = [x for x in sub if x["variant"] == vk][0]
        d = r["dRmse4VsL0"]
        d_str = "Mốc chuẩn" if vk == "L0_none" else f"{fvs(d['mean'])} [{fvs(d['ci95Low'])}; {fvs(d['ci95High'])}]"
        t4_rows.append([
            vlbl,
            fv(r["rmseAvg"]["mean"]),
            fv(r["rmse4Skills"]["mean"]),
            fvs(r["biasAvg"]["mean"], 1),
            d_str,
        ])

add_mau_table(
    "Bảng 4.",
    "Hiệu ứng lan tỏa L0, L1 và L2 trên bốn cấu trúc tương quan ở điều kiện Rapid-guessing 20% (50 hạt giống)",
    ["Cấu hình lan tỏa", "RMSE_avg", "RMSE_4Skills", "Bias", "ΔRMSE_4Skills vs L0 [CI 95%]"],
    t4_rows,
    col_widths=[3.4, 2.2, 2.4, 1.8, 4.7],
    center_cols=[1, 2, 3, 4],
    font_size=8.1,
    keep_together=True,
    bold_prefixes=("L2",),
)

body_para(
    "Kết quả Bảng 4 xác nhận chặt chẽ giả thuyết H3: hiệu quả lan tỏa phụ thuộc trực tiếp vào cấu trúc tương "
    "quan của người học. Khi bốn thành phần độc lập tại [[M:rho0]], lan tỏa cố định [[M:lam025]] làm tăng RMSE_4Skills "
    "thêm +4,76 điểm và [[M:lam050]] làm tăng vọt +22,72 điểm, thậm chí +26,96 điểm ở Informative. Với nhóm hồ sơ "
    "lệch kỹ năng mạnh Spiky có tương quan thực 0,204, mức [[M:lam050]] tiếp tục gây hại nghiêm trọng tới +13,45 điểm ở RG 20% "
    "và +18,07 điểm ở Informative. Ngược lại, ở cấu trúc tương quan cao tại [[M:rho0696]], L1 với [[M:lam025]] giảm "
    "mạnh sai số từng thành phần tới −21,67 điểm. Đáng chú ý, cấu hình L2 ước lượng ma trận tương quan thuần "
    "túy trên tập hiệu chuẩn không hề gây hại ở [[M:rho0]] với mức chênh +0,001 điểm, đồng thời vẫn giữ mức giảm sai số "
    "ổn định ở [[M:rho03]] là −3,44 điểm, hồ sơ lệch là −1,99 điểm và [[M:rho07]] là −17,16 điểm. Do đó, khi chưa biết trước cấu trúc "
    "tương quan thực tế, nên mặc định L0 hoặc chỉ kích hoạt L2 khi có dữ liệu hiệu chuẩn đủ lớn."
)

h2("3.4. Đánh đổi độ dài bài thi, dừng sớm có bao phủ và phân nhóm nội bộ (E4)")
body_para(
    "Hình 3a và Bảng 5 đánh giá đường biên độ dài 8, 10, 12, 15 câu cùng quy tắc dừng sớm có ràng buộc bao "
    "phủ cho RQ4, trong khi Bảng 6 và Hình 4 phân tích chi tiết độ nhạy Recall và độ chệch Bias theo từng nhóm "
    "năng lực nội bộ A1-C1 đối chiếu với chiến lược đoán mù lớp đa số B1."
)
add_mau_figure(
    "fig3_frontier_and_corr.png",
    "Hình 3.",
    "Đường biên độ dài–sai số kèm tỷ lệ thiếu bao phủ ở RG 20% (a) và hiệu ứng lan tỏa theo cấu trúc tương quan (b)",
    width_cm=14.4,
)

# Table 5: E4 stopping & fixed budget
e4_rg_f = {x["config"]: x for x in E4["rapid_guessing"]["fixed"]}
e4_rg_es = {x["config"]: x for x in E4["rapid_guessing"]["earlyStop"]}
t5_rows = []
for cfg_key, lbl, src in [
    ("P1_fixed_8", "P1 cố định 8 câu", e4_rg_f),
    ("P1_fixed_10", "P1 cố định 10 câu", e4_rg_f),
    ("P1_fixed_12", "P1 cố định 12 câu", e4_rg_f),
    ("P1_fixed_15", "P1 cố định 15 câu", e4_rg_f),
    ("P2_L1_fixed_15", "P2 (L1) cố định 15 câu", e4_rg_f),
    ("P1_ES_d10", "P1 dừng sớm có bao phủ (δ = 10)", e4_rg_es),
    ("P2_L1_ES_d40", "P2 (L1) dừng sớm có bao phủ (δ = 40)", e4_rg_es),
    ("B2_fixed_15", "B2 không RT cố định 15 câu", e4_rg_f),
    ("B6_Strat_fixed_15", "B6 IRT-Strat + RG cố định 15 câu", e4_rg_f),
]:
    r = src[cfg_key]
    es_pct = "Không áp dụng" if "fixed" in cfg_key else f"{fv(r['earlyStopPct'], 2)}%"
    cov_pct = "Không áp dụng" if cfg_key in ("B2_fixed_15", "B6_Strat_fixed_15") else f"{fv(r['insuffCovPct'], 1)}%"
    t5_rows.append([
        lbl,
        f"{fv(r['avgQ'])} ± {fv(r['sdQ'])}",
        fv(r["rmseAvg"]),
        fv(r["macroF1"], 3),
        cov_pct,
        es_pct,
    ])

add_mau_table(
    "Bảng 5.",
    "Đánh đổi số câu hỏi, độ chính xác và tỷ lệ thiếu bao phủ từng thành phần ở điều kiện Rapid-guessing 20% (50 hạt giống)",
    ["Cấu hình", "Câu TB ± SD", "RMSE_avg", "Macro-F1", "Thiếu bao phủ", "Dừng sớm"],
    t5_rows,
    col_widths=[4.35, 2.15, 1.8, 1.7, 2.25, 2.25],
    center_cols=[1, 2, 3, 4, 5],
    font_size=8.2,
    keep_together=True,
)

# Table 6: Per-band Recall & Bias (Informative, 200 seeds)
t6_rows = []
cm_v3_inf = M_INF["B7_TameFullV3"]["confusionMatrixTotal"]
band_counts = [sum(r) for r in cm_v3_inf]
for b_idx, b_name in enumerate(["A1", "A2", "B1", "B2", "C1"]):
    t6_rows.append([
        f"{b_name} (N = {fi(band_counts[b_idx])})",
        f"{fv(M_INF['B7_TameFullV3']['recallByBand'][b_idx]['mean'], 1)}%",
        f"{fv(M_INF['P1_TameLite']['recallByBand'][b_idx]['mean'], 1)}%",
        f"{fv(M_INF['P2_Lite_L1']['recallByBand'][b_idx]['mean'], 1)}%",
        f"{fv(M_INF['B6_IrtRgStrat']['recallByBand'][b_idx]['mean'], 1)}%",
        fvs(M_INF["P1_TameLite"]["biasByBand"][b_idx]["mean"], 1),
        fvs(M_INF["P2_Lite_L1"]["biasByBand"][b_idx]["mean"], 1),
    ])

add_mau_table(
    "Bảng 6.",
    "Độ nhạy phân nhóm nội bộ Recall và độ chệch Bias theo từng bậc A1-C1 ở điều kiện Informative (200.000 học viên ảo)",
    ["Bậc nội bộ", "Rec B7 (V3)", "Rec P1", "Rec P2(L1)", "Rec B6-IRT", "Bias P1", "Bias P2(L1)"],
    t6_rows,
    col_widths=[3.1, 1.9, 1.8, 2.0, 1.9, 1.9, 1.9],
    center_cols=[1, 2, 3, 4, 5, 6],
    font_size=8.3,
    keep_together=True,
    bold_prefixes=(),
)

add_mau_figure(
    "fig4_confusion_heatmap.png",
    "Hình 4.",
    "Ma trận nhầm lẫn chuẩn hóa theo hàng của B7 TAME-full V3 (a) và P2 TAME-Lite + L1 (b) trên 200.000 học viên ảo ở điều kiện Informative",
    width_cm=14.3,
)

body_para(
    "Bảng 5 đưa ra câu trả lời trung thực và quan trọng cho RQ4: khi áp đặt chặt điều kiện bao phủ tối thiểu "
    "2 lượt hợp lệ trên cả bốn thành phần và ổn định trên từng thành phần, quy tắc dừng sớm chỉ kích hoạt "
    "0,14% ở [[M:d10]] và 9,43% ở [[M:d40]], tiết kiệm dưới 0,2 câu. Nghiêm trọng hơn, ở đề 15 câu nhiễm 20% đoán "
    "nhanh có tới 21,4% học viên và ở đề 12 câu lên tới 59,1% không đủ 2 lượt hợp lệ cho cả bốn thành phần; hai "
    "đối chứng B2 và B6 không tích hợp cơ chế cờ thiếu bao phủ, song riêng B6 dùng cùng ngưỡng lọc 5,0 giây nên "
    "cũng đối mặt cùng tỷ lệ 21,4% học viên thiếu bằng chứng tối thiểu. Vì vậy, "
    "với ngân sách 15 câu bốn thành phần có nhiễu đoán nhanh, không nên kỳ vọng dừng sớm mà cần chạy trọn 15 "
    "câu kèm cơ chế gắn cờ thiếu bao phủ. Về phân nhóm nội bộ tại Bảng 6 và Hình 4, đối chứng luôn đoán lớp đa "
    "số B1 đạt độ chính xác tuyệt đối 30,59% và 77,62% trong phạm vi ±1 bậc; so với V3 có hiện tượng co về "
    "giữa rất nặng với Recall A1 chỉ 1,1% và C1 là 2,5%, P2 cải thiện rõ lên Recall A1 25,7%, C1 13,7% và "
    "Balanced Accuracy 39,4%, song vẫn kém B6-IRT có Recall A1 47,6%, C1 46,3% và còn độ chệch co biên "
    "dương ở A1, âm ở C1 do số câu ngắn trên mỗi thành phần."
)

h2("3.5. Phân tích độ nhạy, xử lý thiếu thời gian phản xạ và kiểm định áp lực (E5–E6)")
body_para(
    "Bảng 7 tổng hợp kết quả độ nhạy tham số, hai chiến lược xử lý thiếu RT ở E5 và ba kiểm định áp lực ở E6 "
    "trên 50 hạt giống độc lập. Trước khi chạy toàn bộ thí nghiệm, bộ 8 kiểm thử đơn vị và chống rò rỉ dữ liệu "
    "gồm biên [[M:tau]], thiếu RT, trần [[M:Kcap]], số thực, cân bằng đối xứng, bao phủ dừng sớm, khớp bảng IRT dưới "
    "[[M:ten_m10]] và tách rời hạt giống đã đạt 8/8."
)

# Compact Table 7 combining E5 highlights + E6 stress tests
e5_map = {(r["param"], r["value"]): r for r in E5}
t7_rows = [
    ["Phần A: Độ nhạy tham số và xử lý thiếu RT (E5, cấu hình P1)"],
    ["Ngưỡng τ = 3,0 / 5,6 / 9,0 s", fv(e5_map[("tauSec", "3")]["infRmseAvg"], 1) + " / " + fv(e5_map[("tauSec", "5.6")]["infRmseAvg"], 1) + " / " + fv(e5_map[("tauSec", "9")]["infRmseAvg"], 1),
     fv(e5_map[("tauSec", "3")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("tauSec", "5.6")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("tauSec", "9")]["rgRmseAvg"], 1),
     "FPR: 0,00% / 0,35% / 3,99%"],
    ["Hệ số phạt α = 0,0 / 0,2 / 1,0", fv(e5_map[("alpha", "0")]["infRmseAvg"], 1) + " / " + fv(e5_map[("alpha", "0.2")]["infRmseAvg"], 1) + " / " + fv(e5_map[("alpha", "1")]["infRmseAvg"], 1),
     fv(e5_map[("alpha", "0")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("alpha", "0.2")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("alpha", "1")]["rgRmseAvg"], 1),
     "Bias RG: −15,7 / −23,7 / −54,9"],
    ["Khởi tạo R_0 = 1100 / 1250 / 1350", fv(e5_map[("R0", "1100")]["infRmseAvg"], 1) + " / " + fv(e5_map[("R0", "1250")]["infRmseAvg"], 1) + " / " + fv(e5_map[("R0", "1350")]["infRmseAvg"], 1),
     fv(e5_map[("R0", "1100")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("R0", "1250")]["rgRmseAvg"], 1) + " / " + fv(e5_map[("R0", "1350")]["rgRmseAvg"], 1),
     "Bias Inf: −100,5 / −11,1 / +46,6"],
    ["Thiếu RT 10%: đặt w = 1 vs loại bỏ", fv(e5_map[("missingRT_weight1", "10%")]["infRmseAvg"], 1) + " vs " + fv(e5_map[("missingRT_drop", "10%")]["infRmseAvg"], 1),
     fv(e5_map[("missingRT_weight1", "10%")]["rgRmseAvg"], 1) + " vs " + fv(e5_map[("missingRT_drop", "10%")]["rgRmseAvg"], 1),
     "Đặt w = 1 tốt hơn 3,8–5,8 Elo"],
    ["Thiếu RT 30%: đặt w = 1 vs loại bỏ", fv(e5_map[("missingRT_weight1", "30%")]["infRmseAvg"], 1) + " vs " + fv(e5_map[("missingRT_drop", "30%")]["infRmseAvg"], 1),
     fv(e5_map[("missingRT_weight1", "30%")]["rgRmseAvg"], 1) + " vs " + fv(e5_map[("missingRT_drop", "30%")]["rgRmseAvg"], 1),
     "Đặt w = 1 tốt hơn 11,9–18,7 Elo"],
    ["Phần B: Kiểm định áp lực E6 ở điều kiện Rapid-guessing 20% (B2 / P1 / P2-L1 / B6-Strat / B7-V3)"],
    ["Độ khó ban đầu nhiễu (±120 Elo)", f"B2: {fv(E6['cold_start_noisy_b120']['B2_MultiEloNoRT']['rmseAvg']['mean'], 1)} | B7: {fv(E6['cold_start_noisy_b120']['B7_TameFullV3']['rmseAvg']['mean'], 1)}",
     f"P1: {fv(E6['cold_start_noisy_b120']['P1_TameLite']['rmseAvg']['mean'], 1)} | P2: {fv(E6['cold_start_noisy_b120']['P2_Lite_L1']['rmseAvg']['mean'], 1)}",
     f"B6-Strat: {fv(E6['cold_start_noisy_b120']['B6_IrtRgStrat']['rmseAvg']['mean'], 1)}"],
    ["Người giỏi làm nhanh (dịch tốc độ)", f"B2: {fv(E6['fast_high_ability']['B2_MultiEloNoRT']['rmseAvg']['mean'], 1)} | B7: {fv(E6['fast_high_ability']['B7_TameFullV3']['rmseAvg']['mean'], 1)}",
     f"P1: {fv(E6['fast_high_ability']['P1_TameLite']['rmseAvg']['mean'], 1)} | P2: {fv(E6['fast_high_ability']['P2_Lite_L1']['rmseAvg']['mean'], 1)}",
     f"FPR tăng lên {fv(E6['fast_high_ability']['P1_TameLite']['rgFpr'], 2)}%"],
    ["Độ phân biệt câu biến thiên (a_j)", f"B2: {fv(E6['varying_disc_035']['B2_MultiEloNoRT']['rmseAvg']['mean'], 1)} | B7: {fv(E6['varying_disc_035']['B7_TameFullV3']['rmseAvg']['mean'], 1)}",
     f"P1: {fv(E6['varying_disc_035']['P1_TameLite']['rmseAvg']['mean'], 1)} | P2: {fv(E6['varying_disc_035']['P2_Lite_L1']['rmseAvg']['mean'], 1)}",
     f"B6-Strat: {fv(E6['varying_disc_035']['B6_IrtRgStrat']['rmseAvg']['mean'], 1)}"],
]

add_mau_table(
    "Bảng 7.",
    "Tổng hợp phân tích độ nhạy tham số, thiếu dữ liệu RT (E5) và ba kịch bản kiểm định áp lực (E6) trên 50 hạt giống",
    ["Hạng mục khảo sát", "Informative / Đối chứng", "Rapid-guessing 20% / P1–P2", "Ghi nhận chính"],
    t7_rows,
    col_widths=[4.4, 3.4, 3.6, 3.1],
    center_cols=[1, 2],
    font_size=8.0,
    keep_together=True,
    bold_prefixes=(),
)

body_para(
    "Bảng 7 củng cố ba hàm ý triển khai rõ ràng. Thứ nhất, chiến lược giữ lượt thiếu RT với [[M:w1]] kèm cờ "
    "đánh dấu vượt xa việc loại bỏ lượt thiếu RT tới 11,9-18,7 điểm Elo ở mức thiếu 30% nhờ không đánh mất "
    "tín hiệu đúng sai thật. Thứ hai, độ nhạy theo mốc khởi tạo xác nhận 1250 cân bằng hơn rõ rệt so với 1100 "
    "(chệch −100,5) hay 1350 (chệch +46,6), còn vùng ngưỡng 4,0-5,6 giây duy trì đáy sai số ổn định. Thứ ba, "
    "ở cả ba kịch bản áp lực E6 (ngân hàng độ khó nhiễu ±120 Elo, nhóm giỏi trả lời nhanh làm FPR tăng từ "
    "0,16% lên 2,23% và độ phân biệt câu biến thiên), TAME-Lite P1 và P2 vẫn duy trì khoảng cách cải thiện "
    "ổn định 10,3-13,6 điểm so với B2 và 4,9-14,4 điểm so với V3, dù nhóm giỏi làm nhanh bộc lộ rủi ro gắn cờ "
    "nhầm cần cải tiến bằng ngưỡng thích nghi theo từng dạng câu hỏi trong tương lai."
)

# ===========================================================================
# 4. KẾT LUẬN VÀ GIỚI HẠN
# ===========================================================================
h1("4. KẾT LUẬN VÀ GIỚI HẠN")
body_para(
    f"Nghiên cứu đã tái thiết kế và kiểm chứng có kiểm soát mô hình TAME-Lite cho bài toán đánh giá độ vững "
    f"của Elo đa chiều trước hành vi đoán nhanh. Trên giao thức mô phỏng ba giai đoạn chống rò rỉ dữ liệu "
    f"(20 hạt giống hiệu chuẩn, 200 hạt giống kiểm tra chính và sáu nhóm thực nghiệm E1-E6), kết quả trả lời "
    f"rõ cả bốn câu hỏi nghiên cứu: (1) giảm trọng số đoán nhanh bằng hàm nhị phân không khuếch đại giúp giảm "
    f"{fv(abs(P_RG['P1 - B2_NoRT']['dRmseAvg']['mean']))} điểm RMSE_avg (7,22%, [[M:p_holm_lt]]) so với Elo "
    f"đa chiều không RT ở mức 20% đoán nhanh và đạt mức sai số ổn định hơn cả IRT 3PL có lọc đoán nhanh khi "
    f"tỷ lệ đoán nhanh lên 30-40% kèm chồng lấn RT cao; (2) cập nhật đối xứng loại bỏ độ chệch dương của K "
    f"bất đối xứng và giữ tổn thất dưới 0,25 Elo ở các điều kiện sạch và kiểm định rỗng; (3) lan tỏa giữa các "
    f"thành phần chỉ có lợi khi tồn tại tương quan dương, gây hại ở dữ liệu độc lập hoặc hồ sơ lệch kỹ năng "
    f"nếu đặt [[M:lam]] cố định quá lớn, trong khi L2 ước lượng trên tập hiệu chuẩn giữ tính an toàn cao hơn; và (4) "
    f"dừng sớm có bao phủ hiếm khi kích hoạt ở đề 15 câu bốn thành phần có đoán nhanh do tỷ lệ thiếu bao phủ "
    f"lên tới 21,4%. Về mặt triển khai di động, ưu thế thực dụng của TAME-Lite nằm ở chi phí cập nhật trực "
    f"tuyến hằng số không cần phân phối tiên nghiệm hay tích phân lưới, kết hợp độ bền vượt trội trong vùng "
    f"nhiễu đoán nhanh cao kèm chồng lấn thời gian lớn."
)
body_para(
    "Nghiên cứu tồn tại bốn giới hạn bắt buộc cần nêu rõ. Thứ nhất, toàn bộ bằng chứng hiện thuộc phạm vi mô "
    "phỏng; các ngưỡng phân nhóm A1-C1 là quy ước nội bộ, chưa được hiệu chuẩn hay xác thực với bậc CEFR thực "
    "tế và chưa phản ánh đầy đủ kỹ năng nói, viết. Thứ hai, ở điều kiện chồng lấn thời gian thấp với độ khó "
    "câu hỏi đã biết trước, IRT 3PL có lọc đoán nhanh vẫn chính xác hơn Elo. Thứ ba, ngưỡng thời gian dùng "
    "chung cho cả bốn thành phần chưa phân biệt độ dài đoạn đọc hay tệp nghe, gây tăng tỷ lệ gắn cờ nhầm ở "
    "người học giỏi làm nhanh. Thứ tư, kiểm thử đơn vị và tái lập mã nguồn chỉ xác nhận tính đúng đắn thực "
    "thi chứ không thay thế bằng chứng đo lường trên người học thật. Hướng nghiên cứu tiếp theo sẽ triển khai "
    "thí điểm trên người học thực tế có bài thi tham chiếu độc lập và ước lượng ngưỡng thời gian theo từng "
    "dạng câu hỏi bằng mô hình hỗn hợp hai trạng thái."
)

# ===========================================================================
# LỜI CẢM ƠN & TÀI LIỆU THAM KHẢO (Verified DOIs per hdaneditv3 Section 16)
# ===========================================================================
h1("LỜI CẢM ƠN", before=10, after=5)
body_para(
    "Nhóm tác giả xin cảm ơn Khoa Công nghệ Thông tin, Trường Đại học Công Thương Thành phố Hồ Chí Minh "
    "đã tạo điều kiện thuận lợi về cơ sở vật chất và môi trường học thuật trong quá trình thiết kế và thực "
    "hiện nghiên cứu."
)

h1("TÀI LIỆU THAM KHẢO", before=10, after=5)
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
]
for pre, vol, suf in REFS:
    p = make_para(None, size=10.5, align=WD_ALIGN_PARAGRAPH.LEFT, before=0, after=1, left_indent=0.99)
    p.paragraph_format.first_line_indent = Cm(-0.74)
    add_run(p, pre, size=10.5)
    if vol:
        add_run(p, vol, size=10.5, bold=True)
        add_run(p, suf, size=10.5)

# ===========================================================================
# ABSTRACT (192 words — strictly 100-250 words) & COMMITMENT BLOCK
# ===========================================================================
h1("ABSTRACT", before=12, after=6)
make_para(
    "ROBUSTNESS OF MULTIDIMENSIONAL ELO TO RAPID GUESSING IN ENGLISH PLACEMENT ASSESSMENT: A SIMULATION STUDY",
    size=11, bold=False, align=WD_ALIGN_PARAGRAPH.CENTER, before=2, after=8
)
p_auth_en = make_para(None, size=11, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=2)
add_run(p_auth_en, "Dinh Thi Tam", size=11)
add_run(p_auth_en, "*", size=11, sup=True)
add_run(p_auth_en, ", Dao Thanh Trong, Le Cuong Quoc, Vo Nguyen Khanh Quynh", size=11)
make_para(
    "Faculty of Information Technology, Ho Chi Minh City University of Industry and Trade",
    size=11, italic=True, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=2
)
p_mail_en = make_para(None, size=11, align=WD_ALIGN_PARAGRAPH.RIGHT, before=2, after=8)
add_run(p_mail_en, "*", size=11, sup=True)
add_run(p_mail_en, "Email: tamdt@huit.edu.vn", size=11)

make_para(
    f"Rapid-guessing behavior in short, low-stakes English placement tests substantially distorts ability "
    f"estimates in both Elo rating systems and three-parameter item response theory (IRT 3PL). This simulation "
    f"study proposes and conditionally evaluates TAME-Lite, a simplified four-component multidimensional Elo "
    f"model covering grammar, vocabulary, listening, and reading with symmetric capped updates, guessing-aware "
    f"expectation ([[M:c025en]]), and binary response-time down-weighting without amplification. Following a "
    f"leakage-free three-stage protocol with 20 calibration seeds and 200 independent test seeds of 1,000 "
    f"virtual learners each, TAME-Lite lowers RMSE_avg to {M_RG['P1_TameLite']['rmseAvg']['mean']:.2f} under "
    f"20% rapid guessing, improving by {abs(P_RG['P1 - B2_NoRT']['dRmseAvg']['mean']):.2f} Elo points "
    f"({abs(P_RG['P1 - B2_NoRT']['dRmseAvg']['relPct']):.2f}%) over symmetric multidimensional Elo without "
    f"response times while keeping clean-condition degradation within {P_INF['P1 - B2_NoRT']['dRmseAvg']['mean']:+.2f} "
    f"points. Under matched response-time information, RG-aware IRT 3PL remains superior at low distribution "
    f"overlap, whereas TAME-Lite proves more resilient under 30-40% rapid guessing with high overlap. "
    f"Additional experiments demonstrate that cross-component spillover helps only under positive correlation, "
    f"coverage-guarded early stopping rarely triggers in 15-item tests under rapid guessing, and internal "
    f"A1-C1 bands require future human validation.",
    size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=4, first_line=0.75
)

p_kw_en = make_para(None, size=11, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=8)
add_run(p_kw_en, "Keywords: ", size=11, italic=True)
add_run(p_kw_en, "multidimensional Elo, rapid guessing, response-time weighting, skill spillover, simulation study.", size=11)

make_para(
    "Tôi xin cam kết bài báo này chưa được đăng và gửi đăng ở bất kỳ tạp chí nào khác.",
    size=11, italic=True, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=6, after=4, keep_with_next=True
)
make_para("Tác giả:", size=11, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, keep_with_next=True)
make_para("\tHọ và tên: Đinh Thị Tâm", size=11, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=2, keep_with_next=True)
make_para("\tSố điện thoại liên hệ: ................................................", size=11, italic=True, align=WD_ALIGN_PARAGRAPH.LEFT, before=2, after=0)

# Clean metadata (zero python-docx traces)
cp = doc.core_properties
cp.author = "Đinh Thị Tâm"
cp.last_modified_by = "Đinh Thị Tâm"
cp.comments = ""
cp.title = "Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng"
cp.keywords = "Elo đa chiều, đoán nhanh, trọng số thời gian phản xạ, lan tỏa năng lực, nghiên cứu mô phỏng"
cp.created = datetime.datetime(2026, 12, 19, 21, 0, 0)
cp.modified = datetime.datetime(2026, 12, 19, 21, 40, 0)

doc.save(TARGET_MAIN)
shutil.copy2(TARGET_MAIN, TARGET_MIRROR)
print("Successfully built VN_V4.docx at:", TARGET_MAIN)
