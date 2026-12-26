import datetime
import os
import shutil
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

TARGET_MAIN = r"D:\KLCN_UngDungHocTiengAnh\BaiBao\Bang_tra_loi_phan_bien_V5.docx"
TARGET_MIRROR = r"D:\KLCN_UngDungHocTiengAnh\BaiBao\research\manuscript\Bang_tra_loi_phan_bien_V5.docx"

doc = docx.Document()
sec = doc.sections[0]
sec.page_width = Cm(21.0)
sec.page_height = Cm(29.7)
sec.top_margin = Cm(2.0)
sec.bottom_margin = Cm(2.0)
sec.left_margin = Cm(2.0)
sec.right_margin = Cm(1.8)

normal = doc.styles["Normal"]
normal.font.name = "Times New Roman"
normal.font.size = Pt(10.5)
normal.font.color.rgb = RGBColor(0, 0, 0)

def add_p(text, size=10.5, bold=False, italic=False, align=WD_ALIGN_PARAGRAPH.LEFT, before=3, after=2):
    p = doc.add_paragraph()
    p.alignment = align
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.08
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

def pad_cell(cell, top=35, bottom=35, left=65, right=65):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        n = OxmlElement(f"w:{m}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tcMar.append(n)
    tcPr.append(tcMar)

add_p("BẢNG TRẢ LỜI PHẢN BIỆN VÀ TỔNG HỢP CHỈNH SỬA PHIÊN BẢN V5", size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4)
add_p(
    "Bản thảo: Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng (VN_V5.docx — 11 trang)",
    size=10.5, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6
)
add_p(
    "Nhóm tác giả trân trọng cảm ơn các nhận xét nghiêm khắc và chính xác trong Phiếu phản biện VN_V4 (MC1–MC8) cùng Thư phản biện V2. Toàn bộ các lỗi phương pháp trọng yếu (P0), các hạng mục nâng cấp đối chứng (P1) và yêu cầu hình thức của Tạp chí Khoa học Đại học Công Thương đã được kiểm tra lại trên mã nguồn, chạy lại toàn bộ thực nghiệm trên tập hạt giống mới tách rời hoàn toàn và cập nhật đầy đủ trong phiên bản VN_V5.docx.",
    size=10.5, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=6
)

headers = ["Mã ý kiến", "Nội dung chỉnh sửa đã thực hiện", "Bằng chứng / Vị trí trong VN_V5.docx"]
rows = [
    [
        "MC1\n(Đối chứng IRT 1 chiều vs 4 chiều)",
        "Đã kiểm tra trực tiếp mã nguồn irt_rg.ts & run_v4_suite.ts và xác nhận B5/B6 ở V4 dùng IRT 1D sao chép ra 4 thành phần (scalarVec). Đã sửa triệt để: (i) gắn nhãn tường minh B5-1D, B6-1D, B6-1D-CAT (nêu rõ CAT là chính sách chọn câu khác); (ii) bổ sung đầy đủ họ đối chứng 4×IRT 3PL đa chiều giữa các câu hỏi (B5-4D, B6-4DHard, B6-4DSoft, B6-4DMix) trên đúng 15 câu phân tầng, cùng ngân hàng và RT; (iii) bổ sung kiểm thử mẫu tay xác minh công thức (7)–(8) (sai số < 10⁻¹², khớp đẳng thức phương sai nội cá thể của 1D và 4 hậu nghiệm độc lập của 4×IRT); (iv) chạy lại toàn bộ E1–E6 và báo cáo thêm dải RMSE từng thành phần.",
        "Mục 2.2 (tr. 3), Mục 2.3 (tr. 3–4), Công thức (6)–(8), Bảng 2–4 (tr. 4–6), Bảng 6–7 (tr. 8–9), Hình 2 (tr. 6); unit_and_leakage_v5.ts đạt 10/10 PASS. Kết quả RG 20%: B3 = 167,63 (4Sk 228,36) vs B6-4DHard = 169,14 (4Sk 213,65), B6-4DMix = 168,92 (4Sk 213,08)."
    ],
    [
        "MC2\n(Lọc cứng α = 0 vs mềm α = 0,1)",
        "Thừa nhận trung thực lọc cứng B3 (α = 0) thắng trọng số mềm P1 (α = 0,1) ở mọi mức đoán nhanh dương và được chính bộ hiệu chuẩn độc lập chọn làm mặc định. Đã nâng B3 (α = 0) thành cấu hình chính, bổ sung so sánh cặp đôi kèm CI 95% của P1 − B3 trên cả RMSE_avg và RMSE_4Skills qua E1 (RG 20%), E2 (0–40% × 3 chồng lấn) và E6 (nhóm giỏi làm nhanh có 20% RG và sạch 0% RG). Trọng số mềm P1 chỉ còn được định vị là lựa chọn có điều kiện khi không có đoán nhanh nhưng FPR nhóm giỏi cao (P1 − B3 = −0,56 [−0,59; −0,53]).",
        "Tóm tắt (tr. 1), Mục 3.1–3.2 (tr. 4–6), Bảng 2–4 (tr. 4–6), Bảng 7 Phần B (tr. 9), Mục 4 (tr. 9). RG 20%: P1 − B3 = +0,64 [+0,61; +0,67]; Cao 40%: +0,89 [+0,86; +0,92]; Giỏi làm nhanh sạch 0%: −0,56 [−0,59; −0,53]."
    ],
    [
        "MC3\n(Tính mới và phân biệt công trình trước)",
        "Đã đối chiếu tường minh giữa đa chiều giữa các câu hỏi (between-item) của bài toán này với đa chiều trong từng câu hỏi (within-item) của MERS/MELO (Vermeiren và cộng sự, EDM 2025 [10]) và hiệu chỉnh câu hỏi trực tuyến [11]; bổ sung trích dẫn Wise và DeMars (2006) [17] về Effort-Moderated IRT. Giữ định vị khiêm tốn là nghiên cứu mô phỏng về độ vững, lấy B2, B3 và họ 4×IRT làm đối chứng trung tâm thay vì dựa vào mốc nội bộ V3.",
        "Mục 2.1 (tr. 2), Tài liệu tham khảo [8]–[11], [13]–[17] (tr. 10–11)."
    ],
    [
        "MC4\n(Cơ chế K_cap không kích hoạt độc lập)",
        "Đã loại bỏ hoàn toàn cơ chế trần K_cap và mọi suy luận nhân quả về K_cap khỏi Tóm tắt, Phương pháp, Thảo luận và Kết luận. Viết gọn công thức (2)–(3) thành K_ij = K_0 · w(t_ij) với w(t) ∈ [0, 1]. Giữ công thức kỳ vọng (4) kèm làm rõ giả thiết K độc lập đáp án S khi P hiệu chuẩn và lưu ý RT phụ thuộc S nên không tuyên bố không chệch tổng quát.",
        "Tóm tắt (tr. 1), Mục 2.2, Công thức (2)–(4) (tr. 2–3), Hình 1 (tr. 3), Mục 4 (tr. 9)."
    ],
    [
        "MC5\n(IRT B6 & bổ sung IRT hỗn hợp 2 trạng thái)",
        "Đã bổ sung mô hình 4×IRT hỗn hợp hai trạng thái (B6-4DMix, Công thức 6) theo hướng mở rộng Effort-Moderated IRT [17], khớp xác suất hậu nghiệm đoán nhanh p̂_RG(t) hoàn toàn không giám sát bằng EM log-normal trên dữ liệu RT tập hiệu chuẩn (không dùng nhãn RG thật ở tập kiểm tra). Tại E2 chồng lấn cao 40% RG, báo cáo trung thực rằng chỉ 1D-IRT suy sụp (249,8), còn B6-4DHard (204,6) và B6-4DMix (200,7) vượt B3 (210,8) từ 6,2 đến 10,1 Elo (CI 95%: [+9,54; +10,61]). Giới hạn mọi kết luận đúng phạm vi các cấu hình IRT đã khảo sát.",
        "Mục 2.2, Công thức (6) (tr. 3), Mục 3.2, Hình 2, Bảng 4 (tr. 6), Mục 4 (tr. 9–10)."
    ],
    [
        "MC6\n(Phân mức nội bộ vs CEFR)",
        "Đã công bố đầy đủ bốn ngưỡng cắt (1000, 1200, 1400, 1600) trên trung bình năng lực thật r̄_i; đổi toàn bộ ký hiệu từ A1–C1 sang 5 mức nội bộ M1–M5 (ghi rõ không tương đương CEFR ngoại sinh) và dùng RMSE liên tục làm chỉ số chính. Báo cáo đầy đủ cỡ mẫu N, Recall và Bias theo từng mức M1–M5 (M5 của B3: Recall 1,8%, Bias −221,8 Elo), nhấn mạnh đề 15 câu chưa đủ bằng chứng phân loại chính thức ở hai biên.",
        "Mục 1 (tr. 2), Mục 2.3 (tr. 3), Bảng 6 Phần B & Hình 4 (tr. 8–9), Mục 4 (tr. 9)."
    ],
    [
        "MC7\n(Lan tỏa quan sát L2_obs & dừng sớm có/không bao phủ)",
        "Đã sửa triệt để 4 điểm: (i) báo cáo đồng thời ΔRMSE_avg và ΔRMSE_4Skills kèm CI 95% trong Bảng 5 (chỉ rõ tại ρ = 0, L1 λ = 0,10 giảm RMSE_4Skills −1,55 nhưng tăng RMSE_avg +5,30); (ii) thay ma trận tương quan tiềm ẩn ở V4 bằng L2_obs ước lượng thuần từ đầu ra Elo L0 quan sát trên tập hiệu chuẩn riêng 20101–20120; (iii) so sánh trực tiếp cùng δ = 40, W = 3 giữa có bao phủ (n_k ≥ 2) và không bao phủ (n_k ≥ 0) trong Bảng 6 Phần A (bỏ ràng buộc làm thiếu bao phủ tăng từ 21,0% lên 23,5%–27,3%) đồng thời thừa nhận dừng sớm không hữu ích ở đề 15 câu; (iv) đổi nhóm đa số thành M3 để tránh trùng tên đối chứng B1.",
        "Mục 1 (H3–H4, tr. 1–2), Mục 2.2 (tr. 3), Bảng 5 (tr. 7), Hình 3 & Bảng 6 Phần A (tr. 8–9)."
    ],
    [
        "MC8 & Hình thức HUIT\n(Đặc tả tái lập, tách seed, ≤ 12 trang, tuyên bố)",
        "Đã (i) tách hoàn toàn hạt giống giữa Hiệu chuẩn (20001–20020), L2_obs (20101–20120), Kiểm tra chính E1 (50001–50200, 200 hạt giống) và Mở rộng E2–E6 (60001–60050, 50 hạt giống); (ii) bổ sung Bảng 1 đặc tả trọn vẹn phân phối sinh năng lực/RT/RG, lưới hiệu chuẩn, cấu hình khóa, EM hỗn hợp và xử lý thiếu RT; (iii) bổ sung đầy đủ cắt bỏ c = 0 theo Thư phản biện V2 mục 3.5; (iv) rút gọn bản thảo từ 13 trang xuống đúng 11 trang (≤ 12 trang theo thể lệ HUIT, giữ nguyên font 11 pt); (v) bổ sung Tuyên bố truy cập dữ liệu, Đóng góp tác giả và Xung đột lợi ích trung thực.",
        "Bảng 1 (tr. 4), toàn văn VN_V5.docx (đúng 11 trang, 67 công thức OMML gốc, 0 lỗi định dạng), mục Lời cảm ơn và các tuyên bố (tr. 10), configs/final_locked_v5.json và results/v5/*.csv."
    ],
]

tbl = doc.add_table(rows=1 + len(rows), cols=3)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl.autofit = False
style_borders(tbl)
widths = [Cm(2.7), Cm(9.5), Cm(5.0)]

hdr = tbl.rows[0]
hdr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
hdr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
for ci, htext in enumerate(headers):
    c = hdr.cells[ci]
    c.width = widths[ci]
    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    pad_cell(c, top=45, bottom=45)
    p = c.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(htext)
    r.font.name = "Times New Roman"
    r.font.size = Pt(9.5)
    r.bold = True

for ri, rdata in enumerate(rows):
    row = tbl.rows[ri + 1]
    row._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
    for ci, val in enumerate(rdata):
        c = row.cells[ci]
        c.width = widths[ci]
        c.vertical_alignment = WD_ALIGN_VERTICAL.TOP
        pad_cell(c)
        p = c.paragraphs[0]
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER if ci == 0 else WD_ALIGN_PARAGRAPH.JUSTIFY
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1)
        p.paragraph_format.line_spacing = 1.05
        r = p.add_run(val)
        r.font.name = "Times New Roman"
        r.font.size = Pt(9.0)
        r.bold = (ci == 0)

cp = doc.core_properties
cp.author = "Đinh Thị Tâm"
cp.last_modified_by = "Đinh Thị Tâm"
cp.comments = ""
cp.created = datetime.datetime(2026, 12, 22, 22, 15, 0)
cp.modified = datetime.datetime(2026, 12, 22, 22, 18, 0)

doc.save(TARGET_MAIN)
shutil.copy2(TARGET_MAIN, TARGET_MIRROR)
print("Successfully built rebuttal table at:", TARGET_MAIN)
