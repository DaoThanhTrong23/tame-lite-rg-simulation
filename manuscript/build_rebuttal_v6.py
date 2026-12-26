import datetime
import shutil
import docx
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

import os
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TARGET_MAIN = os.path.join(SCRIPT_DIR, "Bang_tra_loi_phan_bien_V6.docx")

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

def pad_cell(cell, top=32, bottom=32, left=60, right=60):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for m, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        n = OxmlElement(f"w:{m}")
        n.set(qn("w:w"), str(val))
        n.set(qn("w:type"), "dxa")
        tcMar.append(n)
    tcPr.append(tcMar)

add_p("BẢNG GIẢI TRÌNH CHỈNH SỬA THEO THƯ PHẢN BIỆN VN_V5 (HOÀN THIỆN LÊN VN_V6)", size=12.5, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=4)
add_p(
    "Bản thảo: Đánh giá độ vững của Elo đa chiều trước hành vi đoán nhanh trong đánh giá năng lực tiếng Anh đầu vào: Nghiên cứu mô phỏng (VN_V6.docx & VN_V6_Blind.docx, 11 trang)",
    size=10, italic=True, align=WD_ALIGN_PARAGRAPH.CENTER, before=0, after=6
)
add_p(
    "Nhóm tác giả chân thành cảm ơn các góp ý xác đáng trong Thư phản biện VN_V5 (pbien_v5.docx). Tất cả 6 nhận xét chính (MC1–MC6), 7 điểm rà soát số liệu ở Bảng 1 phản biện, các hạng mục khuyến nghị (quét độ nhạy α và kiểm tra hiệu chỉnh độc lập theo từng α) cùng yêu cầu hình thức của Tạp chí Khoa học Đại học Công Thương đã được xử lý trọn vẹn trong phiên bản VN_V6.docx và bản ẩn danh VN_V6_Blind.docx.",
    size=10, align=WD_ALIGN_PARAGRAPH.JUSTIFY, before=2, after=6
)

headers = ["Mã nhận xét", "Nội dung chỉnh sửa đã thực hiện cho VN_V6", "Vị trí / Bằng chứng trong VN_V6.docx"]
rows = [
    [
        "MC1\n(Định vị tính mới & khoảng trống)",
        "Làm rõ trong Mục 2.1, Tóm tắt và Kết luận rằng ý tưởng nhận diện RG theo RT đã có tiền lệ tại [15], [16]; bài báo không xem hàm trọng số nhị phân hay lọc cứng là phát minh nền tảng, mà định vị đóng góp là nghiên cứu mô phỏng xác định ranh giới áp dụng của lọc cứng vs trọng số mềm trong Elo đa chiều ngắn, đối chiếu với 4×IRT độc lập & 4×IRT hỗn hợp cùng thông tin RT, và lượng hóa điều kiện lan tỏa/dừng sớm mất hiệu lực.",
        "Tóm tắt (tr. 1), Mục 1 (tr. 1–2), Mục 2.1 (tr. 2), Mục 4 (tr. 9)."
    ],
    [
        "MC2\n(Lọc cứng vs mềm, ý nghĩa thực tiễn & quét α)",
        "(i) Thu hẹp kết luận đúng phạm vi α ∈ {0; 0,05; 0,10; 0,20; 0,40; 1,00} trên các tỷ lệ nhiễm và chồng lấn đã khảo sát; (ii) phân biệt rõ ý nghĩa thống kê (+0,64, p_Holm < 0,001) với độ lớn thực tiễn nhỏ (0,38% RMSE của B3 so với mức giảm 17,72 điểm trước B2); (iii) chạy bổ sung kiểm tra hiệu chỉnh độc lập từng α ∈ {0..0,4} trên 20 seed hiệu chuẩn (mọi α đều chọn chung K_0 = 260, τ = 5,0 s) và bổ sung phép quét α đầy đủ trên 50 seed mở rộng (RG 20%, Cao 40%, Giỏi sạch).",
        "Tóm tắt (tr. 1), Bảng 1 (tr. 4), Mục 3.1–3.2 (tr. 5–6), Bảng 7 Phần A & Mục 3.4 (tr. 9), Mục 4 (tr. 9); E5_alpha_sweep_v6.csv."
    ],
    [
        "MC3\n(Đối chứng 4×IRT độc lập vs MIRT & 1D)",
        "Giữ phạm vi so sánh chặt trong họ 4×IRT độc lập và các cấu hình đã khảo sát; nêu tường minh 4×IRT độc lập không chia sẻ tiên nghiệm tương quan như MIRT tương quan đa chiều; giải thích rõ lợi thế của 1D-IRT ở tương quan cao (≈ 0,89) đi kèm hạn chế cốt lõi là sao chép một điểm 1D sang bốn thành phần không chẩn đoán được hồ sơ lệch kỹ năng.",
        "Mục 2.2 (tr. 3), Mục 3.1 (tr. 5), Mục 4 (tr. 9)."
    ],
    [
        "MC4\n(Đặc tả đầy đủ EM 2 trạng thái & dùng chung 50 seed)",
        "(i) Bổ sung trọn vẹn đặc tả EM: khởi tạo (π=0,15; μ_RG=Q_10(ln t); μ_Sol=Q_65(ln t); σ_RG=0,40; σ_Sol=0,50), kẹp độ lệch chuẩn, tiêu chí dừng (< 10⁻⁵ hoặc 80 vòng), đầy đủ tham số khóa gồm cả σ̂_RG = 0,335 và σ̂_Sol = 0,653, công thức hậu nghiệm p̂_RG(t) tại (6a) và hàm hợp lý đáp án sai L(S=0)=1−L(S=1) tại (6b); (ii) nêu rõ EM đơn biến là xấp xỉ có điều kiện được khóa một lần từ hiệu chuẩn (không khớp lại theo từng kịch bản E2); (iii) chỉnh cách gọi chính xác: E2–E6 dùng chung tập mở rộng 50 seed (60001–60050), tách biệt với E1.",
        "Mục 2.2, Công thức (6a)–(6b) (tr. 3), Mục 2.3 & Bảng 1 (tr. 3–4), Mục 3.2 (tr. 6)."
    ],
    [
        "MC5\n(Ngưỡng 5s & phạm vi thực tiễn)",
        "Đặt ngưỡng τ = 5,0 s đúng phạm vi lựa chọn trong giao thức mô phỏng (không mặc định phù hợp chung cho ngữ pháp, đoạn đọc và tệp nghe thực tế); nêu rõ giới hạn thiếu RT không ngẫu nhiên; tuyệt đối không suy luận ưu thế tốc độ/tài nguyên thực thi khi chưa đo trên thiết bị thật.",
        "Mục 3.4 (tr. 9), Mục 4 (tr. 9)."
    ],
    [
        "MC6\n(L2_obs, dừng sớm & M1–M5)",
        "Chuyển diễn đạt L2_obs sang 'tương đối ổn định trong các kịch bản đã khảo sát với mức cải thiện nhỏ ở tương quan thấp/vừa' (bỏ cách nói 'an toàn hoàn toàn'); nhấn mạnh ưu tiên RMSE liên tục và RMSE từng thành phần, giữ M1–M5 hoàn toàn tách khỏi CEFR ngoại sinh.",
        "Mục 3.3 (tr. 7–8), Bảng 5–6 (tr. 7–8), Mục 4 (tr. 9)."
    ],
    [
        "7 điểm rà soát số liệu (Bảng 1 phản biện)",
        "(1) Bảng 2–3: ghi rõ chênh lệch ±0,01 do tính cặp đôi từ số chưa làm tròn từng hạt giống; (2) Bảng 2: bổ sung hàng B6-4DSoft (w = 0,1) từ dữ liệu đã chạy; (3) Bảng 3: ghi rõ p_Holm áp dụng cho 20 cặp khẳng định trên RMSE_avg (5 cặp × 4 điều kiện); (4) Bảng 4: sửa tên cột tường minh tách RMSE_avg và RMSE_4Skills, bổ sung đủ cả 10% và 30%; (5) Bảng 6B & Hình 4: thống nhất Recall gộp trên 200.000 học viên ảo (M3 P2 = 60,6%, M5 = 13,4%); (6) Mục 3.4: nêu rõ ngoại lệ B6-4DMix (171,2) nhỉnh hơn B3 (171,5) ở giỏi làm nhanh RG 20%; (7) Mục 3.4: sửa đúng phạm vi thiếu RT là 3,6–5,8 (10%), 11,8–18,6 (30%) và 3,6–18,6 tính chung 4 cặp.",
        "Bảng 1 (tr. 4), Bảng 2–3 & Mục 3.1 (tr. 4–5), Bảng 4 (tr. 6), Bảng 6B & Hình 4 (tr. 8), Bảng 7 & Mục 3.4 (tr. 9)."
    ],
    [
        "Hình thức HUIT & Phản biện kín (Mục 4)",
        "(i) Rút ngắn Tóm tắt tiếng Việt còn ≤ 10 dòng (184 từ) và tiếng Anh 149 từ; (ii) sắp xếp lại toàn bộ 17 tài liệu tham khảo đúng thứ tự xuất hiện [1]–[17]; (iii) định nghĩa tường minh RT, RG, RMSE, EAP, CAT, EM, FPR, CI ngay lần đầu xuất hiện; (iv) giữ toàn văn gọn 11 trang (≤ 12 trang theo thể lệ HUIT, font 11 pt); (v) xuất sẵn bản ẩn danh phản biện kín VN_V6_Blind.docx (0 rò rỉ thông tin tác giả/đơn vị/metadata).",
        "Tóm tắt (tr. 1), Mục 1–2 (tr. 1–3), Tài liệu tham khảo [1]–[17] (tr. 10), toàn văn VN_V6.docx (11 trang) và VN_V6_Blind.docx."
    ],
]

tbl = doc.add_table(rows=1 + len(rows), cols=3)
tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
tbl.autofit = False
style_borders(tbl)
widths = [Cm(2.9), Cm(9.5), Cm(4.8)]

hdr = tbl.rows[0]
hdr._tr.get_or_add_trPr().append(OxmlElement("w:tblHeader"))
hdr._tr.get_or_add_trPr().append(OxmlElement("w:cantSplit"))
for ci, htext in enumerate(headers):
    c = hdr.cells[ci]
    c.width = widths[ci]
    c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    pad_cell(c, top=40, bottom=40)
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
cp.created = datetime.datetime(2026, 12, 26, 9, 0, 0)
cp.modified = datetime.datetime(2026, 12, 26, 9, 5, 0)

doc.save(TARGET_MAIN)
print("Successfully built V6 rebuttal table:", TARGET_MAIN)
