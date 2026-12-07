"""Dựng handout tự học Buổi 7 (Capstone): Handout/B7_Handout.docx bằng python-docx.

Số liệu lấy từ build_b7_meta.json (build_b7_meta.py); bảng 3 điều cần nhớ, thang 5 tầng, phiếu lý lịch, lộ trình lấy từ Slide_Script_B7.md,
rubric Student-Friendly từ Rubric_B7_Capstone.md, nên sửa nguồn rồi dựng lại, không sửa tay. Ảnh Materials/B7/Images/H<nn>_*.png tự chèn, thiếu thì khung [CHỤP].
    python3 _generator/build_b7_meta.py && python3 _generator/build_docs_b7.py      # PDF xuất bằng Word
"""
import json, os, re
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.image.image import Image as DocxImage

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
GEN = os.path.dirname(os.path.abspath(__file__))
OUT = f"{ROOT}/1_Sessions/B7_Capstone/Handout"
IMG = f"{ROOT}/Materials/B7/Images"   # ảnh chụp thật, danh sách: _DANH_SACH_ANH.md
MISSING = []
os.makedirs(OUT, exist_ok=True)
M = json.load(open(f"{GEN}/build_b7_meta.json", encoding="utf-8"))
RED, NAVY, GOLD, GREY = RGBColor(0xC0, 0, 0), RGBColor(0x20, 0x38, 0x64), RGBColor(0x8A, 0x65, 0x00), RGBColor(0x58, 0x58, 0x58)
vn = lambda x: f"{round(x):,}".replace(",", ".").replace("-", "−")   # số âm dùng dấu trừ "−"
pct = lambda x: f"{x * 100:.1f}%".replace(".", ",")
pct0 = lambda x: f"{x * 100:.0f}%"
SIGN = {"ok": "✔ Đạt", "warn": "▲ Cảnh báo", "bad": "✘ Không đạt"}


def base_doc(footer="MCI · Magic Code Institute · Excel for Business Intelligence Analyst · Buổi 7"):
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for m in ("left_margin", "right_margin"): setattr(sec, m, Cm(2))
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for name, size, color in (("Heading 1", 16, NAVY), ("Heading 2", 13, NAVY), ("Heading 3", 11.5, RED)):
        h = d.styles[name]; h.font.name = "Arial"; h.font.size = Pt(size); h.font.color.rgb = color; h.font.bold = True
        rf = h.element.rPr.rFonts
        for k in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(k)) is not None: del rf.attrib[qn(k)]
        for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"): rf.set(qn(k), "Arial")
    fp = sec.footer.paragraphs[0]
    fp.text = footer
    fp.runs[0].font.size = Pt(8); fp.runs[0].font.color.rgb = GREY
    return d


def para(d, text="", bold=False, color=None, size=None, italic=False):
    p = d.add_paragraph()
    if text:
        r = p.add_run(text); r.bold = bold; r.italic = italic
        if color: r.font.color.rgb = color
        if size: r.font.size = Pt(size)
    return p


def rich(d, parts):
    p = d.add_paragraph()
    for t, f in parts:
        r = p.add_run(t); r.bold = f.get("bold", False); r.italic = f.get("italic", False)
        if f.get("color"): r.font.color.rgb = f["color"]
        if f.get("mono"): r.font.name = "Consolas"; r.font.size = Pt(9.5)
    return p


def bullet(d, text):
    p = d.add_paragraph(style="List Bullet"); p.add_run(text); return p


def code(d, text):
    """Khối mã: chữ Consolas trên nền xám nhạt."""
    for line in text.splitlines():
        p = d.add_paragraph(); p.paragraph_format.space_after = Pt(0); p.paragraph_format.left_indent = Cm(0.5)
        r = p.add_run(line); r.font.name = "Consolas"; r.font.size = Pt(9)
        pPr = p._p.get_or_add_pPr(); shd = OxmlElement("w:shd")
        shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), "F3F5F9"); pPr.append(shd)
    d.add_paragraph().paragraph_format.space_after = Pt(0)


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_)
    tcPr.append(shd)


def table(d, rows, widths, header=True, size=9.5, first_bold=False):
    t = d.add_table(rows=len(rows), cols=len(rows[0]))
    t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER; t.autofit = False
    for j, w in enumerate(widths): t.columns[j].width = Cm(w)
    for i, row in enumerate(rows):
        for j, v in enumerate(row):
            c = t.cell(i, j); c.width = Cm(widths[j]); c.text = ""
            r = c.paragraphs[0].add_run(str(v)); r.font.size = Pt(size)
            if i < len(rows) - 1: c.paragraphs[0].paragraph_format.keep_with_next = True   # không tách bảng qua trang
            if header and i == 0:
                r.bold = True; r.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF); shade(c, "203864")
            elif first_bold and j == 0:
                r.bold = True
    d.add_paragraph()
    return t


def figure(d, what, where, img, width=15):
    """Chèn ảnh chụp thật từ Materials/B7/Images nếu đã có; chưa có thì để khung chờ [CHỤP] (CLAUDE.md, mục Ảnh minh họa)."""
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    if os.path.exists(f"{IMG}/{img}"):
        px = DocxImage.from_file(f"{IMG}/{img}")
        w = min(width, px.px_width * 2.54 / 96)
        if w * px.px_height / px.px_width > 10: w = 10 * px.px_width / px.px_height
        p.add_run().add_picture(f"{IMG}/{img}", width=Cm(w)); return p
    MISSING.append(img)
    r = p.add_run(f"[CHỤP] {what}"); r.italic = True; r.font.color.rgb = GREY; r.font.size = Pt(9)
    r = p.add_run(f"\n{where} → {img}"); r.font.color.rgb = GREY; r.font.size = Pt(8)
    pPr = p._p.get_or_add_pPr(); bdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:val"), "dashed"); e.set(qn("w:sz"), "6"); e.set(qn("w:color"), "A6A6A6"); e.set(qn("w:space"), "8"); bdr.append(e)
    pPr.append(bdr)
    return p


def tool(d, name, purpose, how=None, example=None, tip=None, protip=None, shot=None, m=None):
    """Khối công cụ: tên (đỏ) → mục đích → cách dùng → bảng ví dụ trên case → mã → ảnh → TIP / PRO TIP."""
    d.add_heading(name, level=3).paragraph_format.keep_with_next = True
    para(d, purpose).paragraph_format.keep_with_next = True
    for h in how or []: bullet(d, h)
    if example: table(d, example[0], example[1])
    if m: code(d, m)
    if shot: figure(d, *shot)
    if tip: rich(d, [("TIP: ", {"bold": True, "color": NAVY}), (tip, {})])
    if protip: rich(d, [("PRO TIP: ", {"bold": True, "color": GOLD}), (protip, {})])

# ---------------------------------------------------------------- đọc nguồn: kịch bản và rubric
B7 = f"{ROOT}/1_Sessions/B7_Capstone"
SCRIPT = open(f"{B7}/Slide_Script_B7.md", encoding="utf-8").read()
RUB = open(f"{B7}/Rubric_B7_Capstone.md", encoding="utf-8").read()


def clean(s):
    return s.replace("\\*", "*").replace("**", "").replace("`", "").replace("&lt;", "<").strip()


def md_table(slide, nth=0):
    """Bảng markdown thứ nth trong phần '### Slide <slide> ·' của kịch bản → list hàng (đã bỏ dòng ---)."""
    sec = SCRIPT.split(f"### Slide {slide} ·", 1)[1].split("\n### ", 1)[0]
    tables, cur = [], []
    for ln in sec.splitlines() + [""]:
        if ln.startswith("|"):
            cur.append(ln)
        elif cur:
            tables.append(cur); cur = []
    return [[clean(c) for c in ln.strip().strip("|").split("|")] for ln in tables[nth] if not set(ln.replace("|", "").strip()) <= set("-: ")]


def need(cond, msg):
    if not cond: raise SystemExit("Nguồn thiếu: " + msg)


K = M["kd"]; CK = M["checks"]
# =====================================================================
d = base_doc()
para(d, "MCI · MAGIC CODE INSTITUTE", bold=True, color=GREY, size=9)
d.add_heading("Handout Buổi 7: Ôn tập, làm bài tại lớp và bước tiếp theo", level=1)
para(d, "Tài liệu giữ lại sau buổi cuối. Mục 1–2 gom sáu buổi vào vài trang để ôn; mục 3 là file khởi đầu B7_KhoiDau_HatViet.xlsx, việc dựng Data Model ở nhà, phiếu lý lịch các query và bài kiểm tra Refresh; "
        "mục 4 là sáu tiêu chí chấm kèm phép thử một phút để tự kiểm tra bài nộp; mục 5 nói về nhận xét và nộp lại; mục 6 là lộ trình học tiếp. "
        "Ví dụ viết trên bộ dữ liệu Hạt Việt Coffee (thư mục Du_lieu_Capstone) và file khởi đầu B7_KhoiDau_HatViet.xlsx phát cuối Buổi 6 cùng brief. "
        "Số trong ảnh chụp theo định dạng en-US: dấu phẩy ngăn nghìn, dấu chấm thập phân (110,028 trong ảnh là 110.028 trong bảng).",
     italic=True, color=GREY)
d.add_heading("Mục lục", level=2)
for s in ["1. Ba chuỗi xương sống của khóa (một trang)",
          "2. Ba điều cần nhớ mỗi buổi B1–B6 và thang 5 tầng",
          "3. File khởi đầu, việc dựng Data Model ở nhà, phiếu lý lịch các query và bài kiểm tra Refresh",
          "4. Sáu tiêu chí chấm C1–C6: phép thử một phút và rubric tự đánh giá",
          "5. Nhận xét cá nhân và nộp lại",
          "6. Lộ trình tiếp theo: Power BI, thống kê, analytics"]:
    bullet(d, s)

# ---------------------------------------------------------------- 1 Ba chuỗi
d.add_page_break()
d.add_heading("1. Ba chuỗi xương sống của khóa", level=2)
para(d, "Bảy buổi là bảy viên gạch, mỗi buổi để lộ giới hạn của công cụ vừa học và đó là lý do có buổi sau. Chạy xuyên bảy buổi là ba chuỗi: "
        "A là hình dạng của dữ liệu, B là cách nối bảng, C là cách tổng hợp có lọc. Nghi ngờ con số nào thì hỏi nó đang ở mắt xích nào của ba chuỗi.")
table(d, [["B1", "B2", "B3", "B4", "B5", "B6", "B7"],
          ["Dữ liệu tidy (Table)", "Bảng làm giàu + KPI SUMIFS", "Báo cáo Pivot", "Pipeline Power Query tự refresh", "Star schema + KPI dictionary", "Dashboard có target / RAG", "Dự án BI end-to-end"]],
      [2.3] * 7, size=8.5)
ch = md_table(4)
need(len(ch) == 4 and ch[0][0] == "Chuỗi", "bảng ba chuỗi ở Slide 4")
table(d, ch, [3.0, 1.8, 2.6, 1.8, 2.0, 2.4, 2.4], first_bold=True, size=8)
d.add_heading("Chuỗi C: một con số, bốn công cụ", level=3).paragraph_format.keep_with_next = True
para(d, "Cùng một ô kết quả (doanh thu tháng 3/2025 của MCI Mart, 269.608.000) bạn gặp bốn lần, mỗi lần gọi bộ lọc bằng một tên khác:")
c5 = md_table(5)
need(len(c5) == 5 and c5[0][0] == "Buổi", "bảng chuỗi C ở Slide 5")
table(d, c5, [2.0, 5.0, 9.0], first_bold=True)
rich(d, [("Hai câu hỏi của chuỗi C, cũng là hai phép thử chấm bài: ", {"bold": True, "color": NAVY}),
         ("\"Ô này đang bị lọc bởi những gì?\" và \"Số này có khớp với cách tính thứ hai không?\"", {})])
rich(d, [("Hình xương sống chuỗi C: ", {"bold": True}), ("một ô kết quả  <-  [Tháng = 3] [Năm = 2025]  <-  phép tổng.", {"mono": True})])

# ---------------------------------------------------------------- 2 Ba điều + thang 5 tầng
d.add_page_break()
d.add_heading("2. Ba điều cần nhớ mỗi buổi và thang 5 tầng", level=2)
three = md_table(6)
need(len(three) == 7 and three[1][0] == "B1" and three[6][0] == "B6", "bảng 3 điều cần nhớ ở Slide 6")
table(d, three, [1.4, 14.6], first_bold=True, size=9)
para(d, "Điểm chung: buổi nào cũng có một vế về đối soát hoặc định nghĩa trước. Khóa này không dạy bấm nút nhanh hơn; nó dạy không tin con số khi chưa kiểm (năng lực D2).",
     italic=True, color=GREY)
d.add_heading("Thang 5 tầng của câu chuyện dữ liệu", level=3).paragraph_format.keep_with_next = True
table(d, [["Tầng", "Câu hỏi", "Dấu hiệu bạn đã lên tầng này"],
          ["1", "Chuyện gì đã xảy ra?", "Có con số kèm mốc so sánh"],
          ["2", "Ở đâu, khi nào, nhóm nào?", "Đã cắt theo chiều (chi nhánh, kênh, sản phẩm, thời gian)"],
          ["3", "Vì sao?", "Nguyên nhân kiểm chứng bằng thao tác (lọc, drill-down), không đoán"],
          ["4", "Vậy thì sao, nên làm gì?", "Có một người nhận khuyến nghị và một hành động cụ thể"],
          ["5", "Sắp tới sẽ thế nào?", "Dự báo kèm dải tin cậy và giả định"]], [1.4, 5.6, 9.0], first_bold=True)
para(d, "Nhớ một câu: nếu sau \"vậy thì sao?\" bạn chỉ nói lại con số, thì câu chuyện của bạn chưa rời Tầng 1. Tầng 4 chỉ có khi có người ra quyết định.")

# ---------------------------------------------------------------- 3 Phiếu lý lịch
d.add_heading("3. File khởi đầu, việc dựng Data Model ở nhà, phiếu lý lịch các query và bài kiểm tra Refresh", level=2)
para(d, "B7_KhoiDau_HatViet.xlsx do MCI dựng sẵn, phát cuối Buổi 6 cùng brief. File có phần Power Query của dự án Hạt Việt (tham số DataFolder, query Sales đọc từ folder, các lookup, Target đã Unpivot) "
        "và bảng Calendar 01/01/2024–31/12/2025, làm đúng kỹ thuật Buổi 4, tất cả đã nạp vào Data Model. File chưa có quan hệ và measure: đó là phần bạn tự dựng ở nhà bằng kỹ thuật Buổi 5, "
        "trước Buổi 7. Cả bảy mươi phút tại lớp dành cho phần còn lại: Brief, measure dẫn xuất, dashboard, insight và bài kiểm tra Refresh. "
        "File có ba sheet: Huong_dan (các bước ở nhà, bảng 7 quan hệ và 6 measure), Kiem_tra_KhoiDau (15 dòng tự kiểm mô hình) và Doi_soat (ghi số trước và sau Refresh).")
d.add_heading("Việc làm ở nhà trước Buổi 7", level=3).paragraph_format.keep_with_next = True
for s_ in ["File → Save As → B7_<HoTen>.xlsx.",
           "Đổi tham số DataFolder (Power Query Editor → Home → Manage Parameters) thành đường dẫn thư mục Du_lieu_Capstone trên máy bạn, có dấu \\ ở cuối, ví dụ D:\\Capstone\\Du_lieu_Capstone\\. Chưa bấm Refresh All.",
           "Data → Manage Data Model → Diagram View: tạo 7 quan hệ 1-*. Sales nối tblProduct (SKU), tblBranch (Branch_Code), tblChannel (Channel_Code), tblCustomer (Customer_ID) và Calendar (Order_Date → Date); Target_2025 nối tblBranch (Branch_Code) và Calendar (Ngay_Dau_Thang → Date).",
           "Calendar: Design → Mark as Date Table (cột Date); ẩn các cột khóa khỏi Client Tools.",
           "Tạo 6 measure cơ sở đúng tên: Total Revenue, Total COGS, Total Commission, Orders, Total Target, Sales Rows (Sales Rows chỉ để đếm dòng đối soát, không phải KPI).",
           "Mở sheet Kiem_tra_KhoiDau: đủ 15 dòng ✔. Dòng nào ✘ thì quay lại quan hệ hoặc measure tương ứng."]:
    bullet(d, s_)
bullet(d, f"Số khóa của file: bảng Sales {vn(CK['total_rows_clean_students'])} dòng, doanh thu {vn(CK['total_rev_students'])} VNĐ; Target 2025 tổng {vn(CK['target_total_2025'])}.")
para(d, "Chưa dựng xong thì vẫn đến lớp: giơ tay ở đầu phần làm bài, giảng viên đưa file đã có mô hình để bạn làm tiếp. Cách tính điểm C3 trong trường hợp này giảng viên báo riêng.", italic=True, color=GREY)
lyl = md_table(14)
need(len(lyl) == 10 and lyl[0][1] == "Bước", "phiếu lý lịch 9 bước ở Slide 14")
d.add_heading("Phiếu lý lịch các query (Sales, tblProduct, Target)", level=3).paragraph_format.keep_with_next = True
para(d, "Bước 1–7 thuộc query Sales, bước 8 thuộc tblProduct, bước 9 thuộc Target. Applied Steps của Sales (ảnh bên dưới) có 14 dòng: 7 dòng đầu, từ Source đến Removed Columns, do From Folder tự sinh, gom thành bước 1; ba dòng Changed Type là bước 2–3; bốn dòng cuối là bước 4–7.")
table(d, lyl, [0.8, 4.4, 1.6, 4.7, 4.5], size=8.5)
figure(d, "Applied Steps của query Sales trong file khởi đầu, bước cuối thêm cột Order_Date đã đặt tên rõ", "B7_KhoiDau_HatViet.xlsx · Power Query Editor · query Sales", "H01_applied_steps_sales.png")
figure(d, "Diagram View của Data Model: hai fact (Sales, Target_2025) dùng chung lookup tblBranch và Calendar", "B7_KhoiDau_DaCoMoHinh.xlsx (bản đã dựng đủ 7 quan hệ) · Power Pivot · Diagram View", "H02_star_schema.png")
rich(d, [("TIP: ", {"bold": True, "color": NAVY}),
         ("Cột \"Nếu thiếu\" là chỗ quay lại khi Refresh ra số lạ. Ra " + vn(M['after_dec_rows'] + 12) + " thay vì " + vn(M['after_dec_rows']) +
          " nghĩa là 12 dòng trùng chưa bị loại (11 dòng của các file cũ, 1 dòng của tháng mới): kiểm thứ tự Trim, UPPERCASE rồi mới Remove Duplicates.", {})])
rich(d, [("PRO TIP: ", {"bold": True, "color": GOLD}),
         ("Calendar phải phủ hết năm 2025. Nếu dừng ở tháng 11, tháng 12 lọt ra ngoài Calendar và Refresh ra số thiếu mà không báo lỗi.", {})])
d.add_heading("Bài kiểm tra Refresh (tiêu chí C2)", level=3).paragraph_format.keep_with_next = True
for s in [f"Ghi trước số hiện tại của query Sales ({vn(CK['total_rows_clean_students'])} dòng, {vn(CK['total_rev_students'])} VNĐ) vào sheet Doi_soat.",
          "Thả file tháng mới vào thư mục Du_lieu_Capstone\\Sales\\ (DataFolder trỏ tới Du_lieu_Capstone\\, query Sales đọc thư mục con Sales), rồi Data → Refresh All. Không mở Power Query Editor, không sửa bước nào.",
          f"Kết quả đúng: {vn(M['after_dec_rows'])} dòng, {vn(M['after_dec_rev'])} VNĐ (tháng mới thêm {vn(CK['dec_rows'])} dòng, {vn(CK['dec_rev'])} VNĐ).",
          "Chạy sạch, số khớp, không sửa tay: C2 Level 3. Phải sửa tay một bước: Level 2.",
          "Sau Refresh, các dòng tổng không lọc tháng trong Kiem_tra_KhoiDau (số dòng, doanh thu, số đơn, GRAB, Cà phê, Silver) chuyển ✘: đúng như vậy, đáp án ở sheet đó là số trước tháng 12. Số để so sau Refresh nằm ở Doi_soat."]:
    bullet(d, s)
figure(d, "Queries & Connections sau Refresh: Sales hiện 116.127 rows loaded", "B7_<HoTen>.xlsx sau Refresh · Data → Queries & Connections", "H03_refresh_116127.png")
d.add_heading("Số khóa tháng 1/2025 để tự đối chiếu", level=3).paragraph_format.keep_with_next = True
t1 = K["t1"]
table(d, [["Chỉ tiêu tháng 1/2025", "Số khóa"],
          ["Doanh thu", vn(t1["rev"])], ["Số đơn", vn(t1["orders"])], ["AOV", vn(t1["aov"])], ["COGS", vn(t1["cogs"])],
          ["GM %", pct(t1["gm"])], ["Hoa hồng", vn(t1["com"])], ["GM % sau hoa hồng", pct(t1["net"])],
          ["Target", vn(K["target_t1"])], ["Revenue vs Target %", pct(t1["vs_target"]) + " ✘ (dưới 90%)"]], [8.0, 8.0], first_bold=True)
para(d, "Quy tắc RAG: ✔ Đạt từ 100%, ▲ Cảnh báo từ 90% đến dưới 100%, ✘ Không đạt dưới 90%; luôn kèm biểu tượng và chữ. "
        "Tỷ lệ luôn là tổng chia tổng; Revenue lấy từ Sales[Unit_Price], không lấy giá ở lookup.", italic=True, color=GREY)

# ---------------------------------------------------------------- 4 Sáu tiêu chí
d.add_heading("4. Sáu tiêu chí chấm C1–C6", level=2)
para(d, "Phép thử một phút để tự chấm trước khi nộp (cột Level 3 là mức hoàn thành khóa). Bên dưới là rubric tự đánh giá đủ bốn level.")
pt = md_table(29)
need(len(pt) == 7 and pt[0][0] == "Tiêu chí", "bảng 6 phép thử ở Slide 29")
table(d, pt, [1.6, 8.0, 6.4], first_bold=True, size=9)
d.add_heading("Checklist trước khi nộp", level=3).paragraph_format.keep_with_next = True
for s in ["C1: mỗi câu hỏi có chỉ số · chiều · thời gian · mốc so sánh; không câu nào bắt đầu bằng \"Xem\" hoặc \"Phân tích\"; sheet Brief có mục \"Dữ liệu chưa trả lời được\".",
          f"C2: sheet Doi_soat ghi số trước và sau Refresh ({vn(CK['total_rows_clean_students'])} → {vn(M['after_dec_rows'])} dòng); không sửa tay bước nào.",
          "C3: Data Model bạn dựng ở nhà có 7 quan hệ 1-*, Calendar đã Mark as Date Table, Kiem_tra_KhoiDau đủ 15 dòng ✔; giải thích được vì sao Target không lọc được theo Product (Target chỉ nối qua tblBranch và Calendar).",
          "C4: sheet KPI_Cards có thẻ cho mỗi KPI (công thức · grain · dimensions · target); so measure tháng 1/2025 với số nguồn trong Kiem_tra_KhoiDau; tự tính AOV = Revenue ÷ Orders và GM % = (Revenue − COGS) ÷ Revenue. Lọc danh mục rồi tính lại tỷ lệ từ tổng trong Pivot chỉ kiểm logic tỷ lệ, không đối soát nguồn độc lập.",
          "C5: KPI → Trend → Detail, 5–8 visual; thẻ KPI có target và RAG kèm biểu tượng; Slicer nối visual cần lọc theo chiều đó (Pivot qua Report Connections, CUBEVALUE qua tên Slicer trong công thức); ẩn sheet kỹ thuật, Protect Sheet (Slicer mở khóa, tick Use PivotTable & PivotChart), Refresh on open.",
          "C6: sheet Insight có tối thiểu một insight đủ S–C–R; nguyên nhân đã kiểm chứng bằng thao tác trên dashboard; đề xuất cho đúng người; tự hỏi \"vậy thì sao?\".",
          "Đã lưu và nộp B7_<HoTen>.xlsx tại hocvien.mcivietnam.com."]:
    bullet(d, "☐  " + s)
figure(d, "Hộp Protect Sheet: bỏ khóa Slicer, tick Use PivotTable & PivotChart", "Dashboard trong B7_<HoTen>.xlsx · Review → Protect Sheet", "H04_protect_sheet.png")
rich(d, [("Hoàn thành khóa, Level 3 Builder: ", {"bold": True, "color": NAVY}), ("không tiêu chí nào Level 1, C2 từ Level 3 và C5 từ Level 3. ", {}),
         ("Level 4 Modeler: ", {"bold": True, "color": NAVY}), ("đạt Builder, C3 = Level 4 và C4 = Level 4. ", {}),
         ("Trọng số: ", {"bold": True, "color": NAVY}), ("C1 10% · C2 20% · C3 15% · C4 20% · C5 20% · C6 15%.", {})])
d.add_heading("Rubric tự đánh giá (bản Student-Friendly)", level=3).paragraph_format.keep_with_next = True
m = re.search(r"## Student-Friendly Version\n(.*?)\n---\n\n## Calibration Notes", RUB, re.S)
need(m, "mục Student-Friendly trong Rubric_B7_Capstone.md")
crit = {}
for line in m.group(1).strip().splitlines():
    line = line.strip()
    if line.startswith("**C"):
        key = line.strip("*"); crit[key] = []
    elif line.startswith("- L"):
        lvl, _, text = line[3:].partition(":")
        crit[key].append((lvl, re.sub(r"\*([^*]+)\*", r"\1", text.strip())))   # bỏ cặp *nghiêng*, giữ dấu * lẻ của "1-*"
need(len(crit) == 6, "đủ 6 tiêu chí trong rubric Student-Friendly")
for name, lv in crit.items():
    d.add_heading(name, level=3).paragraph_format.keep_with_next = True
    for l, t in lv:
        p = d.add_paragraph(style="List Bullet"); p.add_run(f"L{l}: ").bold = True; p.add_run(t)

# ---------------------------------------------------------------- 5 Nhận xét và nộp lại
d.add_heading("5. Nhận xét cá nhân và nộp lại", level=2)
for s in ["Bạn nhận một bản nhận xét riêng theo C1–C6; mỗi lỗi chính có hai ảnh cạnh nhau, \"bài của bạn\" và \"đáp án\", cùng một sheet và vùng để so ngay. Điểm làm tròn số nguyên. Nhận xét không đọc trên lớp.",
          "Giảng viên báo ngày gửi nhận xét và hạn nộp lại.",
          "Được nộp lại một lần nếu có tiêu chí Level 1, hoặc C2 dưới Level 3, hoặc C5 dưới Level 3.",
          "Trước khi nhận nhận xét: tự chấm bằng bảng phép thử ở mục 4, ghi lại tiêu chí nào bạn nghi ngờ nhất."]:
    bullet(d, s)
table(d, [["Năng lực", "Qua sản phẩm", "Chấm ở"],
          ["D1 Bắt đầu từ câu hỏi", "Brief có câu hỏi đo lường được", "C1"],
          ["D2 Hoài nghi và đối soát", "Số dòng, tổng, tính tay, số trước và sau Refresh", "C2, C4"],
          ["D3 Tự động hóa", "Query, tham số, Refresh không sửa tay", "C2"],
          ["D4 Truyền đạt insight", "SCR, kiểm chứng, đề xuất", "C6"]], [4.6, 8.4, 3.0], first_bold=True)
para(d, "Chấm sản phẩm, không chấm xuất phát điểm: bạn mới học Excel mà đạt Level 3 ở mọi tiêu chí thì hoàn thành khóa ngang bạn đã có kinh nghiệm.", italic=True, color=GREY)

# ---------------------------------------------------------------- 6 Lộ trình
d.add_heading("6. Lộ trình tiếp theo", level=2)
para(d, "Khóa này dạy Excel cho BI, không phải toàn bộ Excel. Bốn hướng đi tiếp, và phần bạn đã học nối vào mỗi hướng:")
rd = md_table(30)
need(len(rd) == 5 and rd[0][0] == "Hướng", "bảng lộ trình ở Slide 30")
table(d, rd, [3.0, 7.0, 6.0], first_bold=True, size=9)
rich(d, [("Khi Excel hết đường: ", {"bold": True, "color": NAVY}),
         ("Excel không tự refresh theo lịch. Cần cập nhật tự động hằng ngày, nhiều người xem với quyền khác nhau, hoặc dữ liệu vượt giới hạn của file thì chuyển sang Power BI. "
          "Mô hình dữ liệu và DAX của Buổi 5 dùng nguyên trong Power BI; thứ cần học thêm là lớp phát hành.", {})])
rich(d, [("Chứng chỉ: ", {"bold": True, "color": NAVY}),
         ("MO-211 (Excel Expert) cần tự học thêm macro, hàm tài chính, Consolidate, quản lý phiên bản workbook. PL-300 cần Power BI Desktop và Service.", {})])
rich(d, [("Ba điều mang theo: ", {"bold": True, "color": GOLD}),
         ("Câu hỏi trước, công cụ sau · Đối soát trước khi tin · \"Vậy thì sao?\" trước khi kết luận.", {})])
d.save(f"{OUT}/B7_Handout.docx")
print("ok;", f"còn {len(MISSING)} khung [CHỤP] chưa có ảnh:" if MISSING else "đủ ảnh.", " ".join(MISSING))
