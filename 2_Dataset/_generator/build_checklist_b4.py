"""Dựng checklist có ảnh cho Thực hành 1 Buổi 4: Practice/B4_Checklist_ThucHanh1.docx (python-docx), rồi xuất PDF bằng Word.

Checklist đi lại cả chặng của buổi, từ file khởi đầu (slide 3) tới đối soát sau Refresh tháng 4 (slide 32), thành 25 bước
theo đúng thứ tự và tên bước của Slide_Script_B4.md bản 1.5: tham số DataFolder (slide 21), From Folder (slide 22), phiếu
lý lịch 17 Applied Steps của query Sales (slide 23: Store_Code thành Text ngay ở bước 8 Trimmed Text, bước 11 Changed Type
chỉ đổi Line_No, Quantity, Order_ID, Customer_ID, Product_Code), Load (slide 29), PV_Refresh (slide 30), Thực hành 1–2
(slide 31–32). File học viên: B4_<HoTen>.xlsx. Học viên tụt lại dùng Demo/B4_Demo_Refresh_HocVien.xlsx (trạng thái cuối
slide 30 = sau bước 22) rồi làm tiếp từ bước 23.

Số liệu lấy từ build_b4_meta.json (build_b4_homework.py). Ảnh lấy từ Materials/B4/Images: ảnh riêng của checklist tên
C<nn>[a|b]_….png (nn = số bước), ảnh dùng chung với deck tên S<nn>_….png. Chưa có ảnh thì để khung [CHỤP]; script in danh
sách khung còn thiếu (danh sách đầy đủ: Materials/B4/Images/_DANH_SACH_ANH.md, bảng Checklist).

    python3 _generator/build_checklist_b4.py      # rồi mở B4_Checklist_ThucHanh1.docx bằng Word → Save As PDF
"""
import json, os
from docx import Document
from docx.shared import Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from docx.image.image import Image as DocxImage

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
GEN = os.path.dirname(os.path.abspath(__file__))
OUT = f"{ROOT}/1_Sessions/B4_Power_Query/Practice"
IMG = f"{ROOT}/Materials/B4/Images"
MISSING = []
M = json.load(open(f"{GEN}/build_b4_meta.json", encoding="utf-8"))
F = M["files"]
RED, NAVY, GREY = RGBColor(0xC0, 0, 0), RGBColor(0x20, 0x38, 0x64), RGBColor(0x58, 0x58, 0x58)
vn = lambda x: f"{round(x):,}".replace(",", ".")

RAW4 = sum(F[f]["raw"] for f in ("Sales_2024.csv", "Sales_2025-01.csv", "Sales_2025-02.csv", "Sales_2025-03.csv"))
APR = F["Sales_2025-04.csv"]
JAN = F["Sales_2025-01.csv"]
BEFORE = f"{vn(M['q_rows'])} dòng · {vn(M['q_rev'])}"
AFTER = f"{vn(M['all_rows'])} dòng · {vn(M['all_rev'])}"
APR_TXT = f"{vn(APR['rows'])} dòng · {vn(APR['revenue'])}"

# ---------------------------------------------------------------- docx helpers ---

def base_doc():
    d = Document()
    sec = d.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    for m in ("left_margin", "right_margin"): setattr(sec, m, Cm(2))
    sec.top_margin = sec.bottom_margin = Cm(1.6)
    st = d.styles["Normal"]; st.font.name = "Arial"; st.font.size = Pt(10.5)
    st.element.rPr.rFonts.set(qn("w:eastAsia"), "Arial")
    for name, size, color in (("Heading 1", 16, NAVY), ("Heading 2", 12.5, NAVY)):
        h = d.styles[name]; h.font.name = "Arial"; h.font.size = Pt(size); h.font.color.rgb = color; h.font.bold = True
        rf = h.element.rPr.rFonts
        for k in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            if rf.get(qn(k)) is not None: del rf.attrib[qn(k)]
        for k in ("w:ascii", "w:hAnsi", "w:eastAsia", "w:cs"): rf.set(qn(k), "Arial")
    fp = sec.footer.paragraphs[0]
    fp.text = "MCI – Magic Code Institute · Excel for Business Intelligence Analyst · Buổi 4 · Checklist Thực hành 1"
    fp.runs[0].font.size = Pt(8); fp.runs[0].font.color.rgb = GREY
    return d


def rich(d, parts, keep=True, indent=None, size=None):
    p = d.add_paragraph(); p.paragraph_format.keep_with_next = keep; p.paragraph_format.space_after = Pt(3)
    if indent: p.paragraph_format.left_indent = Cm(indent)
    for t, f in parts:
        r = p.add_run(t); r.bold = f.get("bold", False); r.italic = f.get("italic", False)
        if f.get("color"): r.font.color.rgb = f["color"]
        if f.get("mono"): r.font.name = "Consolas"; r.font.size = Pt(9.5)
        elif size or f.get("size"): r.font.size = Pt(f.get("size") or size)
    return p


def shade(cell, hex_):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd"); shd.set(qn("w:val"), "clear"); shd.set(qn("w:color"), "auto"); shd.set(qn("w:fill"), hex_)
    tcPr.append(shd)


def box(d, title, lines, fill="FFF4E5"):
    """Khung nền màu một ô: tiêu đề đậm + các dòng."""
    t = d.add_table(rows=1, cols=1); t.style = "Table Grid"; t.alignment = WD_TABLE_ALIGNMENT.CENTER
    c = t.cell(0, 0); c.width = Cm(17); shade(c, fill); c.text = ""
    r = c.paragraphs[0].add_run(title); r.bold = True; r.font.color.rgb = NAVY
    for ln in lines:
        p = c.add_paragraph(); p.paragraph_format.space_after = Pt(2)
        rr = p.add_run(ln); rr.font.size = Pt(9.5)
    d.add_paragraph().paragraph_format.space_after = Pt(0)


def figure(img, what, where, caption, width=15.5, max_h=9.5):
    """Ảnh chụp thật từ Materials/B4/Images; chưa có thì khung chờ [CHỤP] (CLAUDE.md, mục Ảnh minh họa)."""
    p = d.add_paragraph(); p.alignment = WD_ALIGN_PARAGRAPH.CENTER; p.paragraph_format.keep_with_next = True
    if os.path.exists(f"{IMG}/{img}"):
        px = DocxImage.from_file(f"{IMG}/{img}")
        w = min(width, px.px_width * 2.54 / 96)
        if w * px.px_height / px.px_width > max_h: w = max_h * px.px_width / px.px_height
        p.add_run().add_picture(f"{IMG}/{img}", width=Cm(w))
        cp = d.add_paragraph(); cp.paragraph_format.keep_with_next = True; cp.paragraph_format.space_after = Pt(4)
        r = cp.add_run(f"Ảnh: {caption}"); r.font.size = Pt(8); r.font.color.rgb = GREY
        return
    MISSING.append(img)
    r = p.add_run(f"[CHỤP] {what}"); r.italic = True; r.font.color.rgb = GREY; r.font.size = Pt(9)
    r = p.add_run(f"\n{where} → {img}"); r.font.color.rgb = GREY; r.font.size = Pt(8)
    pPr = p._p.get_or_add_pPr(); bdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        e = OxmlElement(f"w:{side}"); e.set(qn("w:val"), "dashed"); e.set(qn("w:sz"), "6"); e.set(qn("w:color"), "A6A6A6"); e.set(qn("w:space"), "8"); bdr.append(e)
    pPr.append(bdr)


# ---------------------------------------------------------------- 25 bước ---
# (slide, tiêu đề, [thao tác], tự kiểm, [(ảnh, nội dung cần chụp, file · vùng, chú thích dưới ảnh)])
STEPS = [
    ("3", "File khởi đầu",
     ["Mở ../B3_PivotTable/Practice/B3_MCI_Mart_Q1_2025_Answer.xlsx (đáp án Buổi 3) → File → Save As → B4_<HoTen>.xlsx. "
      "Mọi việc hôm nay làm trong file này; giữ nguyên các sheet của Buổi 3 (tblSales, KPI_SUMIFS và các sheet PV_).",
      "Mở thư mục Practice/Data_Sales/: đúng 4 file Sales_2024.csv, Sales_2025-01.csv, Sales_2025-02.csv, Sales_2025-03.csv. "
      "File tháng 4 nằm ở Practice/New_Month/, chưa chép vào."],
     "Data → Queries & Connections chưa có query nào; thanh sheet còn KPI_SUMIFS và các sheet PV_ của Buổi 3.",
     [("C01_file_khoi_dau.png", "Thanh sheet của bản sao đáp án B3", "B4_<HoTen>.xlsx", "B4_<HoTen>.xlsx (bản sao đáp án B3), thanh sheet")]),
    ("9–19", "Query tập Sales_T1 (chỉ để học)",
     ["Data → Get Data → From File → From Text/CSV → Practice/Data_Sales/Sales_2025-01.csv → Transform Data; ô Name đổi thành Sales_T1.",
      "Trên Sales_T1 các bạn học từng bước làm sạch (slide 11–15) và thêm cột Revenue (slide 19). Đây là query tập: slide 23 làm lại "
      "đúng các bước này trên query chính Sales, slide 29 xóa Sales_T1."],
     f"Sales_T1 sau Remove Duplicates: {vn(JAN['rows'])} dòng (thô {vn(JAN['raw'])}); Revenue tháng 1 = {vn(JAN['revenue'])}, khớp sheet KPI_SUMIFS ô B9.",
     [("S14a_remove_dup_sales.png", "", "", "query Sales_T1 (Practice/Data_Sales/Sales_2025-01.csv), bước Counted Rows sau Remove Duplicates (slide 14)")]),
    ("14", "Ba bảng lookup: Product, Store, Customer",
     ["Home → New Source → File → Excel Workbook → Practice/B4_Lookups.xlsx → tick Select multiple items → tick Product, Store, Customer → OK.",
      "Query Product: chọn cột Product_Code → Home → Remove Rows → Remove Duplicates (P015 bị trùng)."],
     f"Transform → Count Rows (xem xong xóa bước đếm): Product {M['product_raw']} → {M['product']} dòng; Store {M['store']}; Customer {vn(M['customer'])}.",
     [("S14b_remove_dup_product.png", "", "", "query Product (Practice/B4_Lookups.xlsx, bảng Product), Counted Rows = 40 (slide 14)")]),
    ("18", "Target: nạp file kế hoạch, lấy đúng dòng tiêu đề",
     ["Home → New Source → File → Excel Workbook → Practice/B4_Target_2025.xlsx → sheet Target_2025 → OK; đổi tên query thành Target.",
      "Applied Steps có Promoted Headers / Changed Type tự động thì xóa cả hai. Home → Remove Rows → Remove Top Rows → 2; Home → Use First Row as Headers."],
     "Tên cột là Store_Code, Store_Name, Tháng 1 đến Tháng 12 (dòng 3 của file gốc).",
     [("C04_target_headers.png", "Query Target, bước Promoted Headers: tên cột Store_Code, Store_Name, Tháng 1 đến Tháng 12", "B4_<HoTen>.xlsx · query Target",
       "query Target (Practice/B4_Target_2025.xlsx), bước Promoted Headers")]),
    ("18", "Target: Unpivot và làm gọn",
     ["Chọn Store_Code, giữ Ctrl chọn Store_Name → Transform → Unpivot Columns ▾ → Unpivot Other Columns. Đổi tên Attribute → Thang, Value → Target.",
      "Thang → Transform → Extract → Text After Delimiter (dấu cách) → đổi kiểu Whole Number; Target → Whole Number; chuột phải Store_Name → Remove.",
      "Add Column → Custom Column: Ngay_Dau_Thang = #date(2025, [Thang], 1), Data type Date (để Buổi 5 nối Target với Calendar)."],
     f"Count Rows = {M['target_rows']} dòng (12 cửa hàng × 12 tháng); cột Store_Code · Thang · Target · Ngay_Dau_Thang.",
     [("S18b_target_after.png", "", "", "query Target sau Unpivot và làm gọn (slide 18)")]),
    ("21", "Tham số DataFolder",
     ["Trong Power Query Editor: Home → Manage Parameters → New Parameter. Name: DataFolder · Type: Text · Suggested Values: Any value · "
      "Current Value: đường dẫn thư mục Practice trên máy bạn (copy từ thanh địa chỉ File Explorer), gõ thêm dấu \\ ở cuối → OK."],
     "Khung Queries có thêm DataFolder (biểu tượng tham số); Current Value kết thúc bằng dấu \\.",
     [("S21_new_parameter.png", "Hộp Manage Parameters khi tạo mới: Name DataFolder, Type Text, Current Value có \\ ở cuối",
       "B4_<HoTen>.xlsx · Power Query Editor → Home → Manage Parameters → New Parameter", "hộp Manage Parameters → New Parameter (slide 21)")]),
    ("21", "Bước Source của Target, Product, Store, Customer dùng DataFolder",
     ["Query Target → bấm bước Source → trên thanh công thức thay cả chuỗi đường dẫn (kể cả hai dấu ngoặc kép) bằng "
      "DataFolder & \"B4_Target_2025.xlsx\" → Enter → bấm bước cuối.",
      "Làm y hệt cho Product, Store, Customer, thay bằng DataFolder & \"B4_Lookups.xlsx\". Sales_T1 không cần sửa (query tập)."],
     f"Target vẫn {M['target_rows']} dòng; không query nào báo lỗi. Công thức: = Excel.Workbook(File.Contents(DataFolder & \"B4_Target_2025.xlsx\"), null, true).",
     [("C07_source_target_datafolder.png", "Query Target, bước Source đang chọn: thanh công thức = Excel.Workbook(File.Contents(DataFolder & \"B4_Target_2025.xlsx\"), null, true); khung Queries thấy DataFolder",
       "Practice/B4_MCI_Mart_Answer.xlsx · Launch Power Query Editor → query Target → bước Source", "query Target, bước Source dùng DataFolder")]),
    ("22", "From Folder: query chính Sales",
     ["Home → New Source → File → Folder → chọn Practice/Data_Sales → OK.",
      "Combine ▾ → Combine & Transform Data → File mẫu: First file → OK. Đổi tên query Data_Sales thành Sales.",
      "Nhóm query trợ giúp bên trái (Sample File, Parameter1, Transform File, Transform Sample File): giữ nguyên, đừng xóa."],
     "Hộp From Folder liệt kê đúng 4 file; khung Queries có nhóm Transform File from Data_Sales.",
     [("S22a_from_folder.png", "", "", "Home → New Source → File → Folder → Practice/Data_Sales/ (slide 22)")]),
    ("22", "Source của Sales và Sample File dùng DataFolder",
     ["Query Sales → bước Source: sửa thanh công thức thành = Folder.Files(DataFolder & \"Data_Sales\") → Enter.",
      "Nhóm Helper Queries → Sample File → bước Source → sửa y hệt. Sót Sample File thì mở file trên máy khác vẫn báo lỗi."],
     "Bước Source của cả hai query là Folder.Files(DataFolder & \"Data_Sales\").",
     [("S22b_source_datafolder.png", "Query Sales ngay sau Combine, bước Source: = Folder.Files(DataFolder & \"Data_Sales\"); khung Queries có nhóm Transform File from Data_Sales và DataFolder",
       "B4_<HoTen>.xlsx · query Sales, bước Source", "query Sales, bước Source (slide 22)")]),
    ("22–23", "Sales 1–6/17 · Combine tự sinh",
     ["Bấm lần lượt Source → Filtered Hidden Files1 → Invoke Custom Function1 → Renamed Columns1 → Removed Other Columns1 → Expanded Table Column1 "
      "(6/17: nối dọc 4 file).",
      "Sau Expanded Table Column1, Combine còn tự thêm một bước Changed Type (đoán kiểu theo máy): bấm X xóa nó."],
     f"Bấm Expanded Table Column1 → Transform → Count Rows = {vn(RAW4)} dòng thô ({' + '.join(vn(F[f]['raw']) for f in ('Sales_2024.csv', 'Sales_2025-01.csv', 'Sales_2025-02.csv', 'Sales_2025-03.csv'))}); xóa bước đếm.",
     [("C10_expanded_table.png", "Query Sales, bước Expanded Table Column1 đang chọn: cột Source.Name, thanh công thức Table.ExpandTableColumn; khung Queries bên trái thấy DataFolder và nhóm Transform File from Data_Sales",
       "Practice/B4_MCI_Mart_Answer.xlsx · Launch Power Query Editor → query Sales → bước Expanded Table Column1", "query Sales, 6/17 Expanded Table Column1")]),
    ("23", "Sales 7/17 · Removed Columns: bỏ Source.Name",
     ["Chuột phải cột Source.Name → Remove. Dữ liệu đã có Store_Code nên không cần tên file "
      "(bài về nhà thì ngược lại: giữ Source.Name để tách mã cửa hàng)."],
     "Applied Steps có bước Removed Columns ngay sau Expanded Table Column1.",
     [("C11_removed_source_name.png", "Query Sales, bước Removed Columns", "B4_<HoTen>.xlsx · query Sales",
       "query Sales, 7/17 Removed Columns (Applied Steps đủ 17 bước của phiếu lý lịch slide 23)")]),
    ("23", "Sales 8/17 · Trimmed Text: Store_Code",
     ["Chuột phải cột Store_Code → Transform → Trim. Bước này đồng thời đặt kiểu Text cho Store_Code, "
      "nên ở 11/17 Changed Type không đổi kiểu Store_Code nữa."],
     "View → Column profile (entire data set): Store_Code còn đúng 12 giá trị (trước Trim mỗi file 2025 có 25 mã dính dấu cách).",
     [("S13a_trim.png", "", "", "cùng thao tác Trim trên query tập Sales_T1 (slide 13): Distinct 12")]),
    ("23", "Sales 9–10/17 · Using Locale: Order_Date và Unit_Price",
     ["Chuột phải Order_Date → Change Type → Using Locale → Data Type: Date, Locale: Vietnamese (Vietnam) → OK (9/17 Changed Type with Locale).",
      "Chuột phải Unit_Price → Change Type → Using Locale → Whole Number, Vietnamese (Vietnam) → OK (10/17 Changed Type with Locale1)."],
     "Order_Date 100% Valid, đúng ngày/tháng; Unit_Price \"19.000\" thành 19000.",
     [("C13_locale_date.png", "Query Sales, bước Changed Type with Locale: Order_Date kiểu Date", "B4_<HoTen>.xlsx · query Sales",
       "query Sales, 9/17 Changed Type with Locale (Order_Date, vi-VN)")]),
    ("23", "Sales 11/17 · Changed Type: các cột còn lại",
     ["Chọn Line_No, giữ Ctrl chọn Quantity → chuột phải → Change Type → Whole Number.",
      "Chọn Order_ID, Customer_ID, Product_Code → Change Type → Text. Không chọn Store_Code: cột này đã là Text từ 8/17 Trimmed Text."],
     "Applied Steps có một bước Changed Type duy nhất sau Changed Type with Locale1 (thao tác đổi kiểu liền nhau gộp vào một bước).",
     [("C14_changed_type.png", "Query Sales, bước Changed Type", "B4_<HoTen>.xlsx · query Sales",
       "query Sales, 11/17 Changed Type: Customer_ID, Product_Code kiểu Text; Quantity, Unit_Price kiểu số")]),
    ("23", "Sales 12/17 · Removed Duplicates",
     ["Bấm vào bảng xem trước, Ctrl+A chọn mọi cột → Home → Remove Rows → Remove Duplicates."],
     "Bỏ đúng 3 dòng trùng (1 dòng mỗi file 2025). Con số chốt đếm ở bước 18.",
     []),
    ("19, 23", "Sales 13/17 · Added Custom: Revenue",
     ["Add Column → Custom Column: New column name Revenue, công thức [Quantity] * [Unit_Price], Data type Whole Number → OK "
      "(đúng bước các bạn đã làm trên Sales_T1 ở slide 19)."],
     "Cột Revenue = Quantity × Unit_Price trên từng dòng; file CSV gốc không có cột này.",
     [("C16_revenue.png", "Query Sales, cột Quantity, Unit_Price, Revenue", "B4_<HoTen>.xlsx · query Sales",
       "query Sales, 13/17 Added Custom: Revenue = Quantity × Unit_Price")]),
    ("23", "Sales 14–17/17 · Nam, Thang",
     ["Chọn Order_Date → Add Column → Date → Year → Year (14/17 Inserted Year); đổi tên cột Year thành Nam (15/17 Renamed Columns).",
      "Chọn Order_Date → Add Column → Date → Month → Month (16/17 Inserted Month); đổi tên Month thành Thang (17/17 Renamed Columns2)."],
     "Applied Steps đủ 17 bước, bước cuối Renamed Columns2: đối chiếu phiếu lý lịch slide 23. Nam, Thang là Whole Number.",
     [("C17_nam_thang.png", "Cột Nam, Thang", "B4_<HoTen>.xlsx · sheet Sales_PQ",
       "cột Nam, Thang của bảng Sales (chụp trên sheet Sales_PQ sau bước 20)")]),
    ("23", "Đối soát ngay trong Power Query",
     ["Bấm bước Renamed Columns2 → Transform → Count Rows → đọc số → bấm X xóa bước Counted Rows.",
      "Chọn cột Revenue → Transform → Statistics → Sum → đọc tổng → xóa bước Calculated Sum. Ghi hai con số này lại."],
     f"{BEFORE}. Sau 6/17 là {vn(RAW4)} dòng thô; 12/17 Removed Duplicates bỏ đúng 3 dòng.",
     [("C18a_count_rows.png", "Thanh công thức Table.RowCount, kết quả 28328", "B4_<HoTen>.xlsx · query Sales", "query Sales: Count Rows"),
      ("C18b_sum_revenue.png", "Thanh công thức List.Sum, kết quả 4139884500", "B4_<HoTen>.xlsx · query Sales", "query Sales: Statistics → Sum của Revenue")]),
    ("27", "Calendar",
     ["Home → New Source → Other Sources → Blank Query; đổi tên Calendar. Thanh công thức: = List.Dates(#date(2024,1,1), 731, #duration(1,0,0,0)) → Enter.",
      "Transform → To Table → OK; đổi tên Column1 thành Date, kiểu Date. Chọn Date → Add Column → Date → Year (Nam), Month (Thang), "
      "Quarter → Quarter of Year (Quy), Day → Name of Day (Thu)."],
     f"Count Rows = {M['calendar_rows']} ngày liên tục, {M['calendar_start']}–{M['calendar_end']}; xóa bước đếm.",
     [("S27_calendar.png", "", "", "query Calendar (slide 27)")]),
    ("29", "Dọn query tập, Load từng bảng",
     ["Khung Queries: chuột phải DoiSoat_T1 → Delete, rồi Sales_T1 → Delete (xóa query phụ thuộc trước). Sales_T1 (2) và Sales_Merge_Demo đã xóa ngay ở slide 15 và 24.",
      "Home → Close & Load ▾ → Close & Load To… → Only Create Connection → OK.",
      "Data → Queries & Connections: chuột phải Sales → Load To… → Table, New worksheet, tick Add this data to the Data Model → OK; đổi tên sheet mới thành Sales_PQ.",
      "Product, Store, Customer, Target, Calendar: Load To… → Only Create Connection, tick Add this data to the Data Model → OK. Không Merge vào Sales."],
     f"Queries & Connections: DataFolder, 6 query Sales, Product, Store, Customer, Target, Calendar và nhóm trợ giúp; dưới Sales ghi {vn(M['q_rows']).replace('.', ',')} rows loaded.",
     [("S29_queries_pane.png", "Khung Queries & Connections: DataFolder, 6 query, nhóm Transform File from Data_Sales; 28,328 rows loaded dưới Sales",
       "B4_<HoTen>.xlsx hoặc Demo/B4_Demo_Refresh.xlsx · Data → Queries & Connections", "Data → Queries & Connections (slide 29)")]),
    ("29", "Tắt refresh chạy nền của Sales",
     ["Queries & Connections → chuột phải Sales → Properties → bỏ tick Enable background refresh → OK. "
      "Refresh All sẽ chạy xong query rồi mới cập nhật Pivot."],
     "Ô Enable background refresh để trống; Refresh this connection on Refresh All vẫn tick.",
     [("C21_background_refresh.png", "Hộp Query Properties của Sales", "B4_<HoTen>.xlsx · Queries & Connections → Sales → Properties",
       "Query Properties của Sales, Enable background refresh bỏ tick")]),
    ("30", "Dựng PV_Refresh trên bảng Sales",
     ["Sheet Sales_PQ: bấm một ô trong bảng Sales → Insert → PivotTable (Table/Range: Sales) → New Worksheet → OK; đổi tên sheet thành PV_Refresh.",
      "Rows: Nam, Thang · Filters: Store_Code · Values: Order_ID (Count, Custom Name So_dong), Revenue (Sum, Custom Name Doanh_thu).",
      "Pivot mới đọc bảng Sales sau 17 bước; các Pivot cũ của Buổi 3 đọc tblSales nên không đổi khi Refresh."],
     f"Grand Total {BEFORE}, khớp bước 18. Ngăn PivotTable Fields có Revenue (13/17), Nam, Thang (14–17/17); bộ lọc Store_Code có 12 mã (8/17).",
     [("C22a_pv_refresh.png", "Sheet PV_Refresh trước tháng 4", "B4_<HoTen>.xlsx · sheet PV_Refresh", "sheet PV_Refresh, Grand Total trước khi thả tháng 4"),
      ("C22b_pv_fields.png", "Ngăn PivotTable Fields của PV_Refresh", "B4_<HoTen>.xlsx · sheet PV_Refresh", "ngăn PivotTable Fields: Filters Store_Code, Rows Nam, Thang, Values So_dong, Doanh_thu")]),
    ("31", "Thực hành 1, bước 1: ghi số trước Refresh",
     ["Bỏ mọi bộ lọc trên PV_Refresh. Ghi Grand Total vào ô trống cạnh Pivot (cột G:H): Chỉ tiêu · Trước Refresh."],
     BEFORE + ".",
     [("C23_truoc_refresh.png", "PV_Refresh và bảng ghi số trước Refresh", "B4_<HoTen>.xlsx · sheet PV_Refresh", "sheet PV_Refresh, cột G:H ghi số trước Refresh")]),
    ("31", "Thực hành 1, bước 2–4: thả tháng 4, Refresh All",
     ["Copy Practice/New_Month/Sales_2025-04.csv vào đúng thư mục Practice/Data_Sales/ (thư mục mà DataFolder & \"Data_Sales\" trỏ tới).",
      "Data → Refresh All (Ctrl+Alt+F5). Không mở Query Editor, không sửa bước nào: file tháng 4 chạy qua đủ 17 bước của query Sales."],
     f"{AFTER}; dòng 2025 · 4: {APR_TXT}.",
     [("C24_sau_refresh.png", "PV_Refresh sau Refresh All, có dòng 2025 · 4", "B4_<HoTen>.xlsx · sheet PV_Refresh", "sheet PV_Refresh sau Refresh All: thêm dòng 2025 · 4")]),
    ("32", "Thực hành 2: đối soát và lưu",
     ["Ghi thêm cột Sau Refresh và Tăng thêm cạnh PV_Refresh. Bộ lọc Store_Code chọn ST12: dòng đầu tiên là 2024 · 6 (cửa hàng khai trương 01/06/2024), rồi bỏ lọc. Lưu B4_<HoTen>.xlsx.",
      "Số khác? Kiểm tra theo thứ tự: file tháng 4 đã chép đúng Practice/Data_Sales/ chưa (bước 24) · DataFolder trỏ đúng thư mục Practice chưa (bước 6) · "
      "đã bỏ tick Enable background refresh chưa (bước 21) · Applied Steps của Sales có đủ 17 bước như bước 10–17 của checklist không."],
     f"Tăng đúng {APR_TXT}. Đối chiếu Practice/B4_MCI_Mart_Answer.xlsx, sheet Kiem_tra_B4.",
     [("C25_doi_soat.png", "Bảng trước / sau / tăng thêm cạnh PV_Refresh", "B4_<HoTen>.xlsx · sheet PV_Refresh", "sheet PV_Refresh, bảng đối soát trước / sau Refresh")]),
]
assert len(STEPS) == 25, len(STEPS)

# ---------------------------------------------------------------- tài liệu ---
d = base_doc()
rich(d, [("MCI – MAGIC CODE INSTITUTE", {"bold": True, "color": GREY, "size": 9})])
d.add_heading("Buổi 4 · Checklist Thực hành 1 (có ảnh)", level=1)
rich(d, [("Checklist này đi lại cả chặng của Buổi 4 trên file B4_<HoTen>.xlsx của bạn, từ file khởi đầu (slide 3) tới đối soát sau khi thả "
          "file tháng 4 (slide 32), thành 25 bước theo đúng thứ tự trên lớp. Mỗi bước ghi slide, thao tác và con số tự kiểm. Bước 10–17 là "
          "phiếu lý lịch 17 Applied Steps của query Sales ở slide 23, ghi dạng 7/17 (bước thứ 7 trong 17 bước). Dùng khi Refresh ra số khác: dò từ bước 25 ngược lên tới bước đầu tiên có "
          "số không khớp.", {"italic": True, "color": GREY})], keep=False)
box(d, "Bị tụt lại hoặc file bị lỗi trước Thực hành 1?",
    ["Nhờ trợ giảng chép file Demo/B4_Demo_Refresh_HocVien.xlsx: bản học viên của file demo giảng viên dùng trên màn hình ở slide 30–31, ở đúng trạng thái "
     f"sau bước 22 của checklist này (đủ query, PV_Refresh {BEFORE}, chưa có tháng 4).",
     "1. File → Save As → B4_<HoTen>.xlsx (dùng thay file cũ).",
     "2. Sheet Huong_dan, dòng \"Trước khi làm\": sửa DataFolder về thư mục Practice trên máy bạn (như bước 6), rồi Data → Refresh All. "
     "Bảng tự kiểm phải ghi \"Chưa có tháng 4\".",
     "3. Làm tiếp từ bước 23 cùng cả lớp."])

for i, (slide, title, todo, check, imgs) in enumerate(STEPS, 1):
    h = d.add_heading(f"☐ Bước {i:02d} · Slide {slide} · {title}", level=2); h.paragraph_format.keep_with_next = True
    for t in todo:
        rich(d, [("-  ", {"bold": True, "color": NAVY}), (t, {})], indent=0.3)
    rich(d, [("Tự kiểm: ", {"bold": True, "color": RED}), (check, {"bold": True})], keep=bool(imgs))
    for img, what, where, cap in imgs:
        figure(img, what, where, cap)
    d.paragraphs[-1].paragraph_format.keep_with_next = False

os.makedirs(OUT, exist_ok=True)
d.save(f"{OUT}/B4_Checklist_ThucHanh1.docx")
print(f"ok: {OUT}/B4_Checklist_ThucHanh1.docx;", f"còn {len(MISSING)} khung [CHỤP] chưa có ảnh:" if MISSING else "đủ ảnh.", " ".join(MISSING))
