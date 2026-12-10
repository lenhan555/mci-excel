"""Build instructor demo files (thư mục Demo/ của từng buổi) from the course files already built.

Mỗi demo "(→ demo …)" trong Slide_Script_B<n>.md phải có file demo tương ứng (xem CLAUDE.md ở gốc dự án).
Script chỉ đọc file đã có (Answer, Dirty, MCI_Mart_Master), không cần thư mục build/.
"""
import os
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter
from guide_table import guide_table

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
B1 = f"{ROOT}/1_Sessions/B1_Nen_tang_Excel_Du_lieu"
B1_DEMO = f"{B1}/Demo"
MASTER = f"{ROOT}/2_Dataset/MCI_Mart_Master.xlsx"
os.makedirs(B1_DEMO, exist_ok=True)

F = "Arial"
HDR_FONT = Font(name=F, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="203864")
TITLE = Font(name=F, size=14, bold=True, color="203864")
BODY = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
INPUT = Font(name=F, size=10, color="0000FF")
NOTE = Font(name=F, size=10, italic=True, color="585858")
DATE_FMT = "dd/mm/yyyy"
NUM_FMT = "#,##0"
PCT_FMT = "0.0%"
TODO_FILL = PatternFill("solid", fgColor="E2EFDA")   # ô để trống cho học viên tự viết công thức trong buổi (CLAUDE.md)

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def header(ws, row, labels):
    for j, h in enumerate(labels, start=1):
        c = ws.cell(row=row, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL

def guide(ws, title, steps):
    """Sheet hướng dẫn cho giảng viên: tiêu đề + các bước theo slide."""
    ws["A1"] = title; ws["A1"].font = TITLE
    header(ws, 3, ["Slide", "Thao tác", "Kết quả mong đợi"])
    for i, (slide, action, result) in enumerate(steps, start=4):
        for j, v in enumerate((slide, action, result), start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = BODY
            c.alignment = Alignment(wrap_text=True, vertical="top")
    set_widths(ws, [8, 70, 45])

def save_both(wb, name, work_sheet, hv_replace=(), blank=()):
    """Lưu 2 bản: bản giảng viên (đủ công thức; mở ra là sheet làm việc, Huong_dan để cuối, tránh chiếu lên màn hình)
    và bản học viên `_HocVien` (Huong_dan đứng đầu; bỏ các câu chỉ dành cho giảng viên).
    blank = [(sheet Demo_*, "C2:C4"), ...]: vùng công thức để trống (nền xanh nhạt) ở bản _HocVien, học viên tự viết trong lớp."""
    g = wb["Huong_dan"]
    wb.move_sheet(g, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Huong_dan"))
    wb.active = wb.sheetnames.index(work_sheet)
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == work_sheet
    if blank:
        g["A2"] = "Bản giảng viên: công thức đã có sẵn để chiếu kết quả. Khi làm mẫu, xóa vùng ô cần viết rồi gõ lại theo cột Thao tác."
        g["A2"].font = NOTE
    wb.save(f"{B1_DEMO}/{name}.xlsx")
    for sh, rng in blank:
        for row in wb[sh][rng]:
            for c in row:
                assert isinstance(c.value, str) and c.value.startswith("="), (name, sh, c.coordinate, c.value)
                c.value = None; c.fill = TODO_FILL
    if blank:
        g["A2"] = "Các ô nền xanh nhạt đang để trống: bạn tự viết công thức vào đó trong buổi học, theo các bước bên dưới."
    g["A1"] = g["A1"].value.replace("DEMO B1", "VÍ DỤ B1")
    renames = {ws.title: "Vi_du_" + ws.title[len("Demo_"):] for ws in wb.worksheets if ws.title.startswith("Demo_")}
    for row in g.iter_rows(min_row=4):
        for c in row:
            if isinstance(c.value, str):
                for a, b in list(hv_replace) + list(renames.items()): c.value = c.value.replace(a, b)
    for ws in wb.worksheets:
        if ws.title in renames: ws.title = renames[ws.title]
    wb.move_sheet(g, offset=-wb.sheetnames.index("Huong_dan"))
    wb.active = 0
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == "Huong_dan"
    wb.save(f"{B1_DEMO}/{name}_HocVien.xlsx")

# Dữ liệu gốc: sheet Sales của file Answer (cột A:J là giá trị, K:L là công thức)
B1_ANS = os.environ.get("MCI_B1_ANS") or f"{B1}/Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx"
ans = pd.read_excel(B1_ANS, "Sales", usecols="A:J")
stores = pd.read_excel(B1_ANS, "Store")
revenue = ans.Quantity * ans.Unit_Price

# =====================================================================
# B1_Demo_PctShare.xlsx — slide 20 (tham chiếu $), 23 (Trace), 24 (Evaluate Formula, Watch Window)
# Bố cục: tiêu đề cột ở dòng 1, ô tổng ở B5, để công thức =IFERROR(B2/$B$5,0) trong kịch bản dùng được nguyên văn.
# B6, B7 phải để trống: bản sai kéo xuống sẽ chia cho hai ô này và ra #DIV/0!.
# =====================================================================
wb = Workbook(); ws = wb.active; ws.title = "Demo_PctShare"
header(ws, 1, ["Miền", "Doanh thu (VNĐ)", "% sai (không $)", "% đúng (có $)", "IFERROR (slide 24)"])
by_region = revenue.groupby(ans.Region).sum()
for k, reg in enumerate(["Bắc", "Trung", "Nam"], start=2):
    ws.cell(row=k, column=1, value=reg).font = BODY
    c = ws.cell(row=k, column=2, value=int(by_region[reg])); c.font = INPUT; c.number_format = NUM_FMT
    c = ws.cell(row=k, column=3, value=f"=B{k}/B{k + 3}"); c.font = BODY; c.number_format = PCT_FMT
    c = ws.cell(row=k, column=4, value=f"=B{k}/$B$5"); c.font = BODY; c.number_format = PCT_FMT
ws["E2"] = "=IFERROR(B2/$B$5,0)"; ws["E2"].font = BODY; ws["E2"].number_format = PCT_FMT
ws["A5"] = "Tổng"; ws["B5"] = "=SUM(B2:B4)"; ws["D5"] = "=SUM(D2:D4)"
for a in ("A5", "B5", "D5"): ws[a].font = BOLD
ws["B5"].number_format = NUM_FMT; ws["D5"].number_format = PCT_FMT
set_widths(ws, [10, 18, 16, 16, 18])
ws.sheet_view.zoomScale = 160

g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B1 — % ĐÓNG GÓP THEO MIỀN (slide 20, 23, 24)", [
    ("Tham chiếu tuyệt đối $ (slide 20)", [
        ("% sai: không khóa ô tổng",
         "Sheet Demo_PctShare: gõ C2 =B2/B5, kéo xuống C4. Đứng ở C3, nhấn F2 để xem mẫu số.",
         "C2 ra 34,4%; C3, C4 ra #DIV/0!. F2 cho thấy mẫu số trôi xuống B6 (ô trống).",
         "Mẫu số của C3 là B6, của C4 là B7: cả hai đều trống."),
        ("% đúng: khóa ô tổng bằng $",
         "Sửa C2 thành =B2/$B$5 (đặt con trỏ vào B5 trong công thức, nhấn F4), kéo lại xuống C4. Gõ D2 =B2/$B$5, kéo xuống D4.",
         "C và D cùng ra 34,4% · 20,2% · 45,4%; D5 = 100%.",
         "Cộng ba ô D2:D4 phải ra 100%; không còn #DIV/0!."),
    ]),
    ("Trace Precedents / Dependents (slide 23)", [
        ("Trace Precedents",
         "Chọn D2 → Formulas → Trace Precedents.",
         "Mũi tên từ B2 và B5 tới D2.",
         "Đúng 2 ô nguồn: tử số B2 và mẫu số B5."),
        ("Trace Dependents",
         "Chọn B5 → Formulas → Trace Dependents. Xong bấm Remove Arrows.",
         "Mũi tên từ B5 tới C2, D2:D4 (và E2 nếu đã có). C3, C4 không có mũi tên vì công thức đã trượt sang B6, B7: đúng lỗi thiếu $. Nếu đã sửa cột C ở bước 1.2 thì có thêm C3, C4.",
         "Sau Remove Arrows không còn mũi tên nào trên sheet."),
    ]),
    ("Evaluate Formula và Watch Window (slide 24)", [
        ("IFERROR và Evaluate Formula",
         "Gõ E2 =IFERROR(B2/$B$5,0). Chọn E2 → Formulas → Evaluate Formula → bấm Evaluate từng bước.",
         "B2/$B$5 → 0,344… → IFERROR trả về 0,344…",
         "E2 bằng D2 (34,4%)."),
        ("Watch Window",
         "Formulas → Watch Window → Add Watch → chọn B5. Sửa B3 thành 0 để thấy tổng đổi, rồi Ctrl+Z.",
         "Watch Window hiện B5 = 941.454.000 và đổi ngay khi sửa B3.",
         "Sau Ctrl+Z, B5 về lại 941.454.000."),
    ]),
])
save_both(wb, "B1_Demo_PctShare", "Demo_PctShare",
          blank=[("Demo_PctShare", "C2:D4"), ("Demo_PctShare", "E2:E2")])

# =====================================================================
# B1_Demo_Table_Validation.xlsx — slide 30 (Ctrl+T, tự mở rộng), 33 (Data Validation; nút lọc tìm ô sai có sẵn; COUNTIF)
# Sheet Sales: dữ liệu đã tidy nhưng CHƯA là Table, chưa có Validation, còn giữ 5 ô sai của file Dirty
# (3 ô ST3, 2 ô Quantity âm): Validation không báo ô sai có sẵn, nên tìm bằng nút lọc và đếm lại bằng COUNTIF.
# =====================================================================
dirty_ws = load_workbook(f"{B1}/Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx", read_only=True).active
bad = {}
for r in dirty_ws.iter_rows(min_row=6, values_only=True):
    oid, line, store, qty = r[1], r[2], r[4], r[8]
    if store == "ST3": bad[(oid, line)] = ("Store_Code", "ST3")
    elif isinstance(qty, (int, float)) and qty < 0: bad[(oid, line)] = ("Quantity", qty)
demo = ans.copy()
for (oid, line), (col, val) in bad.items():
    demo.loc[(demo.Order_ID == oid) & (demo.Line_No == line), col] = val
assert len(bad) == 5, bad

wb = Workbook(); g = wb.active; g.title = "Huong_dan"
ws = wb.create_sheet("Sales")
cols = list(demo.columns)
header(ws, 1, cols)
for i, row in enumerate(demo.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        if isinstance(v, pd.Timestamp): v = v.to_pydatetime()
        elif hasattr(v, "item"): v = v.item()
        c = ws.cell(row=i, column=j, value=v); c.font = BODY
        if cols[j - 1] == "Order_Date": c.number_format = DATE_FMT
        if cols[j - 1] == "Unit_Price": c.number_format = NUM_FMT
ws.freeze_panes = "A2"
set_widths(ws, [9, 15, 7, 12, 10, 11, 11, 40, 9, 11])

s = wb.create_sheet("Store")
header(s, 1, list(stores.columns))
for i, row in enumerate(stores.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        if isinstance(v, pd.Timestamp): v = v.to_pydatetime()
        c = s.cell(row=i, column=j, value=v); c.font = BODY
        if j == 6: c.number_format = DATE_FMT
set_widths(s, [11, 24, 13, 9, 11, 12])

# Vài dòng tháng 4/2025 (thật, từ MCI_Mart_Master) để dán ngay dưới bảng khi demo Table tự mở rộng
m_sales = pd.read_excel(MASTER, "Sales")
m_prod = pd.read_excel(MASTER, "Product").set_index("Product_Code")["Product_Name"]
new = m_sales[m_sales.Order_ID.str.startswith("HD2504")].head(5).copy()
new["Region"] = new.Store_Code.map(stores.set_index("Store_Code")["Region"])
new["Product_Name"] = new.Product_Code.map(m_prod)
new = new[cols]
t = wb.create_sheet("Them_dong")
header(t, 1, cols)
for i, row in enumerate(new.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        if isinstance(v, pd.Timestamp): v = v.to_pydatetime()
        elif hasattr(v, "item"): v = v.item()
        c = t.cell(row=i, column=j, value=v); c.font = BODY
        if cols[j - 1] == "Order_Date": c.number_format = DATE_FMT
        if cols[j - 1] == "Unit_Price": c.number_format = NUM_FMT
set_widths(t, [9, 15, 7, 12, 10, 11, 11, 40, 9, 11])

n = len(demo)
guide_table(g, "DEMO B1 — EXCEL TABLE & DATA VALIDATION (slide 30, 33)", [
    ("Excel Table tự mở rộng (slide 30)", [
        ("Chuyển vùng thành Table",
         "Sheet Sales: đứng trong vùng dữ liệu → Ctrl + T → tick My table has headers → OK. Table Design → Table Name = tblSales.",
         f"Table {n:,} dòng".replace(",", ".") + ", tên tblSales.",
         f"Gõ tblSales vào Name Box: Excel chọn đúng vùng A1:J{n + 1}."),
        ("Cột Revenue tự điền",
         "Gõ Revenue ở K1; K2: =[@Quantity]*[@Unit_Price] → Enter.",
         "Cả cột Revenue tự điền, không cần kéo.",
         "Dòng cuối của cột K cũng có công thức; không có ô trống."),
        ("Dán thêm dòng dưới bảng",
         f"Sheet Them_dong: copy A2:J6 → dán vào A{n + 2} của sheet Sales (ngay dưới bảng).",
         "5 dòng tháng 4 tự thuộc về tblSales; Revenue tự tính.",
         f"Table có {n + 5:,} dòng".replace(",", ".") + "; Revenue của 5 dòng mới không trống."),
    ]),
    ("Data Validation (slide 33)", [
        ("Danh sách mã cửa hàng",
         "Chọn cột Store_Code (E2:E…) → Data → Data Validation → List, Source = =Store!$A$2:$A$13; tab Error Alert: viết thông báo tiếng Việt.",
         "Chọn ô Store_Code hiện mũi tên thả xuống 12 mã cửa hàng.",
         "Gõ thử ST99: bị chặn, hiện thông báo tiếng Việt."),
        ("Số lượng là số nguyên dương",
         "Chọn cột Quantity (I2:I…) → Data Validation → Whole number, greater than 0.",
         "Quantity chỉ nhận số nguyên lớn hơn 0.",
         "Gõ thử -1 và 1,5: cả hai đều bị chặn."),
    ]),
    ("Tìm ô sai có sẵn bằng nút lọc, đếm lại bằng COUNTIF (slide 33)", [
        ("Đếm ô sai trước khi sửa",
         'Ô N2 gõ =COUNTIF(tblSales[Store_Code],"ST3"); ô N3 gõ =COUNTIF(tblSales[Quantity],"<=0"). Cột L, M để trống, để Table không nuốt hai ô này.',
         "N2 = 3, N3 = 2: Validation vừa đặt không báo gì về 5 ô này, vì nó chỉ chặn dữ liệu nhập mới.",
         "Hai ô đếm ra đúng 3 và 2."),
        ("Lọc Store_Code lạ",
         "Bấm nút lọc ở tiêu đề Store_Code (Alt, A, T nếu chưa có nút lọc), bỏ chọn Select All, tick ST3 → OK. Sửa 3 ô thành ST03, rồi Clear Filter.",
         "3 dòng ST3, cả ba thuộc Miền Bắc; ST03 là Hải Phòng, cũng ở Miền Bắc.",
         "N2 về 0."),
        ("Lọc Quantity ≤ 0",
         "Nút lọc ở tiêu đề Quantity → Number Filters → Less Than Or Equal To → gõ 0 → OK. Sửa 2 ô âm thành số dương (-1 thành 1, -2 thành 2), rồi Clear Filter.",
         "2 dòng có Quantity âm.",
         "N3 về 0."),
    ]),
])
save_both(wb, "B1_Demo_Table_Validation", "Sales")
print("ok", sorted(bad.items()))
