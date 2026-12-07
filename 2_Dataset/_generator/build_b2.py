"""Dựng file Excel của Buổi 2 (Hàm và KPI): đáp án thực hành, file demo (bản giảng viên + _HocVien), bài tập về nhà.

Chỉ đọc file đã có: MCI_Mart_Master.xlsx và B1_MCI_Mart_Q1_2025_Answer.xlsx (file khởi đầu B2). Không cần thư mục build/.
Mọi số liệu tính từ dataset; con số dùng trong kịch bản in ra cuối script (và lưu vào build_b2_meta.json cạnh script).

    python _generator/build_b2.py
"""
import json, os, random, sys
import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
MASTER = f"{ROOT}/2_Dataset/MCI_Mart_Master.xlsx"
B1_ANS = os.environ.get("MCI_B1_ANS") or f"{ROOT}/1_Sessions/B1_Nen_tang_Excel_Du_lieu/Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx"
B2 = f"{ROOT}/1_Sessions/B2_Ham_va_KPI"
PRACTICE, DEMO, HW = f"{B2}/Practice", f"{B2}/Demo", f"{B2}/Homework"

# --demo-only [Ten ...]: chỉ ghi file Demo (lọc theo tên chứa Ten), bỏ qua Practice/Homework để không đè file Answer.
if "--demo-only" in sys.argv:
    _names = [x for x in sys.argv[sys.argv.index("--demo-only") + 1:] if not x.startswith("--")]
    _save = Workbook.save
    def _only_demo(self, path, *a, **k):
        p = str(path).replace("\\", "/")
        if "/Demo/" in p and (not _names or any(n in p for n in _names)): _save(self, path, *a, **k)
    Workbook.save = _only_demo
# --de-only: chỉ ghi file đề bài tập về nhà (sheet De_bai đổi chữ), không đè Practice, Demo, _Answer.
# MCI_DE_OUT=<đường dẫn>: ghi file đề ra chỗ khác để xem trước.
# --hw-only: chỉ ghi hai file bài tập về nhà (đề và _Answer), không đè Practice, Demo.
if "--de-only" in sys.argv or "--hw-only" in sys.argv:
    _save0 = Workbook.save
    _keep = ["/Homework/B2_BTVN_MCI_Mart_T4_2025.xlsx"] + (["/Homework/B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx"] if "--hw-only" in sys.argv else [])
    def _only_de(self, path, *a, **k):
        p_ = str(path).replace("\\", "/")
        if any(p_.endswith(x) for x in _keep):
            _save0(self, (os.environ.get("MCI_DE_OUT") if p_.endswith(_keep[0]) else None) or path, *a, **k)
    Workbook.save = _only_de
for d in (PRACTICE, DEMO, HW): os.makedirs(d, exist_ok=True)

F = "Arial"
HDR_FONT = Font(name=F, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="203864")
TITLE = Font(name=F, size=14, bold=True, color="203864")
BODY = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
INPUT = Font(name=F, size=10, color="0000FF")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
NOTE = Font(name=F, size=10, italic=True, color="585858")
DATE_FMT, NUM_FMT, PCT_FMT = "dd/mm/yyyy", "#,##0", "0.0%"
MONTH_FMT = '"Tháng "0'
vn = lambda x: f"{x:,.0f}".replace(",", ".")
pct = lambda x, d=1: f"{x * 100:.{d}f}%".replace(".", ",")

def set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

def header(ws, row, labels, col=1):
    for j, h in enumerate(labels, start=col):
        c = ws.cell(row=row, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL

def py(v):
    if isinstance(v, pd.Timestamp): return v.to_pydatetime()
    if isinstance(v, float) and np.isnan(v): return None
    return v.item() if hasattr(v, "item") else v

def write_rows(ws, df, start_row=2, formats=None, font=BODY):
    for i, row in enumerate(df.itertuples(index=False), start=start_row):
        for j, v in enumerate(row, start=1):
            c = ws.cell(row=i, column=j, value=py(v)); c.font = font
            if formats and df.columns[j - 1] in formats: c.number_format = formats[df.columns[j - 1]]

def add_table(ws, name, ncols, nrows, start_row=1):
    t = Table(displayName=name, ref=f"A{start_row}:{get_column_letter(ncols)}{start_row + nrows}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)

def table_df(ws, df, name, formats=None, widths=None):
    header(ws, 1, list(df.columns)); write_rows(ws, df, 2, formats)
    add_table(ws, name, len(df.columns), len(df)); ws.freeze_panes = "A2"
    if widths: set_widths(ws, widths)

from guide_table import guide_table
from pivot_xml import dynamic_array   # IFS: tránh Excel hiện =@IFS

def guide(ws, title, steps):
    ws["A1"] = title; ws["A1"].font = TITLE
    header(ws, 3, ["Slide", "Thao tác", "Kết quả mong đợi"])
    for i, (slide, action, result) in enumerate(steps, start=4):
        for j, v in enumerate((slide, action, result), start=1):
            c = ws.cell(row=i, column=j, value=v); c.font = BODY
            c.alignment = Alignment(wrap_text=True, vertical="top")
    set_widths(ws, [8, 72, 50])

FORBIDDEN_HV = ("trước lớp", "cho lớp", "giảng viên", "demo", "Demo_")

TODO_FILL = PatternFill("solid", fgColor="E2EFDA")   # ô để trống cho học viên tự viết công thức trong buổi

def save_both(wb, name, work_sheet, blank=()):
    """Bản giảng viên: còn đủ công thức, mở ra ở sheet làm việc, Huong_dan để cuối. Bản _HocVien: Huong_dan đứng đầu,
    tiêu đề VÍ DỤ, sheet Demo_* đổi thành Vi_du_*, không còn chữ dành cho giảng viên (kiểm tra bằng assert).
    blank = [(tên sheet Demo_*, "G2:L43"), ...]: các vùng công thức bị xóa trống (nền xanh nhạt) ở bản _HocVien,
    để học viên tự viết trong lớp. Ô tính kiểm (COUNTIF, tổng, đối soát) giữ nguyên để học viên tự đối chiếu."""
    g = wb["Huong_dan"]
    wb.move_sheet(g, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Huong_dan"))
    wb.active = wb.sheetnames.index(work_sheet)
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == work_sheet
    if blank:
        g["A2"] = "Bản giảng viên: công thức đã có sẵn để chiếu kết quả. Khi làm mẫu, xóa vùng ô cần viết rồi gõ lại theo cột Thao tác."
        g["A2"].font = NOTE
    wb.save(f"{DEMO}/{name}.xlsx"); dynamic_array(f"{DEMO}/{name}.xlsx")
    for sh, rng in blank:
        for row in wb[sh][rng]:
            for c in row:
                assert isinstance(c.value, str) and c.value.startswith("="), (name, sh, c.coordinate, c.value)
                c.value = None; c.fill = TODO_FILL
    if blank:
        g["A2"] = "Các ô nền xanh nhạt đang để trống: bạn tự viết công thức vào đó trong buổi học, theo các bước bên dưới."
        g["A2"].font = NOTE
    g["A1"] = g["A1"].value.replace("DEMO B2", "VÍ DỤ B2")
    renames = {ws.title: "Vi_du_" + ws.title[5:] for ws in wb.worksheets if ws.title.startswith("Demo_")}
    for ws in wb.worksheets:
        if ws.title in renames: ws.title = renames[ws.title]
    for ws in wb.worksheets:                      # công thức trỏ sang sheet vừa đổi tên (openpyxl không tự cập nhật)
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    for a, b in renames.items(): c.value = c.value.replace(a + "!", b + "!")
    for row in g.iter_rows(min_row=4):
        for c in row:
            if isinstance(c.value, str):
                for a, b in renames.items(): c.value = c.value.replace(a, b)
                low = c.value.lower()
                assert not any(w.lower() in low for w in FORBIDDEN_HV), (name, c.value)
    wb.move_sheet(g, offset=-wb.sheetnames.index("Huong_dan"))
    wb.active = 0
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == "Huong_dan"
    wb.save(f"{DEMO}/{name}_HocVien.xlsx"); dynamic_array(f"{DEMO}/{name}_HocVien.xlsx")

# ---------------------------------------------------------------------
# Dữ liệu
# ---------------------------------------------------------------------
products = pd.read_excel(MASTER, "Product")
stores = pd.read_excel(MASTER, "Store")
m_sales = pd.read_excel(MASTER, "Sales")
b1 = pd.read_excel(B1_ANS, "Sales", usecols="A:J")          # Region … Unit_Price (giá trị), đúng thứ tự dòng của file khởi đầu
N = len(b1)
cost = products.set_index("Product_Code")["Unit_Cost"]
cat = products.set_index("Product_Code")["Category"]
q1 = b1.copy()
q1["Revenue"] = q1.Quantity * q1.Unit_Price
q1["Category"] = q1.Product_Code.map(cat)
q1["Unit_Cost"] = q1.Product_Code.map(cost)
q1["COGS"] = q1.Quantity * q1.Unit_Cost
q1["Gross_Margin"] = q1.Revenue - q1.COGS
q1["Thang"] = q1.Order_Date.dt.month
q1["Phan_khuc"] = np.select([q1.Unit_Price >= 100000, q1.Unit_Price >= 30000], ["Cao", "Trung"], "Thấp")
REV, COGS = int(q1.Revenue.sum()), int(q1.COGS.sum())
GM = REV - COGS
ORDERS = int((q1.Line_No == 1).sum())
assert ORDERS == q1.Order_ID.nunique()
REGIONS, MONTHS = ["Bắc", "Trung", "Nam"], [1, 2, 3]
meta = {"q1": {"rows": N, "revenue": REV, "orders": ORDERS, "cogs": COGS, "gm": GM, "gm_pct": GM / REV,
               "aov": REV / ORDERS}}
grid = q1.groupby(["Region", "Thang"]).agg(rev=("Revenue", "sum"), cogs=("COGS", "sum"),
                                           orders=("Line_No", lambda s: int((s == 1).sum())))
meta["q1"]["grid"] = {f"{r}-{m}": {k: float(grid.loc[(r, m), k]) for k in grid.columns} for r in REGIONS for m in MONTHS}
bym = q1.groupby("Thang").agg(rev=("Revenue", "sum"), cogs=("COGS", "sum"), orders=("Line_No", lambda s: int((s == 1).sum())))
meta["q1"]["by_month"] = {int(m): {"rev": int(r.rev), "orders": int(r.orders), "aov": r.rev / r.orders, "gm_pct": 1 - r.cogs / r.rev}
                          for m, r in bym.iterrows()}
byr = q1.groupby("Region").agg(rev=("Revenue", "sum"), cogs=("COGS", "sum"), orders=("Line_No", lambda s: int((s == 1).sum())))
meta["q1"]["by_region"] = {r: {"rev": int(x.rev), "orders": int(x.orders), "aov": x.rev / x.orders, "gm_pct": 1 - x.cogs / x.rev}
                           for r, x in byr.iterrows()}
meta["q1"]["phan_khuc"] = q1.Phan_khuc.value_counts().to_dict()
byc = q1.groupby("Category").agg(rev=("Revenue", "sum"), cogs=("COGS", "sum"))
byc["gm_pct"] = 1 - byc.cogs / byc.rev
meta["q1"]["by_category_gm"] = byc.gm_pct.to_dict()
meta["q1"]["avg_of_category_gm"] = float(byc.gm_pct.mean())
p21 = q1[q1.Product_Code == "P021"]
OLD_COST = 62000
meta["p021"] = {"lines": len(p21), "qty": int(p21.Quantity.sum()), "cost_right": int(cost["P021"]), "cost_old": OLD_COST,
                "cogs_right": int(p21.COGS.sum()), "cogs_wrong": int(p21.Quantity.sum() * OLD_COST),
                "total_cogs_wrong": COGS - int(p21.Quantity.sum() * (cost["P021"] - OLD_COST))}
meta["p021"]["gm_pct_wrong"] = 1 - meta["p021"]["total_cogs_wrong"] / REV

# =====================================================================
# 1) PRACTICE — B2_MCI_Mart_Q1_2025_Answer.xlsx (brick output B2; file khởi đầu B3)
# =====================================================================
wb = Workbook(); ws = wb.active; ws.title = "Sales"
base_cols = ["Region", "Order_ID", "Line_No", "Order_Date", "Store_Code", "Customer_ID", "Product_Code", "Product_Name", "Quantity", "Unit_Price"]
new_cols = ["Revenue", "Pct_Share", "Category", "Unit_Cost", "COGS", "Gross_Margin", "Thang", "Quy", "Thu", "Phan_khuc"]
header(ws, 1, base_cols + new_cols)
TR = lambda c: f"tblSales[[#This Row],[{c}]]"
FORMULAS = {
    "Revenue": (f"={TR('Quantity')}*{TR('Unit_Price')}", NUM_FMT),
    "Pct_Share": (f"={TR('Revenue')}/Kiem_tra!$C$5", "0.000%"),
    "Category": (f"=_xlfn.XLOOKUP({TR('Product_Code')},tblProduct[Product_Code],tblProduct[Category])", None),
    "Unit_Cost": (f"=_xlfn.XLOOKUP({TR('Product_Code')},tblProduct[Product_Code],tblProduct[Unit_Cost])", NUM_FMT),
    "COGS": (f"={TR('Quantity')}*{TR('Unit_Cost')}", NUM_FMT),
    "Gross_Margin": (f"={TR('Revenue')}-{TR('COGS')}", NUM_FMT),
    "Thang": (f"=MONTH({TR('Order_Date')})", "0"),
    "Quy": (f'="Q"&ROUNDUP(MONTH({TR("Order_Date")})/3,0)', None),
    "Thu": (f'=TEXT({TR("Order_Date")},"ddd")', None),
    "Phan_khuc": (f'=_xlfn.IFS({TR("Unit_Price")}>=100000,"Cao",{TR("Unit_Price")}>=30000,"Trung",TRUE,"Thấp")', None),
}
for i, row in enumerate(b1.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        c = ws.cell(row=i, column=j, value=py(v)); c.font = BODY
        if j == 4: c.number_format = DATE_FMT
        if j == 10: c.number_format = NUM_FMT
    for j, col in enumerate(new_cols, start=len(base_cols) + 1):
        f, fmt = FORMULAS[col]
        c = ws.cell(row=i, column=j, value=f); c.font = BODY
        if fmt: c.number_format = fmt
add_table(ws, "tblSales", len(base_cols) + len(new_cols), N)
ws.freeze_panes = "A2"
set_widths(ws, [9, 15, 7, 12, 10, 11, 11, 36, 9, 11, 12, 9, 16, 10, 12, 13, 7, 6, 6, 10])
dv = DataValidation(type="list", formula1="=Store!$A$2:$A$13", showErrorMessage=True,
                    errorTitle="Mã cửa hàng không hợp lệ", error="Chỉ nhập mã có trong sheet Store (ST01–ST12).")
dv.add(f"E2:E{N + 1}"); ws.add_data_validation(dv)
dv = DataValidation(type="whole", operator="greaterThan", formula1="0", showErrorMessage=True,
                    errorTitle="Số lượng không hợp lệ", error="Quantity phải là số nguyên lớn hơn 0.")
dv.add(f"I2:I{N + 1}"); ws.add_data_validation(dv)

ws = wb.create_sheet("Product")
table_df(ws, products, "tblProduct", {"Unit_Price": NUM_FMT, "Unit_Cost": NUM_FMT}, [13, 40, 18, 12, 12])
ws = wb.create_sheet("Store")
table_df(ws, stores, "tblStore", {"Open_Date": DATE_FMT}, [11, 24, 13, 9, 11, 12])

# --- KPI_SUMIFS: 4 khối Miền × Tháng, tham chiếu hỗn hợp $A / B$ ---
k = wb.create_sheet("KPI_SUMIFS")
k["A1"] = "BẢNG KPI THEO MIỀN × THÁNG — QUÝ 1/2025 (SUMIFS)"; k["A1"].font = TITLE
k["A2"] = "Mỗi ô = một bộ lọc: Miền (cột A, khóa cột $A) × Tháng (dòng tiêu đề, khóa dòng). Bảng này là “đáp án” để đối soát ở Buổi 3 và Buổi 5."
k["A2"].font = NOTE
blocks = [("Doanh thu (VNĐ)", "rev"), ("Số đơn", "orders"), ("Giá trị đơn trung bình – AOV (VNĐ)", "aov"), ("Gross Margin %", "gm")]
anchor = {}
r0 = 4
for title, key in blocks:
    k.cell(row=r0, column=1, value=title).font = BOLD
    h = r0 + 1
    header(k, h, ["Miền", 1, 2, 3, "Quý 1"])
    for j in range(2, 5): k.cell(row=h, column=j).number_format = MONTH_FMT
    anchor[key] = h
    for i, reg in enumerate(REGIONS + ["Tổng"], start=h + 1):
        k.cell(row=i, column=1, value=reg).font = BOLD if reg == "Tổng" else BODY
        for j in range(2, 6):
            col = get_column_letter(j)
            if key == "rev":
                f = (f"=SUMIFS(tblSales[Revenue],tblSales[Region],$A{i},tblSales[Thang],{col}${h})" if reg != "Tổng" and j < 5
                     else (f"=SUM(B{i}:D{i})" if j == 5 else f"=SUM({col}{h + 1}:{col}{h + 3})"))
                fmt = NUM_FMT
            elif key == "orders":
                f = (f"=COUNTIFS(tblSales[Region],$A{i},tblSales[Thang],{col}${h},tblSales[Line_No],1)" if reg != "Tổng" and j < 5
                     else (f"=SUM(B{i}:D{i})" if j == 5 else f"=SUM({col}{h + 1}:{col}{h + 3})"))
                fmt = NUM_FMT
            elif key == "aov":
                ri, ro = anchor["rev"] + (i - h), anchor["orders"] + (i - h)
                f = f"={col}{ri}/{col}{ro}"; fmt = NUM_FMT
            else:
                ri = anchor["rev"] + (i - h)
                if reg != "Tổng" and j < 5:
                    f = f"=SUMIFS(tblSales[Gross_Margin],tblSales[Region],$A{i},tblSales[Thang],{col}${h})/{col}{ri}"
                elif reg != "Tổng":
                    f = f"=SUMIFS(tblSales[Gross_Margin],tblSales[Region],$A{i})/{col}{ri}"
                elif j < 5:
                    f = f"=SUMIFS(tblSales[Gross_Margin],tblSales[Thang],{col}${h})/{col}{ri}"
                else:
                    f = f"=SUM(tblSales[Gross_Margin])/{col}{ri}"
                fmt = PCT_FMT
            c = k.cell(row=i, column=j, value=f); c.font = BOLD if reg == "Tổng" else BODY; c.number_format = fmt
    r0 = h + 6
k.cell(row=r0, column=1, value="AOV và Gross Margin % của dòng Tổng tính bằng tổng ÷ tổng, KHÔNG lấy trung bình của các miền.").font = NOTE
set_widths(k, [34, 15, 15, 15, 16])
REV_TOTAL_CELL = f"KPI_SUMIFS!E{anchor['rev'] + 4}"
ORD_TOTAL_CELL = f"KPI_SUMIFS!E{anchor['orders'] + 4}"

# --- KPI_Card ---
CARD_FIELDS = ["Tên KPI", "Mục đích (trả lời câu hỏi gì)", "Công thức", "Nguồn dữ liệu", "Grain",
               "Dimensions", "Owner", "Target", "Ngưỡng Warning / Critical", "Ghi chú giới hạn"]
CARDS = [
    ["Total Revenue (Tổng doanh thu)", "Tháng này bán được bao nhiêu tiền, ở miền / cửa hàng nào?",
     "SUM(Quantity × Unit_Price) = SUM(tblSales[Revenue])", "tblSales (giá bán thực tế trong giao dịch)",
     "Dữ liệu: 1 dòng = 1 sản phẩm trong 1 đơn. KPI báo cáo theo tháng", "Miền, cửa hàng, ngành hàng, tháng",
     "Giám đốc bán hàng", "Theo bảng Target (Tháng × Cửa hàng) — dùng từ Buổi 4", "90% / 80% target",
     "Cộng dồn được theo mọi chiều. Chưa trừ trả hàng, khuyến mại."],
    ["Total Orders (Số đơn)", "Có bao nhiêu lượt mua hàng?",
     "Số Order_ID khác nhau = COUNTIFS(…, tblSales[Line_No], 1)", "tblSales (cột Order_ID, Line_No)",
     "Dữ liệu: 1 dòng = 1 sản phẩm trong 1 đơn, nên KHÔNG đếm số dòng. KPI báo cáo theo tháng", "Miền, cửa hàng, tháng",
     "Giám đốc bán hàng", "1.000 đơn/tháng", "90% / 80%",
     "Một đơn có nhiều dòng: đếm dòng Line_No = 1. Không lọc theo ngành hàng được (một đơn có nhiều ngành)."],
    ["Gross Margin % (Biên lợi nhuận gộp)", "Mỗi đồng doanh thu còn lại bao nhiêu sau giá vốn?",
     "(SUM(Revenue) − SUM(COGS)) ÷ SUM(Revenue); COGS = Quantity × Unit_Cost", "tblSales + tblProduct (Unit_Cost qua XLOOKUP)",
     "KPI tỷ lệ, báo cáo theo tháng", "Ngành hàng, miền, tháng", "Finance (Tài chính)", "33%", "90% / 80% (29,7% / 26,4%)",
     "Là tỷ lệ: tổng ÷ tổng, không lấy trung bình các tỷ lệ. Giá vốn lấy một bảng Product duy nhất (giả định)."],
]
kc = wb.create_sheet("KPI_Card")
kc["A1"] = "KPI DEFINITION CARD — 3 KPI của Buổi 2"; kc["A1"].font = TITLE
kc["A2"] = "Viết card TRƯỚC khi viết công thức. Mẫu đầy đủ: Handout/B2_KPI_Definition_Card.docx"; kc["A2"].font = NOTE
header(kc, 4, ["Trường"] + [f"Card {i}" for i in (1, 2, 3)])
for i, fld in enumerate(CARD_FIELDS, start=5):
    kc.cell(row=i, column=1, value=fld).font = BOLD
    for j, card in enumerate(CARDS, start=2):
        c = kc.cell(row=i, column=j, value=card[i - 5]); c.font = BODY; c.alignment = Alignment(wrap_text=True, vertical="top")
kc.cell(row=16, column=1, value="Giá trị Q1/2025").font = BOLD
for j, f in enumerate(["=SUM(tblSales[Revenue])", f"={ORD_TOTAL_CELL}", "=SUM(tblSales[Gross_Margin])/SUM(tblSales[Revenue])"], start=2):
    c = kc.cell(row=16, column=j, value=f); c.font = BOLD; c.number_format = PCT_FMT if j == 4 else NUM_FMT
set_widths(kc, [26, 42, 42, 42])

# --- Kiem_tra ---
kt = wb.create_sheet("Kiem_tra")
kt["A1"] = "KIỂM TRA / ĐỐI SOÁT — Brick output B2"; kt["A1"].font = TITLE
kt["A2"] = "Cột C = công thức tính trên tblSales; cột D = đáp án (tính từ dataset); cột E = khớp? C5 là ô tổng doanh thu mà cột Pct_Share tham chiếu ($C$5)."
kt["A2"].font = NOTE
header(kt, 4, ["Chỉ tiêu", "", "Kết quả (công thức)", "Đáp án", "Khớp?"])
checks = [
    ("Tổng doanh thu Q1/2025 (VNĐ)", "=SUM(tblSales[Revenue])", REV, NUM_FMT),
    ("Số dòng dữ liệu", "=ROWS(tblSales[Order_ID])", N, NUM_FMT),
    ("Số đơn (dòng có Line_No = 1)", "=COUNTIFS(tblSales[Line_No],1)", ORDERS, NUM_FMT),
    ("Tổng COGS (VNĐ)", "=SUM(tblSales[COGS])", COGS, NUM_FMT),
    ("Gross Margin % Q1/2025", "=SUM(tblSales[Gross_Margin])/SUM(tblSales[Revenue])", GM / REV, "0.00%"),
    ("Số mã bị trùng trong tblProduct", "=SUMPRODUCT(--(COUNTIF(tblProduct[Product_Code],tblProduct[Product_Code])>1))", 0, "0"),
    ("Số ô #N/A ở Category và Unit_Cost", "=SUMPRODUCT(--ISNA(tblSales[Category]))+SUMPRODUCT(--ISNA(tblSales[Unit_Cost]))", 0, "0"),
    ("Tổng bảng KPI doanh thu = tổng cột Revenue", f"={REV_TOTAL_CELL}", REV, NUM_FMT),
    ("Tổng bảng KPI số đơn", f"={ORD_TOTAL_CELL}", ORDERS, NUM_FMT),
    ("Tổng cột Pct_Share", "=SUM(tblSales[Pct_Share])", 1, "0.00%"),
]
for r, (label, f, exp, fmt) in enumerate(checks, start=5):
    kt.cell(row=r, column=1, value=label).font = BODY
    c = kt.cell(row=r, column=3, value=f); c.number_format = fmt; c.font = BODY
    c = kt.cell(row=r, column=4, value=exp); c.number_format = fmt; c.font = INPUT
    kt.cell(row=r, column=5, value=f'=IF(ROUND(C{r},6)=ROUND(D{r},6),"✔","✘")').font = BODY
kt["A16"] = (f"Tổng COGS ra {vn(meta['p021']['total_cogs_wrong'])} (thiếu {vn(COGS - meta['p021']['total_cogs_wrong'])}) = còn bản ghi P021 cũ "
             f"(Unit_Cost {vn(OLD_COST)}) đứng trước trong Product. Doanh thu vẫn đúng vì Unit_Price lấy từ Sales.")
kt["A16"].font = NOTE
set_widths(kt, [46, 2, 20, 16, 8])
wb.save(f"{PRACTICE}/B2_MCI_Mart_Q1_2025_Answer.xlsx"); dynamic_array(f"{PRACTICE}/B2_MCI_Mart_Q1_2025_Answer.xlsx")

# Product có khóa trùng (đề cho bài Laws of Lookups): dựng lại từ Master, bỏ ghi chú giảng viên ở G1
p_dup = products.copy()
dup = p_dup[p_dup.Product_Code == "P021"].copy()
dup["Unit_Price"] = 99000; dup["Unit_Cost"] = OLD_COST
dup["Product_Name"] = "Bánh quy bơ hộp thiếc 454g (mã cũ – ngừng KD 2024)"
p_dup = pd.concat([p_dup.iloc[:20], dup, p_dup.iloc[20:]], ignore_index=True)   # bản ghi cũ đứng TRƯỚC
wb = Workbook(); ws = wb.active; ws.title = "Product"
table_df(ws, p_dup, "tblProduct", {"Unit_Price": NUM_FMT, "Unit_Cost": NUM_FMT}, [13, 48, 18, 12, 12])
wb.save(f"{PRACTICE}/B2_Product_DuplicateKey.xlsx")

# =====================================================================
# 2) DEMO
# =====================================================================
# ---- B2_Demo_Logic.xlsx — slide 7 (IF, IFS), 8 (AND/OR/NOT), 9 (IFERROR)
wb = Workbook(); ws = wb.active; ws.title = "Demo_IF"
lg = products.copy()
new = pd.DataFrame([["P041", "Trà sữa đóng chai 350ml (hàng mới, chưa có giá)", "Đồ uống", None, 14000],
                    ["P042", "Nồi cơm điện 1,8L (hàng mới, chưa có giá)", "Gia dụng", None, 520000]], columns=lg.columns)
lg = pd.concat([lg, new], ignore_index=True)
cols = ["Product_Code", "Product_Name", "Category", "Unit_Price", "Unit_Cost", "Margin_%", "IF: Biên", "IFS: Phân khúc giá",
        "AND: Ưu tiên Tết", "OR: Thiết yếu", "NOT: Không thiết yếu", "IFERROR: Margin_%",
        "IFS: Nhóm biên (3 mức)", "Hành động đề xuất"]
header(ws, 1, cols)
L = len(lg)
for i, row in enumerate(lg.itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        c = ws.cell(row=i, column=j, value=py(v)); c.font = INPUT if j == 4 else BODY
        if j in (4, 5): c.number_format = NUM_FMT
    fs = [f"=(D{i}-E{i})/D{i}", f'=IF(F{i}>=35%,"Biên cao","Biên thấp")',
          f'=_xlfn.IFS(D{i}>=100000,"Cao",D{i}>=30000,"Trung",TRUE,"Thấp")',
          f'=AND(C{i}="Bánh kẹo",F{i}>=35%)', f'=OR(C{i}="Sữa",C{i}="Thực phẩm khô")', f"=NOT(J{i})",
          f'=IFERROR((D{i}-E{i})/D{i},"Chưa có giá")',
          # Quy tắc kinh doanh ghép các hàm: nhóm biên 3 mức (xét ô L đã qua IFERROR), rồi hành động đề xuất
          f'=_xlfn.IFS(NOT(ISNUMBER(L{i})),"Chưa có giá",L{i}>=35%,"Biên cao",L{i}>=25%,"Biên trung bình",TRUE,"Biên thấp")',
          f'=_xlfn.IFS(M{i}="Chưa có giá","Chờ báo giá",M{i}="Biên cao","Đẩy mạnh",M{i}="Biên trung bình","Giữ nguyên",'
          f'TRUE,IF(J{i},"Thương lượng giá vốn","Xem xét giảm nhập"))']
    for j, f in enumerate(fs, start=6):
        c = ws.cell(row=i, column=j, value=f); c.font = BODY
        if j in (6, 12): c.number_format = PCT_FMT
last = L + 1
ws.cell(row=last + 2, column=1, value="Đếm").font = BOLD
summary = [("Số SP “Biên cao”", f'=COUNTIF(G2:G{last},"Biên cao")'), ("Số ô lỗi ở cột Margin_%", f"=SUMPRODUCT(--ISERROR(F2:F{last}))"),
           ("Số SP phân khúc “Cao”", f'=COUNTIF(H2:H{last},"Cao")'), ("Số SP “Ưu tiên Tết” (TRUE)", f"=COUNTIF(I2:I{last},TRUE)"),
           ("Số SP thiết yếu (TRUE)", f"=COUNTIF(J2:J{last},TRUE)"),
           ("Số SP “Biên trung bình”", f'=COUNTIF(M2:M{last},"Biên trung bình")'), ("Số SP “Biên thấp”", f'=COUNTIF(M2:M{last},"Biên thấp")'),
           ("Số SP “Đẩy mạnh”", f'=COUNTIF(N2:N{last},"Đẩy mạnh")')]
for r, (lab, f) in enumerate(summary, start=last + 3):
    ws.cell(row=r, column=1, value=lab).font = BODY
    ws.cell(row=r, column=4, value=f).font = BOLD
ws.freeze_panes = "B2"
set_widths(ws, [12, 44, 16, 11, 11, 10, 11, 12, 12, 11, 13, 14, 20, 24])
lgm = (products.Unit_Price - products.Unit_Cost) / products.Unit_Price
cnt_high = int((lgm >= 0.35).sum())
cnt_cao = int((products.Unit_Price >= 100000).sum())
cnt_tet = int(((products.Category == "Bánh kẹo") & (lgm >= 0.35)).sum())
cnt_ty = int(products.Category.isin(["Sữa", "Thực phẩm khô"]).sum())
meta["logic"] = {"bien_cao": cnt_high, "bien_thap": 40 - cnt_high, "loi": 2, "phan_khuc_cao_40": cnt_cao,
                 "phan_khuc_cao_42": cnt_cao, "uu_tien_tet": cnt_tet, "thiet_yeu": cnt_ty,
                 "p001_margin": float(lgm.iloc[0]), "p041_row": last - 1, "p042_row": last}
n_tb = int(((lgm >= 0.25) & (lgm < 0.35)).sum()); n_thap = int((lgm < 0.25).sum())
thiet_yeu = products.Category.isin(["Sữa", "Thực phẩm khô"])
n_tl = int(((lgm < 0.25) & thiet_yeu).sum()); n_gn = n_thap - n_tl
meta["logic"].update({"bien_tb": n_tb, "bien_thap_3": n_thap, "day_manh": cnt_high, "giu_nguyen": n_tb,
                      "thuong_luong": n_tl, "giam_nhap": n_gn})
assert cnt_high + n_tb + n_thap == 40
# --- Quy_tac: bảng quy tắc kinh doanh (hiện ở cả bản giảng viên và học viên); cột "Số SP" tự đếm lại để đối chiếu
q = wb.create_sheet("Quy_tac")
q["A1"] = "QUY TẮC KINH DOANH CỦA PHÒNG MUA HÀNG — mỗi quy tắc là một cột công thức"; q["A1"].font = TITLE
q["A2"] = "Đọc quy tắc bằng tiếng Việt trước, rồi mới chuyển thành công thức. Cột “Số SP” tự đếm từ bảng sản phẩm để bạn đối chiếu kết quả."; q["A2"].font = NOTE
header(q, 4, ["Quy tắc", "Điều kiện", "Kết quả", "Cột", "Hàm", "Số SP"])
rules = [
    ("1. Biên 2 mức", "Margin_% ≥ 35%", "Biên cao", "G", "IF", f'=COUNTIF(Demo_IF!G2:G{last},"Biên cao")'),
    ("", "ngược lại", "Biên thấp", "G", "IF", f'=COUNTIF(Demo_IF!G2:G{last},"Biên thấp")'),
    ("2. Phân khúc giá", "Giá bán ≥ 100.000", "Cao", "H", "IFS", f'=COUNTIF(Demo_IF!H2:H{last},"Cao")'),
    ("", "Giá bán ≥ 30.000", "Trung", "H", "IFS", f'=COUNTIF(Demo_IF!H2:H{last},"Trung")'),
    ("", "còn lại", "Thấp", "H", "IFS (TRUE ở cuối)", f'=COUNTIF(Demo_IF!H2:H{last},"Thấp")'),
    ("3. Ưu tiên nhập Tết", "Bánh kẹo VÀ biên ≥ 35%", "TRUE", "I", "AND", f"=COUNTIF(Demo_IF!I2:I{last},TRUE)"),
    ("4. Hàng thiết yếu", "Sữa HOẶC Thực phẩm khô", "TRUE", "J", "OR (K = NOT)", f"=COUNTIF(Demo_IF!J2:J{last},TRUE)"),
    ("5. Nhóm biên 3 mức", "Chưa có giá (L không phải số)", "Chưa có giá", "M", "IFS + ISNUMBER", f'=COUNTIF(Demo_IF!M2:M{last},"Chưa có giá")'),
    ("", "Margin_% ≥ 35%", "Biên cao", "M", "IFS", f'=COUNTIF(Demo_IF!M2:M{last},"Biên cao")'),
    ("", "Margin_% ≥ 25%", "Biên trung bình", "M", "IFS", f'=COUNTIF(Demo_IF!M2:M{last},"Biên trung bình")'),
    ("", "còn lại", "Biên thấp", "M", "IFS (TRUE ở cuối)", f'=COUNTIF(Demo_IF!M2:M{last},"Biên thấp")'),
    ("6. Hành động đề xuất", "Nhóm biên = Chưa có giá", "Chờ báo giá", "N", "IFS", f'=COUNTIF(Demo_IF!N2:N{last},"Chờ báo giá")'),
    ("", "Nhóm biên = Biên cao", "Đẩy mạnh", "N", "IFS", f'=COUNTIF(Demo_IF!N2:N{last},"Đẩy mạnh")'),
    ("", "Nhóm biên = Biên trung bình", "Giữ nguyên", "N", "IFS", f'=COUNTIF(Demo_IF!N2:N{last},"Giữ nguyên")'),
    ("", "Biên thấp VÀ là hàng thiết yếu", "Thương lượng giá vốn", "N", "IF + cột J", f'=COUNTIF(Demo_IF!N2:N{last},"Thương lượng giá vốn")'),
    ("", "Biên thấp VÀ không thiết yếu", "Xem xét giảm nhập", "N", "IF + cột J", f'=COUNTIF(Demo_IF!N2:N{last},"Xem xét giảm nhập")'),
]
for r, rule in enumerate(rules, start=5):
    for j, v in enumerate(rule, start=1):
        c = q.cell(row=r, column=j, value=v); c.font = BOLD if j == 1 else BODY
    q.cell(row=r, column=6).font = BOLD
q.cell(row=5 + len(rules) + 1, column=1, value="Thứ tự điều kiện trong IFS rất quan trọng: Excel dừng ở điều kiện đúng đầu tiên, nên luôn đặt ngưỡng cao hoặc trường hợp đặc biệt lên trước.").font = NOTE
set_widths(q, [24, 36, 24, 6, 20, 9])
g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B2 — HÀM LOGIC IF / IFS / AND / OR / NOT / IFERROR (slide 7, 8, 9)", [
    ("IF và IFS (slide 7)", [
        ("IF: biên cao hay thấp",
         "Sheet Demo_IF. Cột F là Margin_% = (Giá − Vốn) ÷ Giá, đã có sẵn. Gõ G2: =IF(F2>=35%,\"Biên cao\",\"Biên thấp\") rồi kéo xuống G43.",
         f"{cnt_high} sản phẩm “Biên cao”, {40 - cnt_high} “Biên thấp”; P041, P042 (dòng {last - 1}, {last}) ra #DIV/0!.",
         f"=COUNTIF(G2:G43,\"Biên cao\") ra {cnt_high}; hai dòng cuối là lỗi vì chưa có giá."),
        ("IFS: ba phân khúc giá",
         "H2: =IFS(D2>=100000,\"Cao\",D2>=30000,\"Trung\",TRUE,\"Thấp\"), kéo xuống H43. Nhìn dòng P041, P042.",
         f"{cnt_cao} sản phẩm phân khúc “Cao”. P041, P042 chưa có giá mà vẫn ra “Thấp”: ô trống được tính là 0.",
         f"=COUNTIF(H2:H43,\"Cao\") ra {cnt_cao}; điều kiện TRUE ở cuối là nhánh “còn lại”."),
    ]),
    ("AND, OR, NOT (slide 8)", [
        ("Ba hàm điều kiện",
         "I2: =AND(C2=\"Bánh kẹo\",F2>=35%); J2: =OR(C2=\"Sữa\",C2=\"Thực phẩm khô\"); K2: =NOT(J2). Kéo xuống dòng 43.",
         f"AND: {cnt_tet} sản phẩm TRUE (Bánh kẹo và biên ≥ 35%). OR: {cnt_ty} sản phẩm TRUE. NOT đảo ngược cột J.",
         f"=COUNTIF(I2:I43,TRUE) ra {cnt_tet}; =COUNTIF(J2:J43,TRUE) ra {cnt_ty}; mỗi dòng J và K luôn ngược nhau."),
    ]),
    ("IFERROR và bảng quy tắc kinh doanh (slide 9)", [
        ("IFERROR với chữ thay thế",
         "L2: =IFERROR((D2-E2)/D2,\"Chưa có giá\"), kéo xuống L43. Thử đổi giá trị thay thế thành 0: =IFERROR((D2-E2)/D2,0).",
         "P041, P042 hiện “Chưa có giá”. Nếu thay bằng 0, hai sản phẩm hiện Margin 0% — con số sai mà trông như thật.",
         "Không ô nào ở cột L là #DIV/0!. Trả công thức về “Chưa có giá” sau khi thử."),
        ("Nhập giá cho P041",
         "Gõ giá cho P041 ở D" + str(last - 1) + ": 25000.",
         "Mọi cột của dòng P041 tự tính lại; Margin_% = 44,0%.",
         "Dòng P041: F = 44,0%, L cũng 44,0%, không còn chữ “Chưa có giá”."),
        ("Phân loại theo quy tắc",
         "Đọc sheet Quy_tac (bảng quy tắc kinh doanh của phòng mua hàng). M2: =IFS(NOT(ISNUMBER(L2)),\"Chưa có giá\",L2>=35%,\"Biên cao\",L2>=25%,\"Biên trung bình\",TRUE,\"Biên thấp\"), kéo xuống M43.",
         f"Biên cao {cnt_high}, Biên trung bình {n_tb}, Biên thấp {n_thap}, Chưa có giá 2 (đúng bằng cột Số SP của sheet Quy_tac).",
         "So từng con số với cột “Số SP” của sheet Quy_tac: phải khớp."),
        ("Hành động đề xuất",
         "N2: =IFS(M2=\"Chưa có giá\",\"Chờ báo giá\",M2=\"Biên cao\",\"Đẩy mạnh\",M2=\"Biên trung bình\",\"Giữ nguyên\",TRUE,IF(J2,\"Thương lượng giá vốn\",\"Xem xét giảm nhập\")), kéo xuống N43.",
         f"Đẩy mạnh {cnt_high}, Giữ nguyên {n_tb}, Thương lượng giá vốn {n_tl}, Xem xét giảm nhập {n_gn}, Chờ báo giá 2.",
         "Cộng năm nhóm hành động ra 40 sản phẩm."),
    ]),
])
save_both(wb, "B2_Demo_Logic", "Demo_IF", blank=[("Demo_IF", f"G2:N{last}")])

# ---- B2_Demo_ThongKe.xlsx — slide 11 (COUNT/AVERAGE/MEDIAN/MIN/MAX), 12 (STDEV, outlier), 13 (RANK)
orders = q1.groupby("Order_ID").agg(Region=("Region", "first"), Store_Code=("Store_Code", "first"),
                                    Order_Date=("Order_Date", "first"), Order_Value=("Revenue", "sum")).reset_index()
orders = orders.sort_values(["Order_Date", "Order_ID"]).reset_index(drop=True)
wb = Workbook(); ws = wb.active; ws.title = "Demo_ThongKe"
oc = ["Order_ID", "Region", "Store_Code", "Order_Date", "Order_Value"]
header(ws, 1, oc); write_rows(ws, orders[oc], 2, {"Order_Date": DATE_FMT, "Order_Value": NUM_FMT})
no = len(orders); rng = f"$E$2:$E${no + 1}"
header(ws, 1, ["Thống kê giá trị đơn (VNĐ)", "Công thức", "Kết quả"], col=7)
stats = [("Số đơn", f"=COUNT({rng})", "COUNT"), ("Trung bình (mean)", f"=AVERAGE({rng})", "AVERAGE"),
         ("Trung vị (median)", f"=MEDIAN({rng})", "MEDIAN"), ("Nhỏ nhất", f"=MIN({rng})", "MIN"), ("Lớn nhất", f"=MAX({rng})", "MAX"),
         ("Độ lệch chuẩn", f"=_xlfn.STDEV.S({rng})", "STDEV.S"), ("Độ lệch (skew)", f"=SKEW({rng})", "SKEW"),
         ("Tứ phân vị Q1", f"=_xlfn.QUARTILE.INC({rng},1)", "QUARTILE.INC"), ("Tứ phân vị Q3", f"=_xlfn.QUARTILE.INC({rng},3)", "QUARTILE.INC"),
         ("IQR = Q3 − Q1", "=I10-I9", "IQR"), ("Ngưỡng outlier trên = Q3 + 1,5 × IQR", "=I10+1.5*I11", ""),
         ("Số đơn vượt ngưỡng (outlier)", f'=COUNTIF({rng},">"&I12)', "COUNTIF")]
for r, (lab, f, fn) in enumerate(stats, start=2):
    ws.cell(row=r, column=7, value=lab).font = BODY
    ws.cell(row=r, column=8, value=fn).font = NOTE
    c = ws.cell(row=r, column=9, value=f); c.font = BOLD; c.number_format = "0.00" if fn == "SKEW" else NUM_FMT
ws.freeze_panes = "A2"
set_widths(ws, [15, 8, 10, 12, 13, 3, 36, 14, 16])
ov = orders.Order_Value
q1_, q3_ = ov.quantile(.25), ov.quantile(.75); fence = q3_ + 1.5 * (q3_ - q1_)
meta["thongke"] = {"n": no, "mean": float(ov.mean()), "median": float(ov.median()), "min": int(ov.min()), "max": int(ov.max()),
                   "stdev": float(ov.std()), "skew": float(ov.skew()), "q1": float(q1_), "q3": float(q3_), "fence": float(fence),
                   "n_outlier": int((ov > fence).sum()), "max_order": orders.loc[ov.idxmax(), "Order_ID"],
                   "trimmed_mean_no_outlier": float(ov[ov <= fence].mean())}
# RANK cửa hàng
rs = q1.groupby("Store_Code").Revenue.sum().reset_index().merge(stores[["Store_Code", "Store_Name", "Region"]], on="Store_Code")
rs = rs[["Store_Code", "Store_Name", "Region", "Revenue"]]
wr = wb.create_sheet("Demo_RANK")
header(wr, 1, ["Store_Code", "Store_Name", "Region", "Doanh thu Q1/2025", "Hạng (RANK.EQ)"])
write_rows(wr, rs, 2, {"Revenue": NUM_FMT})
for i in range(2, len(rs) + 2):
    c = wr.cell(row=i, column=5, value=f"=_xlfn.RANK.EQ(D{i},$D$2:$D$13,0)"); c.font = BODY
set_widths(wr, [11, 24, 9, 18, 15])
rs["rank"] = rs.Revenue.rank(ascending=False, method="min").astype(int)
meta["rank"] = rs.sort_values("rank")[["Store_Code", "Store_Name", "Revenue", "rank"]].values.tolist()
t = meta["thongke"]
g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B2 — THỐNG KÊ MÔ TẢ (slide 11, 12, 13)", [
    ("COUNT, AVERAGE, MEDIAN, MIN, MAX (slide 11)", [
        ("Năm thống kê cơ bản",
         f"Sheet Demo_ThongKe: mỗi dòng là 1 đơn hàng Q1/2025 ({vn(no)} đơn). Gõ vào I2:I6 các hàm COUNT, AVERAGE, MEDIAN, MIN, MAX trên vùng {rng} (cột H ghi tên hàm), ví dụ I2: =COUNT({rng}). F2 vào từng ô để đọc lại công thức.",
         f"Số đơn {vn(no)}; trung bình {vn(t['mean'])}; trung vị {vn(t['median'])}; nhỏ nhất {vn(t['min'])}; lớn nhất {vn(t['max'])}.",
         "Chọn cột E, nhìn Status Bar: Count, Average, Min, Max trùng với I2, I3, I5, I6."),
        ("So sánh trung bình và trung vị",
         "Chọn cột E, nhìn Status Bar rồi so I3 (AVERAGE) với I4 (MEDIAN).",
         f"Trung bình cao hơn trung vị khoảng {pct(t['mean'] / t['median'] - 1, 0)}: vài đơn rất lớn kéo trung bình lên.",
         "I3 lớn hơn I4: phân phối lệch phải, nên dùng trung vị làm “đơn điển hình”."),
    ]),
    ("Độ lệch chuẩn, tứ phân vị, outlier (slide 12)", [
        ("Bảy chỉ số phân tán",
         f"Gõ I7:I13: I7 =STDEV.S({rng}); I8 =SKEW({rng}); I9 =QUARTILE.INC({rng},1); I10 =QUARTILE.INC({rng},3); I11 =I10-I9; I12 =I10+1.5*I11; I13 =COUNTIF({rng},\">\"&I12).",
         f"STDEV {vn(t['stdev'])}; skew " + f"{t['skew']:.2f}".replace(".", ",") + f"; ngưỡng {vn(t['fence'])}; {t['n_outlier']} đơn outlier.",
         "I11 = I10 − I9 (IQR); I13 đếm đúng các đơn lớn hơn ngưỡng I12."),
        ("Xem các đơn outlier",
         "Sort cột E giảm dần (Data → Sort Z→A), nhìn vài dòng đầu, xong Ctrl+Z.",
         f"Đơn lớn nhất {t['max_order']} = {vn(t['max'])}.",
         "Dòng đầu tiên sau khi sort có giá trị bằng I6 (MAX). Sau Ctrl+Z thứ tự về như cũ."),
    ]),
    ("Xếp hạng RANK.EQ (slide 13)", [
        ("Hạng doanh thu cửa hàng",
         "Sheet Demo_RANK: E2 = RANK.EQ(D2,$D$2:$D$13,0), kéo xuống E13 (nhớ khóa vùng bằng F4).",
         "Hạng 1 = " + meta["rank"][0][0] + f" ({vn(meta['rank'][0][2])}); hạng 12 = " + meta["rank"][-1][0] + f" ({vn(meta['rank'][-1][2])}).",
         "Cột E có đủ các số từ 1 đến 12, không số nào lặp; công thức ở E13 vẫn trỏ $D$2:$D$13."),
    ]),
])
save_both(wb, "B2_Demo_ThongKe", "Demo_ThongKe", blank=[("Demo_ThongKe", "I2:I13"), ("Demo_RANK", "E2:E13")])

# ---- B2_Demo_SUMIFS.xlsx — slide 15 (xương sống Chuỗi C), 16 (SUMIFS/COUNTIFS/AVERAGEIFS), 17 (bảng 2 chiều, trung bình của trung bình)
wb = Workbook(); ws = wb.active; ws.title = "Sales"
sc = ["Region", "Order_ID", "Line_No", "Order_Date", "Store_Code", "Product_Code", "Category", "Quantity", "Unit_Price", "Revenue", "COGS", "Thang"]
table_df(ws, q1[sc], "tblSales", {"Order_Date": DATE_FMT, "Unit_Price": NUM_FMT, "Revenue": NUM_FMT, "COGS": NUM_FMT},
         [9, 15, 7, 12, 10, 11, 16, 9, 11, 12, 12, 7])
d = wb.create_sheet("Demo_SUMIFS")
d["A1"] = "CHUỖI C — MỖI TIÊU CHÍ LÀ MỘT BỘ LỌC"; d["A1"].font = TITLE
header(d, 3, ["Câu hỏi", "Miền", "Tháng", "Kết quả", "Hàm"])
single = [("Doanh thu Miền Bắc, tháng 3", "=SUMIFS(tblSales[Revenue],tblSales[Region],B4,tblSales[Thang],C4)", "SUMIFS"),
          ("Số dòng giao dịch Miền Bắc, tháng 3", "=COUNTIFS(tblSales[Region],B5,tblSales[Thang],C5)", "COUNTIFS"),
          ("Số đơn Miền Bắc, tháng 3 (Line_No = 1)", "=COUNTIFS(tblSales[Region],B6,tblSales[Thang],C6,tblSales[Line_No],1)", "COUNTIFS"),
          ("Doanh thu trung bình 1 dòng, Miền Bắc, tháng 3", "=AVERAGEIFS(tblSales[Revenue],tblSales[Region],B7,tblSales[Thang],C7)", "AVERAGEIFS")]
for r, (qq, f, fn) in enumerate(single, start=4):
    d.cell(row=r, column=1, value=qq).font = BODY
    for col, v in ((2, "Bắc"), (3, 3)):
        c = d.cell(row=r, column=col, value=v); c.font = INPUT; c.fill = INPUT_FILL
    c = d.cell(row=r, column=4, value=f); c.font = BOLD; c.number_format = NUM_FMT
    d.cell(row=r, column=5, value=fn).font = NOTE
d["A9"] = "BẢNG 2 CHIỀU: Doanh thu Miền × Tháng (một công thức ở B12, kéo sang phải và xuống)"; d["A9"].font = BOLD
header(d, 11, ["Miền", 1, 2, 3, "Tổng"])
for j in range(2, 5): d.cell(row=11, column=j).number_format = MONTH_FMT
for i, reg in enumerate(REGIONS + ["Tổng"], start=12):
    d.cell(row=i, column=1, value=reg).font = BOLD if reg == "Tổng" else BODY
    for j in range(2, 6):
        col = get_column_letter(j)
        f = (f"=SUMIFS(tblSales[Revenue],tblSales[Region],$A{i},tblSales[Thang],{col}$11)" if reg != "Tổng" and j < 5
             else (f"=SUM(B{i}:D{i})" if j == 5 else f"=SUM({col}12:{col}14)"))
        c = d.cell(row=i, column=j, value=f); c.font = BOLD if reg == "Tổng" else BODY; c.number_format = NUM_FMT
d["A17"] = "Đối soát: tổng bảng − tổng cột Revenue (phải = 0)"; d["A17"].font = BODY
d["E17"] = "=E15-SUM(tblSales[Revenue])"; d["E17"].font = BOLD; d["E17"].number_format = NUM_FMT
d["A19"] = "TRUNG BÌNH CỦA TRUNG BÌNH: Gross Margin % theo ngành hàng"; d["A19"].font = BOLD
header(d, 20, ["Ngành hàng", "Doanh thu", "COGS", "Gross Margin %"])
cats = list(byc.sort_values("rev", ascending=False).index)
for i, ct in enumerate(cats, start=21):
    d.cell(row=i, column=1, value=ct).font = BODY
    for j, f in ((2, f"=SUMIFS(tblSales[Revenue],tblSales[Category],$A{i})"), (3, f"=SUMIFS(tblSales[COGS],tblSales[Category],$A{i})"),
                 (4, f"=(B{i}-C{i})/B{i}")):
        c = d.cell(row=i, column=j, value=f); c.font = BODY; c.number_format = PCT_FMT if j == 4 else NUM_FMT
e = 21 + len(cats)
d.cell(row=e, column=1, value="SAI: AVERAGE các ngành").font = BOLD
c = d.cell(row=e, column=4, value=f"=AVERAGE(D21:D{e - 1})"); c.font = BOLD; c.number_format = PCT_FMT
d.cell(row=e + 1, column=1, value="ĐÚNG: tổng ÷ tổng").font = BOLD
for j, f in ((2, f"=SUM(B21:B{e - 1})"), (3, f"=SUM(C21:C{e - 1})"), (4, f"=(B{e + 1}-C{e + 1})/B{e + 1}")):
    c = d.cell(row=e + 1, column=j, value=f); c.font = BOLD; c.number_format = PCT_FMT if j == 4 else NUM_FMT
set_widths(d, [46, 15, 15, 16, 12])
da = wb.create_sheet("Demo_DynamicArray")
da["A1"] = "PRO TIP — DYNAMIC ARRAYS (Excel 365). Gõ công thức vào ô vàng, kết quả tự “tràn” (spill) xuống dưới."; da["A1"].font = TITLE
dyn = [("A3", "Danh sách cửa hàng không trùng", "=SORT(UNIQUE(tblSales[Store_Code]))"),
       ("C3", "Các dòng Miền Trung có doanh thu ≥ 1.000.000", '=FILTER(tblSales[[Order_ID]:[Revenue]],(tblSales[Region]="Trung")*(tblSales[Revenue]>=1000000))'),
       ("A20", "Doanh thu từng cửa hàng (cạnh danh sách ở A4)", "=SUMIFS(tblSales[Revenue],tblSales[Store_Code],A4#)")]
for addr, lab, f in dyn:
    c = da[addr]; c.value = lab; c.font = BOLD
    r = da[addr].row + 1; col = da[addr].column
    c = da.cell(row=r, column=col, value="(gõ: " + f + ")"); c.font = NOTE; c.fill = INPUT_FILL
set_widths(da, [30, 18, 16, 10, 12, 12, 10, 16, 16, 12, 12])
big_trung = q1[(q1.Region == "Trung") & (q1.Revenue >= 1000000)]
meta["sumifs"] = {"bac_t3_rev": int(grid.loc[("Bắc", 3), "rev"]), "bac_t3_lines": int(((q1.Region == "Bắc") & (q1.Thang == 3)).sum()),
                  "bac_t3_orders": int(grid.loc[("Bắc", 3), "orders"]),
                  "bac_t3_avg_line": float(q1[(q1.Region == "Bắc") & (q1.Thang == 3)].Revenue.mean()),
                  "big_trung_rows": len(big_trung)}
s = meta["sumifs"]; mq = meta["q1"]
g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B2 — COUNTIFS / SUMIFS / AVERAGEIFS (slide 15, 16, 17)", [
    ("SUMIFS hai điều kiện (slide 15)", [
        ("SUMIFS Miền Bắc tháng 3",
         "Sheet Demo_SUMIFS, ô D4: gõ =SUMIFS(tblSales[Revenue],tblSales[Region],B4,tblSales[Thang],C4). Nhấn F2 để thấy 2 bộ lọc: Region = B4 (Bắc), Thang = C4 (3).",
         f"Doanh thu Miền Bắc tháng 3 = {vn(s['bac_t3_rev'])}.",
         "F2 trên D4: hai vùng màu tương ứng Region và Thang; ô B4, C4 được tô viền cùng màu."),
        ("Kiểm chứng bằng Filter",
         "Sang sheet Sales, lọc Region = Bắc, Thang = 3, chọn cột Revenue, nhìn Status Bar (Sum). Xong thì Clear Filter.",
         f"Status Bar: Sum = {vn(s['bac_t3_rev'])}, Count = {vn(s['bac_t3_lines'])} — đúng bằng D4, D5.",
         "Sum trên Status Bar bằng D4. Nhớ Clear Filter trước khi sang bước sau."),
    ]),
    ("COUNTIFS, AVERAGEIFS (slide 16)", [
        ("Ba hàm cùng bộ lọc",
         "D5: =COUNTIFS(tblSales[Region],B5,tblSales[Thang],C5); D6: =COUNTIFS(tblSales[Region],B6,tblSales[Thang],C6,tblSales[Line_No],1); D7: =AVERAGEIFS(tblSales[Revenue],tblSales[Region],B7,tblSales[Thang],C7).",
         f"Bắc–3: {vn(s['bac_t3_lines'])} dòng, {vn(s['bac_t3_orders'])} đơn, {vn(s['bac_t3_avg_line'])} / dòng.",
         "D5 (số dòng) lớn hơn D6 (số đơn); D7 × D5 ≈ D4."),
        ("Đổi tiêu chí",
         "Đổi B4:B7 thành Nam, C4:C7 thành 1.",
         f"Nam–1: doanh thu {vn(mq['grid']['Nam-1']['rev'])}, {int(mq['grid']['Nam-1']['orders'])} đơn.",
         "Bốn ô D4:D7 đổi theo cùng lúc; không phải sửa công thức."),
    ]),
    ("Bảng hai chiều và trung bình của trung bình (slide 17)", [
        ("Bảng Miền × Tháng",
         "Gõ B12: =SUMIFS(tblSales[Revenue],tblSales[Region],$A12,tblSales[Thang],B$11). Kéo sang D12, rồi kéo xuống dòng 14.",
         f"Tháng 1 = {vn(mq['by_month'][1]['rev'])}; tháng 2 = {vn(mq['by_month'][2]['rev'])}; tháng 3 = {vn(mq['by_month'][3]['rev'])}; tổng E15 = {vn(REV)}.",
         "E17 = 0 (đối soát với tổng doanh thu Quý 1)."),
        ("Bỏ dấu $ để thấy lỗi",
         "Viết $A12 thành A12 rồi kéo sang phải; xem xong nhấn Ctrl+Z.",
         "Kéo sang phải, tiêu chí Miền trôi sang cột B, C (là số) → kết quả ra 0.",
         "Sau Ctrl+Z, công thức trở lại $A12 và kết quả đúng."),
        ("Gross Margin % theo ngành",
         f"Khối dòng 20–{e + 1}: B21 =SUMIFS(tblSales[Revenue],tblSales[Category],$A21); C21 =SUMIFS(tblSales[COGS],tblSales[Category],$A21); D21 =(B21-C21)/B21; kéo xuống dòng {e - 1}. "
         f"D{e} =AVERAGE(D21:D{e - 1}); B{e + 1} =SUM(B21:B{e - 1}); C{e + 1} =SUM(C21:C{e - 1}); D{e + 1} =(B{e + 1}-C{e + 1})/B{e + 1}.",
         f"AVERAGE các ngành D{e} = {pct(mq['avg_of_category_gm'])} (sai); tổng ÷ tổng D{e + 1} = {pct(GM / REV)} (đúng).",
         f"B{e + 1} bằng tổng doanh thu Quý 1 ({vn(REV)}); hai ô D{e} và D{e + 1} khác nhau."),
        ("Mở rộng: mảng động",
         "Sheet Demo_DynamicArray (dùng khi đã biết Excel): gõ các công thức trong ô vàng.",
         f"A4 tràn 12 mã ST01…ST12; C4 tràn {s['big_trung_rows']} dòng Miền Trung có doanh thu ≥ 1.000.000; A21 tràn 12 doanh thu cửa hàng.",
         "Chọn một ô trong vùng tràn: có viền xanh bao quanh cả vùng."),
    ]),
])
save_both(wb, "B2_Demo_SUMIFS", "Demo_SUMIFS",
          blank=[("Demo_SUMIFS", "D4:D7"), ("Demo_SUMIFS", "B12:D14"), ("Demo_SUMIFS", f"B21:D{e - 1}"),
                 ("Demo_SUMIFS", f"D{e}:D{e}"), ("Demo_SUMIFS", f"B{e + 1}:D{e + 1}")])

# ---- B2_Demo_Lookup.xlsx — slide 20 (VLOOKUP), 21 (INDEX/MATCH), 22 (XLOOKUP), 23 (khóa trùng), 24 (kiểu khóa)
wb = Workbook(); ws = wb.active; ws.title = "Product"
header(ws, 1, list(p_dup.columns)); write_rows(ws, p_dup, 2, {"Unit_Price": NUM_FMT, "Unit_Cost": NUM_FMT})
set_widths(ws, [13, 48, 18, 12, 12]); ws.freeze_panes = "A2"
PR = len(p_dup) + 1                                   # dòng cuối của Product (42)
PA, PE, PB = f"Product!$A$2:$A${PR}", f"Product!$E$2:$E${PR}", f"Product!$B$2:$B${PR}"
codes = ["P005", "P013", "P027", "P041", "P21", "P039"]
v = wb.create_sheet("Demo_VLOOKUP")
header(v, 1, ["Product_Code", "VLOOKUP khớp chính xác (FALSE)", "VLOOKUP bỏ trống range_lookup", "Ghi chú"])
notes = {"P041": "Mã mới, chưa có trong danh mục", "P21": "Gõ thiếu số 0 (đúng là P021)"}
for i, cd in enumerate(codes, start=2):
    c = v.cell(row=i, column=1, value=cd); c.font = INPUT; c.fill = INPUT_FILL
    for j, f in ((2, f"=VLOOKUP(A{i},Product!$A$2:$E${PR},5,FALSE)"), (3, f"=VLOOKUP(A{i},Product!$A$2:$E${PR},5)")):
        c = v.cell(row=i, column=j, value=f); c.font = BODY; c.number_format = NUM_FMT
    v.cell(row=i, column=4, value=notes.get(cd, "")).font = NOTE
set_widths(v, [14, 30, 30, 34])
x = wb.create_sheet("Demo_XLOOKUP")
header(x, 1, ["Product_Code", "INDEX / MATCH", "XLOOKUP (có if_not_found)", "", "Product_Name cần tra ngược", "Mã (XLOOKUP sang trái)"])
for i, cd in enumerate(codes, start=2):
    c = x.cell(row=i, column=1, value=cd); c.font = INPUT; c.fill = INPUT_FILL
    for j, f in ((2, f"=INDEX({PE},MATCH(A{i},{PA},0))"), (3, f'=_xlfn.XLOOKUP(A{i},{PA},{PE},"Không có mã")')):
        c = x.cell(row=i, column=j, value=f); c.font = BODY; c.number_format = NUM_FMT
for i, nm in enumerate(["Gạo thơm 5kg", "Chảo chống dính 26cm", "Hộp quà Tết cao cấp"], start=2):
    c = x.cell(row=i, column=5, value=nm); c.font = INPUT; c.fill = INPUT_FILL
    x.cell(row=i, column=6, value=f"=_xlfn.XLOOKUP(E{i},{PB},{PA})").font = BODY
set_widths(x, [14, 18, 26, 3, 26, 22])
kd = wb.create_sheet("Demo_KhoaTrung")
kd["A1"] = "LAWS OF LOOKUPS — KHÓA PHẢI DUY NHẤT"; kd["A1"].font = TITLE
kd["A3"] = "Số lần P021 xuất hiện trong Product"; kd["D3"] = f'=COUNTIF({PA},"P021")'
kd["A4"] = "Số dòng có mã bị trùng trong Product"; kd["D4"] = f"=SUMPRODUCT(--(COUNTIF({PA},{PA})>1))"
kd["A5"] = "Tổng COGS của P021 (theo cột F bên dưới)"; kd["D5"] = "=SUM(F9:F" + str(8 + len(p21)) + ")"
kd["A6"] = "Tổng COGS đúng (Unit_Cost 69.000)"; kd["D6"] = f"=SUM(D9:D{8 + len(p21)})*69000"
for a in ("A3", "A4", "A5", "A6"): kd[a].font = BODY
for a in ("D3", "D4", "D5", "D6"): kd[a].font = BOLD; kd[a].number_format = NUM_FMT
header(kd, 8, ["Order_ID", "Line_No", "Product_Code", "Quantity", "Unit_Cost (XLOOKUP)", "COGS"])
for i, row in enumerate(p21[["Order_ID", "Line_No", "Product_Code", "Quantity"]].itertuples(index=False), start=9):
    for j, val in enumerate(row, start=1): kd.cell(row=i, column=j, value=py(val)).font = BODY
    c = kd.cell(row=i, column=5, value=f"=_xlfn.XLOOKUP(C{i},{PA},{PE})"); c.font = BODY; c.number_format = NUM_FMT
    c = kd.cell(row=i, column=6, value=f"=D{i}*E{i}"); c.font = BODY; c.number_format = NUM_FMT
kd.freeze_panes = "A9"
set_widths(kd, [15, 8, 13, 10, 20, 14])
kk = wb.create_sheet("Demo_KieuKhoa")
kk["A1"] = "KHÓA NHÌN GIỐNG NHAU NHƯNG KHÁC KIỂU"; kk["A1"].font = TITLE
header(kk, 3, ["Mã vùng (số)", "Tên vùng"])
for i, (a_, b_) in enumerate([(1, "Bắc"), (2, "Trung"), (3, "Nam")], start=4):
    kk.cell(row=i, column=1, value=a_).font = BODY; kk.cell(row=i, column=2, value=b_).font = BODY
header(kk, 8, ["Giá trị tra", "Kiểu", "XLOOKUP thẳng", "Cách sửa", "XLOOKUP sau khi sửa"])
cases = [("1", "Text (số lưu dạng chữ, từ file CSV)", "=_xlfn.XLOOKUP(A9,$A$4:$A$6,$B$4:$B$6)", "VALUE(A9)", "=_xlfn.XLOOKUP(VALUE(A9),$A$4:$A$6,$B$4:$B$6)"),
         (2, "Số", "=_xlfn.XLOOKUP(A10,$A$4:$A$6,$B$4:$B$6)", "—", "=_xlfn.XLOOKUP(A10,$A$4:$A$6,$B$4:$B$6)"),
         ("P005 ", "Text có dấu cách thừa ở cuối", f"=_xlfn.XLOOKUP(A11,{PA},{PB})", "TRIM(A11)", f"=_xlfn.XLOOKUP(TRIM(A11),{PA},{PB})"),
         (" P013", "Text có dấu cách thừa ở đầu", f"=_xlfn.XLOOKUP(A12,{PA},{PB})", "TRIM(A12)", f"=_xlfn.XLOOKUP(TRIM(A12),{PA},{PB})")]
for i, cs in enumerate(cases, start=9):
    for j, val in enumerate(cs, start=1):
        c = kk.cell(row=i, column=j, value=val); c.font = INPUT if j == 1 else BODY
        if j == 1: c.fill = INPUT_FILL
kk["A14"] = "Kiểm tra độ dài: =LEN(A11) ra 5 thay vì 4 → có ký tự thừa."; kk["A14"].font = NOTE
set_widths(kk, [14, 36, 22, 12, 26])
mp = meta["p021"]
g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B2 — VLOOKUP → INDEX/MATCH → XLOOKUP, LAWS OF LOOKUPS (slide 20–24)", [
    ("VLOOKUP và cái bẫy khớp gần đúng (slide 20)", [
        ("Hai cách viết VLOOKUP",
         f"Sheet Demo_VLOOKUP: B2 =VLOOKUP(A2,Product!$A$2:$E${PR},5,FALSE); C2 =VLOOKUP(A2,Product!$A$2:$E${PR},5) (bỏ trống range_lookup). Kéo cả hai xuống dòng 7.",
         "Cột B: P041, P21 ra #N/A (đúng: không có mã). Cột C: cả hai ra 71.500 — giá vốn của P040, sai mà không báo lỗi.",
         "Cột B có đúng 2 ô #N/A; cột C không ô nào #N/A (đó chính là điều nguy hiểm)."),
    ]),
    ("INDEX + MATCH (slide 21)", [
        ("Tra bằng INDEX + MATCH",
         f"Sheet Demo_XLOOKUP, B2: =INDEX({PE},MATCH(A2,{PA},0)), kéo xuống dòng 7.",
         "Kết quả giống cột B của Demo_VLOOKUP; P041, P21 ra #N/A.",
         "Đặt hai cột cạnh nhau: B2:B7 ở hai sheet khớp từng dòng."),
    ]),
    ("XLOOKUP (slide 22)", [
        ("XLOOKUP có giá trị mặc định",
         f"C2: =XLOOKUP(A2,{PA},{PE},\"Không có mã\"), kéo xuống dòng 7.",
         "P005 = 83.500; P041, P21 hiện “Không có mã”.",
         "Không ô nào ở cột C là #N/A."),
        ("Tra ngược sang trái",
         f"F2: =XLOOKUP(E2,{PB},{PA}), kéo xuống F4 (tra từ Product_Name ra mã, cột trả về nằm bên trái cột tra).",
         "F2:F4 = P014, P039, P027.",
         "VLOOKUP không làm được việc này; INDEX + MATCH làm được."),
    ]),
    ("Khóa trùng: kết quả sai mà không báo lỗi (slide 23)", [
        ("Tra mã P021 bị trùng",
         f"Sheet Demo_KhoaTrung: E9 =XLOOKUP(C9,{PA},{PE}), kéo xuống E{8 + len(p21)} ({len(p21)} dòng). Xem ô D3:D6, rồi sang sheet Product xem dòng 22–23.",
         f"{mp['lines']} dòng P021 đều lấy Unit_Cost {vn(OLD_COST)} (bản ghi cũ đứng trước). D3 = 2, D4 = 2. "
         f"COGS P021 = {vn(mp['cogs_wrong'])} thay vì {vn(mp['cogs_right'])} (thiếu {vn(mp['cogs_right'] - mp['cogs_wrong'])}).",
         "D3 = 2 nghĩa là mã P021 xuất hiện 2 lần trong Product."),
        ("Xóa bản ghi cũ",
         "Ở sheet Product xóa dòng 22 (bản ghi “mã cũ – ngừng KD 2024”). Quay lại Demo_KhoaTrung.",
         f"Cột E thành 69.000; D5 = D6 = {vn(mp['cogs_right'])}; D3 = 1, D4 = 0.",
         "D3 về 1: mã P021 chỉ còn xuất hiện một lần."),
    ]),
    ("Kiểu khóa: số và chữ, dấu cách thừa (slide 24)", [
        ("Tra thẳng, chưa xử lý",
         f"Sheet Demo_KieuKhoa, cột C: C9 và C10 =XLOOKUP(A9,$A$4:$A$6,$B$4:$B$6) (đổi A9 theo dòng); C11 và C12 =XLOOKUP(A11,{PA},{PB}).",
         "C9, C11, C12 ra #N/A.",
         "Gõ =LEN(A11) ở một ô trống: ra 5, trong khi mã đúng chỉ 4 ký tự."),
        ("Sửa kiểu khóa",
         f"Cột E: E9 =XLOOKUP(VALUE(A9),$A$4:$A$6,$B$4:$B$6); E10 =XLOOKUP(A10,$A$4:$A$6,$B$4:$B$6); E11 =XLOOKUP(TRIM(A11),{PA},{PB}); E12 tương tự với A12.",
         "E9:E12 ra Bắc, Trung, Cà phê rang xay 500g, Mì ăn liền tôm chua cay (thùng 30 gói).",
         "Không ô nào ở E9:E12 là #N/A."),
    ]),
])
save_both(wb, "B2_Demo_Lookup", "Demo_VLOOKUP",
          blank=[("Demo_VLOOKUP", "B2:C7"), ("Demo_XLOOKUP", "B2:C7"), ("Demo_XLOOKUP", "F2:F4"),
                 ("Demo_KhoaTrung", f"E9:E{8 + len(p21)}"), ("Demo_KieuKhoa", "C9:C12"), ("Demo_KieuKhoa", "E9:E12")])

# ---- B2_Demo_Text_Date.xlsx — slide 26 (Text), 27 (Date)
wb = Workbook(); ws = wb.active; ws.title = "Demo_Text"
smp = q1.drop_duplicates("Store_Code").sort_values("Store_Code").head(6)
sname = stores.set_index("Store_Code")["Store_Name"]
header(ws, 1, ["Order_ID", "Store_Code", "Store_Name (thô)", "Unit_Price", "Tiền tố LEFT", "Kỳ yymm MID", "Số thứ tự RIGHT",
               "TRIM tên", "Nhãn ghép &", "TEXT giá"])
# Tên cửa hàng "thô" như gõ tay: thêm dấu cách thừa ở đầu, giữa, cuối (TRIM đưa về đúng tên trong Store)
_pad = [("  ", "   ", ""), ("", " ", "  "), ("", "  ", ""), (" ", " ", ""), ("", "   ", " "), ("", " ", "")]
raws = [a + nm.replace("Mart ", "Mart" + b, 1) + c for nm, (a, b, c) in zip([sname[c_] for c_ in smp.Store_Code], _pad)]
for i, (row, raw) in enumerate(zip(smp.itertuples(index=False), raws), start=2):
    for j, val in enumerate([row.Order_ID, row.Store_Code, raw, int(row.Unit_Price)], start=1):
        c = ws.cell(row=i, column=j, value=val); c.font = INPUT; c.fill = INPUT_FILL
        if j == 4: c.number_format = NUM_FMT
    for j, f in enumerate([f"=LEFT(A{i},2)", f"=MID(A{i},3,4)", f"=RIGHT(A{i},5)", f"=TRIM(C{i})",
                           f'=B{i}&" – "&TRIM(C{i})', f'=TEXT(D{i},"#,##0")&" đ"'], start=5):
        ws.cell(row=i, column=j, value=f).font = BODY
set_widths(ws, [15, 11, 24, 11, 11, 12, 14, 22, 30, 14])
assert [sname[c] for c in smp.Store_Code] == [" ".join(r.split()) for r in raws], "tên cửa hàng mẫu lệch Store"
dt = wb.create_sheet("Demo_Date")
header(dt, 1, ["Order_Date", "Cuối tháng EOMONTH(,0)", "Đầu tháng EOMONTH(,-1)+1", "Tháng TEXT mm/yyyy", "Quý", "Thứ TEXT ddd", "WEEKDAY(,2)"])
dates = [pd.Timestamp("2025-01-15"), pd.Timestamp("2025-01-29"), pd.Timestamp("2025-02-28"), pd.Timestamp("2025-03-08")]
for i, dd in enumerate(dates, start=2):
    c = dt.cell(row=i, column=1, value=dd.to_pydatetime()); c.font = INPUT; c.fill = INPUT_FILL; c.number_format = DATE_FMT
    for j, (f, fmt) in enumerate([(f"=EOMONTH(A{i},0)", DATE_FMT), (f"=EOMONTH(A{i},-1)+1", DATE_FMT), (f'=TEXT(A{i},"mm/yyyy")', None),
                                  (f'="Q"&ROUNDUP(MONTH(A{i})/3,0)', None), (f'=TEXT(A{i},"ddd")', None), (f"=WEEKDAY(A{i},2)", "0")], start=2):
        c = dt.cell(row=i, column=j, value=f); c.font = BODY
        if fmt: c.number_format = fmt
dt["A8"] = "NGÀY LÀM VIỆC TRONG THÁNG (NETWORKDAYS)"; dt["A8"].font = BOLD
header(dt, 9, ["Tháng", "Từ ngày", "Đến ngày", "Ngày làm việc", "Trừ ngày lễ"])
hol = [pd.Timestamp("2025-01-01")] + list(pd.date_range("2025-01-27", "2025-01-31"))
for i, m in enumerate(MONTHS, start=10):
    dt.cell(row=i, column=1, value=m).number_format = MONTH_FMT
    c = dt.cell(row=i, column=2, value=f"=DATE(2025,A{i},1)"); c.number_format = DATE_FMT
    c = dt.cell(row=i, column=3, value=f"=EOMONTH(B{i},0)"); c.number_format = DATE_FMT
    dt.cell(row=i, column=4, value=f"=NETWORKDAYS(B{i},C{i})")
    dt.cell(row=i, column=5, value=f"=NETWORKDAYS(B{i},C{i},$H$10:$H${9 + len(hol)})")
    for j in range(1, 6): dt.cell(row=i, column=j).font = BODY
header(dt, 9, ["Ngày lễ 2025 (Tết Dương lịch, nghỉ Tết Âm lịch)"], col=8)
for i, hd in enumerate(hol, start=10):
    c = dt.cell(row=i, column=8, value=hd.to_pydatetime()); c.font = INPUT; c.fill = INPUT_FILL; c.number_format = DATE_FMT
set_widths(dt, [13, 20, 22, 18, 8, 12, 12, 40])
wd_plain = [int(np.busday_count(f"2025-{m:02d}-01", (pd.Timestamp(f"2025-{m:02d}-01") + pd.offsets.MonthEnd(0) + pd.Timedelta(days=1)).strftime("%Y-%m-%d"))) for m in MONTHS]
wd_hol = [int(np.busday_count(f"2025-{m:02d}-01", (pd.Timestamp(f"2025-{m:02d}-01") + pd.offsets.MonthEnd(0) + pd.Timedelta(days=1)).strftime("%Y-%m-%d"),
                              holidays=[h.strftime("%Y-%m-%d") for h in hol])) for m in MONTHS]
meta["date"] = {"networkdays": wd_plain, "networkdays_hol": wd_hol,
                "weekday": [dd.day_name() for dd in dates], "weekday_num": [dd.dayofweek + 1 for dd in dates]}
first = smp.iloc[0]
g = wb.create_sheet("Huong_dan")
guide_table(g, "DEMO B2 — HÀM TEXT VÀ DATE (slide 26, 27)", [
    ("Hàm Text (slide 26)", [
        ("Tách Order_ID",
         "Sheet Demo_Text: E2 =LEFT(A2,2); F2 =MID(A2,3,4); G2 =RIGHT(A2,5). Kéo xuống dòng 7.",
         f"{first.Order_ID} → “HD”, “{first.Order_ID[2:6]}” (năm 25, tháng 01), “{first.Order_ID[-5:]}”.",
         "Gõ =LEN(E2), =LEN(F2), =LEN(G2) ở ô trống: 2, 4, 5."),
        ("TRIM và ghép nhãn",
         "H2 =TRIM(C2); I2 =B2&\" – \"&TRIM(C2). Kéo xuống dòng 7. So độ dài: =LEN(C2) và =LEN(H2).",
         f"“{raws[0]}” → “{sname[smp.Store_Code.iloc[0]]}”; I2 = “{smp.Store_Code.iloc[0]} – {sname[smp.Store_Code.iloc[0]]}”; LEN {len(raws[0])} → {len(sname[smp.Store_Code.iloc[0]])}.",
         "LEN(H2) nhỏ hơn LEN(C2): dấu cách thừa ở đầu, giữa, cuối đã mất."),
        ("TEXT biến số thành chữ",
         "J2: =TEXT(D2,\"#,##0\")&\" đ\", kéo xuống dòng 7. Thử cộng J2 với 1.",
         "J2 hiện dạng “19,000 đ” hoặc “19.000 đ” tùy cài đặt vùng; J2+1 ra #VALUE! vì TEXT trả về chữ, không còn là số.",
         "=ISNUMBER(J2) ra FALSE. Xóa phép thử J2+1 sau khi xem."),
    ]),
    ("Hàm Date và ngày làm việc (slide 27)", [
        ("Từ một ngày suy ra nhiều thông tin",
         "Sheet Demo_Date, dòng 2: B2 =EOMONTH(A2,0); C2 =EOMONTH(A2,-1)+1; D2 =TEXT(A2,\"mm/yyyy\"); E2 =\"Q\"&ROUNDUP(MONTH(A2)/3,0); F2 =TEXT(A2,\"ddd\"); G2 =WEEKDAY(A2,2). Kéo xuống dòng 5. Cột F hiện tên thứ theo ngôn ngữ của Excel (Wed hoặc Th 4).",
         "15/01/2025 → cuối tháng 31/01/2025, đầu tháng 01/01/2025, “01/2025”, Q1, thứ Tư (WEEKDAY = 3). 29/01/2025 (mùng 1 Tết) là thứ Tư. "
         "28/02/2025 → cuối tháng 28/02/2025. 08/03/2025 là thứ Bảy (6).",
         "Dòng 5 (08/03/2025): G5 = 6. WEEKDAY kiểu 2 cho thứ Hai = 1."),
        ("NETWORKDAYS",
         "Khối A10:E12: B10 =DATE(2025,A10,1); C10 =EOMONTH(B10,0); D10 =NETWORKDAYS(B10,C10) (không tính ngày lễ); E10 =NETWORKDAYS(B10,C10,$H$10:$H$15) (trừ danh sách ngày lễ ở H10:H15). Kéo xuống dòng 12.",
         f"Tháng 1: {wd_plain[0]} → {wd_hol[0]} ngày; tháng 2: {wd_plain[1]}; tháng 3: {wd_plain[2]}.",
         "E không bao giờ lớn hơn D ở cả ba tháng."),
    ]),
])
save_both(wb, "B2_Demo_Text_Date", "Demo_Text",
          blank=[("Demo_Text", "E2:J7"), ("Demo_Date", "B2:G5"), ("Demo_Date", "B10:E12")])

# =====================================================================
# 3) HOMEWORK — B2_BTVN_MCI_Mart_T4_2025.xlsx (+ _Answer)
# =====================================================================
# Bài tập về nhà B2 tập trung luyện HÀM đã học trong buổi: mỗi việc một nhóm hàm (tra cứu · text/date · logic ·
# tổng hợp có điều kiện + đối soát · thống kê mô tả + xếp hạng), cuối cùng là 1 câu insight.
# Hai lỗi cài sẵn, chỉ lộ ra khi tra cứu / đối soát: 4 Product_Code dính dấu cách cuối (#N/A) và 3 ô Quantity lưu dạng chữ
# (Revenue vẫn đúng vì phép nhân tự đổi chữ thành số, nhưng SUM/SUMIFS bỏ qua → Tong_SL lệch số hệ thống ở 3 cửa hàng).
# Đề có sẵn khung sheet CuaHang và KPI (ô cần viết công thức để trống, nền xanh nhạt); đáp án điền đủ công thức.
rnd = random.Random(42)
t4 = m_sales[m_sales.Order_ID.str.startswith("HD2504")].copy()
t4["Product_Name"] = t4.Product_Code.map(products.set_index("Product_Code")["Product_Name"])
t4 = t4.sort_values(["Store_Code", "Order_Date", "Order_ID", "Line_No"]).reset_index(drop=True)
hc = ["Order_ID", "Line_No", "Order_Date", "Store_Code", "Customer_ID", "Product_Code", "Product_Name", "Quantity", "Unit_Price"]
t4 = t4[hc]
NT = len(t4)
space_idx = sorted(rnd.sample(list(t4.index), 4))
# 3 ô Quantity dạng chữ: 3 cửa hàng khác nhau, Quantity ≥ 2, không trùng dòng lỗi mã
_cand = t4[(t4.Quantity >= 2) & ~t4.index.isin(space_idx)]
text_idx, _seen = [], set()
for i in rnd.sample(list(_cand.index), len(_cand)):
    if t4.Store_Code[i] not in _seen:
        text_idx.append(i); _seen.add(t4.Store_Code[i])
    if len(text_idx) == 3: break
text_idx = sorted(text_idx)
t4d = t4.copy().astype({"Quantity": object})
t4d.loc[space_idx, "Product_Code"] = t4d.loc[space_idx, "Product_Code"] + " "
for i in text_idx: t4d.at[i, "Quantity"] = str(int(t4.Quantity[i]))

sidx = stores.set_index("Store_Code")
t4["Region"] = t4.Store_Code.map(sidx["Region"]); t4["Store_Name"] = t4.Store_Code.map(sidx["Store_Name"])
t4["Category"] = t4.Product_Code.map(cat); t4["Unit_Cost"] = t4.Product_Code.map(cost)
t4["Revenue"] = t4.Quantity * t4.Unit_Price; t4["COGS"] = t4.Quantity * t4.Unit_Cost; t4["Gross_Margin"] = t4.Revenue - t4.COGS
t4["Thu"] = t4.Order_Date.dt.day_of_week + 1                                          # WEEKDAY(,2): thứ Hai = 1 … Chủ nhật = 7
t4["Loai_ngay"] = np.where(t4.Thu >= 6, "Cuối tuần", "Ngày thường")
t4["Phan_khuc"] = np.select([t4.Unit_Price >= 100000, t4.Unit_Price >= 30000], ["Cao", "Trung"], "Thấp")
DL_Q, DL_R, CX_Q, CX_R = 4, 500000, 6, 800000                                           # ngưỡng Dong_lon (AND) và Can_xac_nhan (OR)
t4["Dong_lon"] = np.where((t4.Quantity >= DL_Q) & (t4.Revenue >= DL_R), "Có", "Không")
t4["Can_xac_nhan"] = np.where((t4.Quantity >= CX_Q) | (t4.Revenue >= CX_R), "Có", "Không")
T4REV, T4COGS = int(t4.Revenue.sum()), int(t4.COGS.sum()); T4ORD = int((t4.Line_No == 1).sum()); T4QTY = int(t4.Quantity.sum())
CATS = ["Đồ uống", "Sữa", "Thực phẩm khô", "Bánh kẹo", "Chăm sóc cá nhân", "Gia dụng"]
t4r = t4.groupby("Region").agg(rev=("Revenue", "sum"), cogs=("COGS", "sum"), orders=("Line_No", lambda s: int((s == 1).sum())))
t4c = t4.groupby("Category").agg(rev=("Revenue", "sum"), cogs=("COGS", "sum")); t4c["gm"] = 1 - t4c.cogs / t4c.rev
t4s = t4.groupby("Store_Code").agg(rows=("Line_No", "size"), qty=("Quantity", "sum"), rev=("Revenue", "sum"),
                                   orders=("Line_No", lambda s: int((s == 1).sum())))
t4s["rank"] = t4s.rev.rank(ascending=False, method="min").astype(int)
S_AVG, S_MED, S_MIN, S_MAX, S_SD = t4s.rev.mean(), t4s.rev.median(), int(t4s.rev.min()), int(t4s.rev.max()), t4s.rev.std()
CANH_BAO = [s for s in t4s.index if t4s.rev[s] < S_AVG - S_SD]
L_AVG, L_MED = t4.Revenue.mean(), t4.Revenue.median()
wk = t4.groupby("Loai_ngay").Revenue.agg(["size", "mean"])
text_by_store = {t4.Store_Code[i]: int(t4.Quantity[i]) for i in text_idx}
WRONG_WEEKEND = int(t4.Order_Date.dt.day_of_week.isin([4, 5]).sum())                   # WEEKDAY(,1) ≥ 6 = thứ Sáu, thứ Bảy
mh = meta["hw"] = {
    "rows": NT, "revenue": T4REV, "orders": T4ORD, "cogs": T4COGS, "qty": T4QTY, "gm_pct": 1 - T4COGS / T4REV, "aov": T4REV / T4ORD,
    "space_rows_excel": [i + 2 for i in space_idx], "space_codes": [t4.Product_Code[i] for i in space_idx],
    "text_qty_rows_excel": [i + 2 for i in text_idx], "text_qty_by_store": text_by_store,
    "by_region": {r: {"rev": int(x.rev), "orders": int(x.orders), "aov": x.rev / x.orders, "gm": 1 - x.cogs / x.rev} for r, x in t4r.iterrows()},
    "by_cat_gm": t4c.gm.to_dict(), "avg_cat_gm": float(t4c.gm.mean()),
    "region_cat": t4.pivot_table(index="Region", columns="Category", values="Revenue", aggfunc="sum").fillna(0).astype(int).to_dict(),
    "by_store": {s: {"rows": int(x.rows), "qty": int(x.qty), "rev": int(x.rev), "orders": int(x.orders), "rank": int(x["rank"])} for s, x in t4s.iterrows()},
    "store_stats": {"avg": S_AVG, "median": S_MED, "min": S_MIN, "max": S_MAX, "stdev": S_SD, "canh_bao": CANH_BAO},
    "line_avg": L_AVG, "line_median": L_MED,
    "weekend": {k: {"rows": int(v["size"]), "avg": float(v["mean"])} for k, v in wk.iterrows()},
    "phan_khuc": t4.Phan_khuc.value_counts().to_dict(),
    "dong_lon": int((t4.Dong_lon == "Có").sum()), "can_xac_nhan": int((t4.Can_xac_nhan == "Có").sum()),
    "wrong_weekend_type1": WRONG_WEEKEND,
}
TOP_S, LOW_S = t4s.rev.idxmax(), t4s.rev.idxmin()
sname_ = sidx["Store_Name"]
SN = lambda s: f"{s} {sname_[s].replace('MCI Mart ', '')}"

TT = lambda c_: f"tblSales_T4[[#This Row],[{c_}]]"
GREEN = TODO_FILL
EXTRA = ["Region", "Store_Name", "Category", "Unit_Cost", "Nhan_CH", "Thang_nam", "Thu", "Loai_ngay",
         "COGS", "Gross_Margin", "Phan_khuc", "Dong_lon", "Can_xac_nhan"]
EXTRA_F = [f"=_xlfn.XLOOKUP({TT('Store_Code')},tblStore[Store_Code],tblStore[Region])",
           f"=INDEX(tblStore[Store_Name],MATCH({TT('Store_Code')},tblStore[Store_Code],0))",
           f"=_xlfn.XLOOKUP({TT('Product_Code')},tblProduct[Product_Code],tblProduct[Category])",
           f"=_xlfn.XLOOKUP({TT('Product_Code')},tblProduct[Product_Code],tblProduct[Unit_Cost])",
           f'={TT("Store_Code")}&" – "&{TT("Store_Name")}',
           f'=TEXT({TT("Order_Date")},"mm/yyyy")',
           f"=WEEKDAY({TT('Order_Date')},2)",
           f'=IF({TT("Thu")}>=6,"Cuối tuần","Ngày thường")',
           f"={TT('Quantity')}*{TT('Unit_Cost')}",
           f"={TT('Revenue')}-{TT('COGS')}",
           f'=_xlfn.IFS({TT("Unit_Price")}>=100000,"Cao",{TT("Unit_Price")}>=30000,"Trung",TRUE,"Thấp")',
           f'=IF(AND({TT("Quantity")}>={DL_Q},{TT("Revenue")}>={DL_R}),"Có","Không")',
           f'=IF(OR({TT("Quantity")}>={CX_Q},{TT("Revenue")}>={CX_R}),"Có","Không")']
EXTRA_FMT = {"Unit_Cost": NUM_FMT, "COGS": NUM_FMT, "Gross_Margin": NUM_FMT, "Thu": "0"}

def hw_sales(wb, answer):
    ws = wb.create_sheet("Sales")
    cols = hc + ["Revenue"] + (EXTRA if answer else [])
    header(ws, 1, cols)
    write_rows(ws, t4[hc] if answer else t4d[hc], 2, {"Order_Date": DATE_FMT, "Unit_Price": NUM_FMT})
    fs = [f"={TT('Quantity')}*{TT('Unit_Price')}"] + (EXTRA_F if answer else [])
    names = ["Revenue"] + (EXTRA if answer else [])
    for i in range(2, NT + 2):
        for j, (f, nm) in enumerate(zip(fs, names), start=len(hc) + 1):
            c = ws.cell(row=i, column=j, value=f); c.font = BODY
            c.number_format = NUM_FMT if nm == "Revenue" else EXTRA_FMT.get(nm, "General")
    add_table(ws, "tblSales_T4", len(cols), NT); ws.freeze_panes = "A2"
    set_widths(ws, [15, 7, 12, 10, 11, 12, 40, 9, 11, 12] + ([9, 20, 16, 10, 26, 10, 6, 12, 12, 13, 10, 9, 13] if answer else []))

def hw_ref(wb):
    s_ = wb.create_sheet("Store"); table_df(s_, stores, "tblStore", {"Open_Date": DATE_FMT}, [11, 24, 13, 9, 11, 12])
    p_ = wb.create_sheet("Product"); table_df(p_, products, "tblProduct", {"Unit_Price": NUM_FMT, "Unit_Cost": NUM_FMT}, [13, 40, 18, 12, 12])
    sh = wb.create_sheet("So_lieu_he_thong")
    sh["A1"] = "SỐ LIỆU HỆ THỐNG BÁN HÀNG — THÁNG 4/2025 (theo cửa hàng)"; sh["A1"].font = TITLE
    sh["A2"] = "Kế toán chốt từ hệ thống. Bảng CuaHang của bạn phải khớp các con số này. Không sửa sheet này."; sh["A2"].font = NOTE
    header(sh, 4, ["Store_Code", "So_dong", "Tong_SL", "Doanh_thu"])
    for i, (s, x) in enumerate(t4s.iterrows(), start=5):
        for j, v in enumerate([s, int(x.rows), int(x.qty), int(x.rev)], start=1):
            c = sh.cell(row=i, column=j, value=v); c.font = BODY
            if j > 1: c.number_format = NUM_FMT
    tr = 5 + len(t4s)
    sh.cell(row=tr, column=1, value="Tổng").font = BOLD
    for j, v in enumerate([NT, T4QTY, T4REV], start=2):
        c = sh.cell(row=tr, column=j, value=v); c.font = BOLD; c.number_format = NUM_FMT
    set_widths(sh, [12, 10, 10, 14])

NS = len(t4s); R0, R1 = 5, 4 + NS; RT = R1 + 1                                          # CuaHang: dòng 5–16, Tổng dòng 17
ST0 = RT + 3                                                                             # khối thống kê bắt đầu dòng 20
STAT = [("Trung bình", "AVERAGE"), ("Trung vị", "MEDIAN"), ("Thấp nhất", "MIN"), ("Cao nhất", "MAX"), ("Độ lệch chuẩn", "_xlfn.STDEV.S")]
LN0 = ST0 + len(STAT) + 2                                                                # khối doanh thu mỗi dòng hàng
SYS = f"So_lieu_he_thong!$A${R0}:$A${R1}"

def hw_cuahang(wb, answer):
    ws = wb.create_sheet("CuaHang")
    ws["A1"] = "ĐỐI SOÁT VÀ XẾP HẠNG THEO CỬA HÀNG — THÁNG 4/2025"; ws["A1"].font = TITLE
    ws["A2"] = ("Ô nền xanh nhạt: bạn viết công thức (một công thức ở dòng đầu rồi kéo xuống). Xem De_bai, việc 4 và việc 5."
                if not answer else "Đáp án: mọi ô là công thức, kéo từ dòng 5.")
    ws["A2"].font = NOTE
    header(ws, 4, ["Store_Code", "Store_Name", "Region", "So_dong", "Tong_SL", "Doanh_thu", "Chenh_SL", "Chenh_DT", "Hang", "Canh_bao"])
    stat_ref = lambda k: f"$B${ST0 + 1 + k}"
    for i, s in enumerate(t4s.index, start=R0):
        ws.cell(row=i, column=1, value=s).font = BODY
        fs = [f"=_xlfn.XLOOKUP($A{i},tblStore[Store_Code],tblStore[Store_Name])",
              f"=_xlfn.XLOOKUP($A{i},tblStore[Store_Code],tblStore[Region])",
              f"=COUNTIFS(tblSales_T4[Store_Code],$A{i})",
              f"=SUMIFS(tblSales_T4[Quantity],tblSales_T4[Store_Code],$A{i})",
              f"=SUMIFS(tblSales_T4[Revenue],tblSales_T4[Store_Code],$A{i})",
              f"=E{i}-_xlfn.XLOOKUP($A{i},{SYS},So_lieu_he_thong!$C${R0}:$C${R1})",
              f"=F{i}-_xlfn.XLOOKUP($A{i},{SYS},So_lieu_he_thong!$D${R0}:$D${R1})",
              f"=_xlfn.RANK.EQ(F{i},$F${R0}:$F${R1},0)",
              f'=IF(F{i}<{stat_ref(0)}-{stat_ref(4)},"Cần chú ý","")']
        for j, f in enumerate(fs, start=2):
            c = ws.cell(row=i, column=j, value=f if answer else None); c.font = BODY
            if j in (4, 5, 6, 7, 8): c.number_format = NUM_FMT
            if not answer: c.fill = GREEN
    ws.cell(row=RT, column=1, value="Tổng").font = BOLD
    for j in range(4, 9):
        col = get_column_letter(j)
        c = ws.cell(row=RT, column=j, value=f"=SUM({col}{R0}:{col}{R1})" if answer else None); c.font = BOLD; c.number_format = NUM_FMT
        if not answer: c.fill = GREEN
    ws.cell(row=ST0, column=1, value="Thống kê Doanh_thu của 12 cửa hàng (cột F)").font = BOLD
    for k, (lab, fn) in enumerate(STAT, start=1):
        ws.cell(row=ST0 + k, column=1, value=lab).font = BODY
        c = ws.cell(row=ST0 + k, column=2, value=f"={fn}($F${R0}:$F${R1})" if answer else None); c.font = BODY; c.number_format = NUM_FMT
        if not answer: c.fill = GREEN
    ws.cell(row=LN0, column=1, value="Doanh thu mỗi dòng hàng (cột Revenue của tblSales_T4)").font = BOLD
    for k, (lab, fn) in enumerate(STAT[:2], start=1):
        ws.cell(row=LN0 + k, column=1, value=lab).font = BODY
        c = ws.cell(row=LN0 + k, column=2, value=f"={fn}(tblSales_T4[Revenue])" if answer else None); c.font = BODY; c.number_format = NUM_FMT
        if not answer: c.fill = GREEN
    set_widths(ws, [16, 22, 9, 10, 10, 14, 10, 12, 7, 12])

K1H, K2H, K3H = 4, 12, 20                                                                # dòng tiêu đề 3 bảng KPI

def hw_kpi(wb, answer):
    kp = wb.create_sheet("KPI")
    kp["A1"] = "KPI THÁNG 4/2025"; kp["A1"].font = TITLE
    kp["A2"] = ("Ô nền xanh nhạt: bạn viết công thức. Xem De_bai, việc 4." if not answer else "Đáp án."); kp["A2"].font = NOTE
    kp.cell(row=K1H - 1, column=1, value="Bảng 1 — Doanh thu (VNĐ) Miền × Ngành hàng: MỘT công thức SUMIFS ở B5, kéo ra B5:G7").font = BOLD
    header(kp, K1H, ["Miền"] + CATS + ["Tổng"])
    for i, reg in enumerate(REGIONS + ["Tổng"], start=K1H + 1):
        kp.cell(row=i, column=1, value=reg).font = BOLD if reg == "Tổng" else BODY
        for j in range(2, 9):
            col = get_column_letter(j)
            f = (f"=SUMIFS(tblSales_T4[Revenue],tblSales_T4[Region],$A{i},tblSales_T4[Category],{col}${K1H})" if reg != "Tổng" and j < 8
                 else (f"=SUM(B{i}:G{i})" if j == 8 else f"=SUM({col}{K1H + 1}:{col}{K1H + 3})"))
            c = kp.cell(row=i, column=j, value=f if answer else None); c.font = BOLD if reg == "Tổng" else BODY; c.number_format = NUM_FMT
            if not answer: c.fill = GREEN
    kp.cell(row=K2H - 1, column=1, value="Bảng 2 — Theo Miền").font = BOLD
    header(kp, K2H, ["Miền", "Doanh thu", "Số đơn", "AOV", "Gross Margin %"])
    a, b = K2H + 1, K2H + 3
    for i, reg in enumerate(REGIONS + ["Tổng"], start=K2H + 1):
        kp.cell(row=i, column=1, value=reg).font = BOLD if reg == "Tổng" else BODY
        fs = ([f"=SUMIFS(tblSales_T4[Revenue],tblSales_T4[Region],$A{i})", f"=COUNTIFS(tblSales_T4[Region],$A{i},tblSales_T4[Line_No],1)",
               f"=B{i}/C{i}", f"=SUMIFS(tblSales_T4[Gross_Margin],tblSales_T4[Region],$A{i})/B{i}"] if reg != "Tổng"
              else [f"=SUM(B{a}:B{b})", f"=SUM(C{a}:C{b})", f"=B{i}/C{i}", f"=SUM(tblSales_T4[Gross_Margin])/B{i}"])
        for j, f in enumerate(fs, start=2):
            c = kp.cell(row=i, column=j, value=f if answer else None); c.font = BOLD if reg == "Tổng" else BODY
            c.number_format = PCT_FMT if j == 5 else NUM_FMT
            if not answer: c.fill = GREEN
    kp.cell(row=K3H - 1, column=1, value="Bảng 3 — Doanh thu bình quân mỗi dòng hàng: ngày thường và cuối tuần").font = BOLD
    header(kp, K3H, ["Loại ngày", "Số dòng", "Doanh thu bình quân"])
    for i, lab in enumerate(["Ngày thường", "Cuối tuần", "Tổng"], start=K3H + 1):
        kp.cell(row=i, column=1, value=lab).font = BOLD if lab == "Tổng" else BODY
        fs = ([f"=COUNTIFS(tblSales_T4[Loai_ngay],$A{i})", f"=AVERAGEIFS(tblSales_T4[Revenue],tblSales_T4[Loai_ngay],$A{i})"] if lab != "Tổng"
              else [f"=SUM(B{K3H + 1}:B{K3H + 2})", "=AVERAGE(tblSales_T4[Revenue])"])
        for j, f in enumerate(fs, start=2):
            c = kp.cell(row=i, column=j, value=f if answer else None); c.font = BOLD if lab == "Tổng" else BODY; c.number_format = NUM_FMT
            if not answer: c.fill = GREEN
    set_widths(kp, [14, 14, 14, 16, 16, 18, 14, 16])

# ----------------------------------------------------------------- Đề
WKN, WKD = mh["weekend"]["Ngày thường"], mh["weekend"]["Cuối tuần"]
TASKS = [
    ("1", "Tra cứu: XLOOKUP, INDEX + MATCH, LEN, TRIM (slide 20–24) — thêm 4 cột vào tblSales_T4", [
        ("Cột Region", "Thêm cột Region: XLOOKUP theo Store_Code, lấy Region từ tblStore. Excel 2016/2019 chưa có XLOOKUP thì dùng INDEX + MATCH như bước 1.2.",
         f"Cột Region điền đủ {vn(NT)} dòng.", "Lọc cột Region: đúng 3 mục Bắc, Trung, Nam."),
        ("Cột Store_Name", "Thêm cột Store_Name bằng INDEX kết hợp MATCH (bắt buộc, kể cả khi máy có XLOOKUP, để tập cả hai cách): "
         "=INDEX(tblStore[Store_Name],MATCH([@[Store_Code]],tblStore[Store_Code],0))",
         f"Cột Store_Name điền đủ {vn(NT)} dòng.", "Lọc cột Store_Name: đúng 12 cửa hàng."),
        ("Cột Category, Unit_Cost", "Thêm hai cột Category và Unit_Cost: tra theo Product_Code từ tblProduct (XLOOKUP, hoặc INDEX + MATCH).",
         f"Hai cột điền đủ {vn(NT)} dòng.", "Lọc cột Category: đúng 6 mục (sau khi xong bước 1.4)."),
        ("Xử lý ô #N/A", "Có ô #N/A thì tìm nguyên nhân bằng LEN của mã (mã đúng dài 4 ký tự) và sửa bằng TRIM. Không dùng IFERROR để che.",
         "Không ô nào #N/A; công thức không bọc IFERROR.", "Lọc lại 4 cột vừa thêm: không còn #N/A."),
    ]),
    ("2", "Hàm Text và Date: &, TEXT, WEEKDAY (slide 26–27) — thêm 4 cột", [
        ("Cột Nhan_CH", "Ghép mã và tên cửa hàng bằng &, có dấu gạch ở giữa, ví dụ “ST01 – MCI Mart Cầu Giấy”.",
         "Mỗi dòng có nhãn dạng “ST01 – MCI Mart Cầu Giấy”.", "Lọc cột Nhan_CH: đúng 12 mục."),
        ("Cột Thang_nam", "Dùng TEXT để đổi Order_Date thành chữ dạng tháng/năm: “04/2025”.",
         "Cả cột chỉ có một giá trị “04/2025”.", "Lọc cột Thang_nam: đúng 1 mục."),
        ("Cột Thu", "Dùng WEEKDAY với kiểu 2 (thứ Hai = 1 … Chủ nhật = 7).",
         "Cột Thu là số từ 1 đến 7.", "Ô 01/04/2025 (thứ Ba) ra 2."),
        ("Cột Loai_ngay", "Dùng IF trên cột Thu: từ 6 trở lên là “Cuối tuần”, còn lại “Ngày thường”.",
         f"Có {vn(WKD['rows'])} dòng “Cuối tuần”.", f"Nếu ra {vn(WRONG_WEEKEND)} dòng cuối tuần: bạn quên kiểu 2 trong WEEKDAY."),
    ]),
    ("3", "Hàm logic: IF, IFS, AND, OR (slide 7–8) — thêm 5 cột", [
        ("Cột COGS, Gross_Margin", "COGS = Quantity × Unit_Cost; Gross_Margin = Revenue − COGS.",
         f"Tổng COGS = {vn(T4COGS)} VNĐ.", "Ô Total hoặc Status Bar cột COGS."),
        ("Cột Phan_khuc", "IFS theo Unit_Price: ≥ 100.000 “Cao”, ≥ 30.000 “Trung”, còn lại “Thấp”. Excel 2016 chưa có IFS: dùng IF lồng nhau.",
         "Phan_khuc chỉ có Cao, Trung, Thấp.", "Cao " + vn(mh["phan_khuc"]["Cao"]) + " · Trung " + vn(mh["phan_khuc"]["Trung"]) + " · Thấp " + vn(mh["phan_khuc"]["Thấp"]) + " dòng."),
        ("Cột Dong_lon", f"Dòng hàng lớn khi CÙNG LÚC Quantity ≥ {DL_Q} VÀ Revenue ≥ {vn(DL_R)}: dùng IF kết hợp AND, ra “Có” hoặc “Không”.",
         f"Có {vn(mh['dong_lon'])} dòng “Có”.", "Đếm bằng COUNTIF(tblSales_T4[Dong_lon],\"Có\")."),
        ("Cột Can_xac_nhan", f"Cần gọi cửa hàng xác nhận khi Quantity ≥ {CX_Q} HOẶC Revenue ≥ {vn(CX_R)}: dùng IF kết hợp OR.",
         f"Có {vn(mh['can_xac_nhan'])} dòng “Có”.", "Đếm bằng COUNTIF như bước 3.3."),
    ]),
    ("4", "Tổng hợp có điều kiện và đối soát: COUNTIFS, SUMIFS, AVERAGEIFS (slide 15–17)", [
        ("CuaHang: tra tên và miền", "Sheet CuaHang có sẵn 12 mã ở cột A. Ô B5, C5: tra Store_Name, Region từ tblStore. Kéo xuống dòng 16.",
         "B5:C16 điền đủ tên và miền.", "Không ô nào #N/A."),
        ("CuaHang: số dòng, số lượng, doanh thu", "D5 COUNTIFS (số dòng), E5 SUMIFS cột Quantity, F5 SUMIFS cột Revenue, đều theo $A5. Kéo xuống dòng 16; dòng 17 là Tổng.",
         f"Doanh thu Tổng (F17) = {vn(T4REV)} VNĐ.", f"Số dòng Tổng (D17) = {vn(NT)}."),
        ("CuaHang: đối soát với hệ thống", "G5 = Tong_SL của bạn trừ Tong_SL ở sheet So_lieu_he_thong (tra theo $A5); H5 tương tự cho Doanh_thu. Kéo xuống. Cửa hàng nào lệch, vì sao?",
         "Bạn chỉ ra được cửa hàng lệch và nguyên nhân (ghi vào sheet Insight).", "Gợi ý: so COUNT của cột Quantity với số dòng."),
        ("Sửa lỗi số lượng", "Sửa các ô gây lệch bằng VALUE (slide 24), rồi xem lại cột G.",
         f"G5:H16 bằng 0 ở cả 12 cửa hàng; Tong_SL Tổng (E17) = {vn(T4QTY)}.", f"COUNT(tblSales_T4[Quantity]) = {vn(NT)}."),
        ("KPI Bảng 1: Miền × Ngành", "Sheet KPI, ô B5: MỘT công thức SUMIFS (dùng $ hỗn hợp). Kéo xuống B7, rồi chọn B5:G7 và bấm Ctrl + R để điền sang phải. Không kéo nút điền sang phải: tên cột của Table sẽ trượt theo (tblSales_T4[Revenue] thành [Region]…). Thêm dòng 8 và cột H là Tổng.",
         f"H8 = {vn(T4REV)} VNĐ.", "Ctrl + ` (hiện công thức): các ô chỉ khác nhau ở địa chỉ $A… và …$4."),
        ("KPI Bảng 2: theo Miền", "Dòng 13–15: Doanh thu (SUMIFS), Số đơn (COUNTIFS thêm Line_No = 1), AOV = Doanh thu ÷ Số đơn, Gross Margin % = SUMIFS(Gross_Margin) ÷ Doanh thu. Dòng 16 Tổng: tổng ÷ tổng.",
         f"Dòng Tổng: {vn(T4ORD)} đơn · AOV {vn(T4REV / T4ORD)} VNĐ · Gross Margin {pct(1 - T4COGS / T4REV)}.", f"Số đơn Tổng nhỏ hơn số dòng ({vn(NT)})."),
        ("KPI Bảng 3: AVERAGEIFS", "Dòng 21–22: Số dòng (COUNTIFS) và Doanh thu bình quân mỗi dòng hàng (AVERAGEIFS theo Loai_ngay). Dòng 23 Tổng: B23 là SUM số dòng; C23 là AVERAGE của cả cột Revenue (tblSales_T4[Revenue]), không lấy trung bình hay cộng hai ô C21:C22.",
         f"Ngày thường {vn(WKN['avg'])} VNĐ · Cuối tuần {vn(WKD['avg'])} VNĐ · Tổng (C23) {vn(L_AVG)} VNĐ.", f"Số dòng hai loại ngày cộng lại = {vn(NT)}."),
    ]),
    ("5", "Thống kê mô tả và xếp hạng: AVERAGE, MEDIAN, MIN, MAX, STDEV.S, RANK.EQ (slide 11–13)", [
        ("Thống kê 12 cửa hàng", f"Sheet CuaHang, B{ST0 + 1}:B{ST0 + 5}: AVERAGE, MEDIAN, MIN, MAX, STDEV.S của cột Doanh_thu (F5:F16).",
         f"Trung bình {vn(S_AVG)} · Trung vị {vn(S_MED)} · Độ lệch chuẩn {vn(S_SD)} VNĐ.", f"Thấp nhất {vn(S_MIN)} · Cao nhất {vn(S_MAX)}."),
        ("Xếp hạng", "Cột I (Hang): RANK.EQ doanh thu của từng cửa hàng trong F5:F16, từ cao xuống thấp. Khóa vùng bằng $.",
         f"Hạng 1 là {SN(TOP_S)}; hạng 12 là {SN(LOW_S)}.", "Cột Hang có đủ các số từ 1 đến 12, không số nào lặp."),
        ("Cảnh báo", "Cột J (Canh_bao): IF doanh thu nhỏ hơn Trung bình trừ Độ lệch chuẩn thì ghi “Cần chú ý”, còn lại để trống. Tham chiếu ô thống kê bằng $.",
         f"{len(CANH_BAO)} cửa hàng “Cần chú ý”.", "Đếm bằng COUNTIF(J5:J16,\"Cần chú ý\")."),
        ("Trung bình hay trung vị?", f"B{LN0 + 1}:B{LN0 + 2}: AVERAGE và MEDIAN của cột Revenue (mỗi dòng hàng).",
         f"Trung bình {vn(L_AVG)} · Trung vị {vn(L_MED)} VNĐ.", "Trung bình lớn hơn trung vị: phân phối lệch phải (slide 11–12)."),
    ]),
    ("6", "Viết insight", [
        ("Lỗi đã sửa", "Sheet Insight: ghi 2 lỗi bạn đã sửa (loại lỗi · số ô · cách phát hiện · cách sửa).",
         "Có đủ 2 lỗi: mã thừa dấu cách và số lượng dạng chữ.", "Mỗi lỗi nêu được cách phát hiện (LEN, đối soát)."),
        ("1 câu insight", "Viết 1 câu dùng ít nhất một con số ở việc 4 hoặc 5: con số có so sánh · nguyên nhân khả dĩ · hàm ý.",
         "1 câu đủ ba phần; con số khớp bảng của bạn.", "Câu có chữ chỉ nguyên nhân (do, vì) và chữ chỉ việc cần làm (nên, cần)."),
    ]),
]
SELF_CHECK = [f"Không còn ô #N/A; COUNT(tblSales_T4[Quantity]) = {vn(NT)} dòng",
              f"CuaHang: Chenh_SL và Chenh_DT bằng 0 ở cả 12 cửa hàng; Tổng {vn(NT)} dòng · {vn(T4QTY)} · {vn(T4REV)} VNĐ",
              f"KPI: H8 = B16 = {vn(T4REV)} VNĐ · {vn(T4ORD)} đơn · AOV {vn(T4REV / T4ORD)} · Gross Margin {pct(1 - T4COGS / T4REV)}",
              f"Tổng COGS = {vn(T4COGS)} VNĐ · {vn(WKD['rows'])} dòng cuối tuần · Dong_lon {vn(mh['dong_lon'])} · Can_xac_nhan {vn(mh['can_xac_nhan'])}",
              f"Hạng 1 {SN(TOP_S)}; {len(CANH_BAO)} cửa hàng “Cần chú ý”; trung vị doanh thu cửa hàng {vn(S_MED)}"]

wb = Workbook(); de = wb.active; de.title = "De_bai"
hw_sales(wb, False); hw_ref(wb); hw_cuahang(wb, False); hw_kpi(wb, False)
ins_ = wb.create_sheet("Insight"); ins_["A1"] = "INSIGHT VÀ LỖI ĐÃ SỬA (việc 6)"; ins_["A1"].font = TITLE
ins_["A3"] = "Lỗi đã sửa (loại lỗi · số ô · cách phát hiện · cách sửa):"; ins_["A3"].font = BOLD
ins_["A8"] = "Câu insight (con số có so sánh · nguyên nhân khả dĩ · hàm ý):"; ins_["A8"].font = BOLD
set_widths(ins_, [120])
de["A1"] = "BÀI TẬP VỀ NHÀ BUỔI 2 (BẮT BUỘC) — LUYỆN HÀM TRÊN DỮ LIỆU THÁNG 4/2025"; de["A1"].font = TITLE
de["A2"] = ("Nộp trước Buổi 3. Đặt tên file: B2_BTVN_<HoTen>.xlsx (làm ngay trên file này). Tình huống: hệ thống POS vừa xuất dữ liệu bán hàng tháng 4/2025 (sheet Sales, "
            f"Table tblSales_T4, {vn(NT)} dòng); kế toán gửi số tổng theo cửa hàng (sheet So_lieu_he_thong). Trưởng phòng Kinh doanh cần bảng theo dõi tháng 4 trước họp giao ban. "
            "Mỗi việc luyện một nhóm hàm của Buổi 2; trong dữ liệu có lỗi, chỉ lộ ra khi tra cứu và đối soát. "
            "Bài tập dượt cho bài capstone: tiêu chí C2 (đối soát với số hệ thống) và C4 (KPI tính đúng định nghĩa).")
de["A2"].font = NOTE; de["A2"].alignment = Alignment(wrap_text=True, vertical="top"); de.merge_cells("A2:E2"); de.row_dimensions[2].height = 54
de["A3"] = "Nộp bài tại https://hocvien.mcivietnam.com/auth#/ — Tài khoản: email bạn đăng ký tại MCI · Mật khẩu: hv12345678"; de["A3"].font = BOLD
GROUP_FILL = PatternFill("solid", fgColor="D9E2F3")
header(de, 5, ["#", "Bước", "Yêu cầu", "Kết quả kỳ vọng", "Tự kiểm tra nhanh"])
r = 6
for num, title, steps in TASKS:
    for j in range(1, 6): de.cell(row=r, column=j).fill = GROUP_FILL
    de.cell(row=r, column=1, value=num).font = BOLD; de.cell(row=r, column=2, value=title).font = BOLD
    r += 1
    for k, step_ in enumerate(steps, start=1):
        for j, val in enumerate((f"{num}.{k}",) + step_, start=1):
            c = de.cell(row=r, column=j, value=val); c.font = BODY; c.alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
kr = r + 1
de.cell(row=kr, column=1, value="Tự kiểm tra trước khi nộp").font = BOLD
for i, tx in enumerate(SELF_CHECK, start=kr + 1):
    de.cell(row=i, column=2, value="☐ " + tx).font = BODY
de.cell(row=kr + len(SELF_CHECK) + 2, column=1,
        value="Gợi ý: xem handout B2 và các file Demo của buổi (Demo/B2_Demo_Lookup.xlsx, B2_Demo_Logic.xlsx, B2_Demo_SUMIFS.xlsx, B2_Demo_ThongKe.xlsx, B2_Demo_Text_Date.xlsx).").font = NOTE
set_widths(de, [6, 24, 60, 46, 46]); de.freeze_panes = "A6"
wb.active = 0
for w_ in wb.worksheets: w_.sheet_view.tabSelected = w_.title == "De_bai"
wb.save(f"{HW}/B2_BTVN_MCI_Mart_T4_2025.xlsx")

# ----------------------------------------------------------------- Đáp án
wb = Workbook(); wb.remove(wb.active)
hw_sales(wb, True); hw_ref(wb); hw_cuahang(wb, True); hw_kpi(wb, True)
kt = wb.create_sheet("Kiem_tra")
kt["A1"] = "KIỂM TRA / ĐỐI SOÁT — Bài tập về nhà B2"; kt["A1"].font = TITLE
kt["A2"] = "Chấm bài: so từng chỉ tiêu của học viên với cột Đáp án."; kt["A2"].font = NOTE
header(kt, 4, ["Chỉ tiêu", "", "Kết quả (công thức)", "Đáp án", "Khớp?"])
cnt = lambda col, v: f'=COUNTIF(tblSales_T4[{col}],"{v}")'
hchecks = [("Số dòng dữ liệu", "=ROWS(tblSales_T4[Order_ID])", NT, NUM_FMT),
           ("Số ô Quantity là số (COUNT)", "=COUNT(tblSales_T4[Quantity])", NT, NUM_FMT),
           ("Số ô #N/A (Region, Store_Name, Category, Unit_Cost)",
            "=SUMPRODUCT(--ISNA(tblSales_T4[Region]))+SUMPRODUCT(--ISNA(tblSales_T4[Store_Name]))+SUMPRODUCT(--ISNA(tblSales_T4[Category]))+SUMPRODUCT(--ISNA(tblSales_T4[Unit_Cost]))", 0, "0"),
           ("Tổng số lượng", "=SUM(tblSales_T4[Quantity])", T4QTY, NUM_FMT),
           ("Tổng doanh thu (VNĐ)", "=SUM(tblSales_T4[Revenue])", T4REV, NUM_FMT),
           ("Tổng COGS (VNĐ)", "=SUM(tblSales_T4[COGS])", T4COGS, NUM_FMT),
           ("Số dòng Cuối tuần", cnt("Loai_ngay", "Cuối tuần"), WKD["rows"], NUM_FMT),
           ("Phan_khuc Cao (số dòng)", cnt("Phan_khuc", "Cao"), mh["phan_khuc"]["Cao"], NUM_FMT),
           ("Dong_lon = Có (AND)", cnt("Dong_lon", "Có"), mh["dong_lon"], NUM_FMT),
           ("Can_xac_nhan = Có (OR)", cnt("Can_xac_nhan", "Có"), mh["can_xac_nhan"], NUM_FMT),
           ("CuaHang: tổng |chênh lệch| SL và DT", f"=SUMPRODUCT(ABS(CuaHang!G{R0}:H{R1}))", 0, NUM_FMT),
           ("CuaHang: doanh thu Tổng", f"=CuaHang!F{RT}", T4REV, NUM_FMT),
           ("CuaHang: trung vị doanh thu cửa hàng", f"=CuaHang!B{ST0 + 2}", S_MED, NUM_FMT),
           ("CuaHang: độ lệch chuẩn (STDEV.S)", f"=CuaHang!B{ST0 + 5}", S_SD, NUM_FMT),
           ("CuaHang: hạng của " + TOP_S, f"=INDEX(CuaHang!I{R0}:I{R1},MATCH(\"{TOP_S}\",CuaHang!A{R0}:A{R1},0))", 1, "0"),
           ("CuaHang: số cửa hàng Cần chú ý", f'=COUNTIF(CuaHang!J{R0}:J{R1},"Cần chú ý")', len(CANH_BAO), "0"),
           ("Doanh thu mỗi dòng: trung vị", f"=CuaHang!B{LN0 + 2}", L_MED, NUM_FMT),
           ("KPI Bảng 1: Tổng (H8)", f"=KPI!H{K1H + 4}", T4REV, NUM_FMT),
           ("KPI Bảng 2: Tổng số đơn", f"=KPI!C{K2H + 4}", T4ORD, NUM_FMT),
           ("KPI Bảng 2: AOV tháng 4", f"=KPI!D{K2H + 4}", T4REV / T4ORD, NUM_FMT),
           ("KPI Bảng 2: Gross Margin % tháng 4", f"=KPI!E{K2H + 4}", 1 - T4COGS / T4REV, "0.00%"),
           ("KPI Bảng 3: bình quân Cuối tuần", f"=KPI!C{K3H + 2}", WKD["avg"], NUM_FMT)]
for rr, (label, f, exp, fmt) in enumerate(hchecks, start=5):
    kt.cell(row=rr, column=1, value=label).font = BODY
    c = kt.cell(row=rr, column=3, value=f); c.number_format = fmt; c.font = BODY
    c = kt.cell(row=rr, column=4, value=exp); c.number_format = fmt; c.font = INPUT
    kt.cell(row=rr, column=5, value=f'=IF(ROUND(C{rr},6)=ROUND(D{rr},6),"✔","✘")').font = BODY
set_widths(kt, [44, 2, 20, 16, 8])
ea = wb.create_sheet("Dap_an_loi")
ea["A1"] = "ĐÁP ÁN — LỖI CÀI SẴN VÀ LỖI HAY GẶP"; ea["A1"].font = TITLE
AVG_AOV = sum(x["aov"] for x in mh["by_region"].values()) / len(mh["by_region"]); AVG_GM = sum(x["gm"] for x in mh["by_region"].values()) / len(mh["by_region"])
tq = ", ".join(f"{s} (thiếu {q})" for s, q in sorted(text_by_store.items()))
rows = [("#", "Lỗi", "Vị trí / dấu hiệu", "Cách sửa"),
        (1, f"Cài sẵn: {len(space_idx)} mã Product_Code có dấu cách thừa ở cuối", "Dòng " + ", ".join(str(i + 2) for i in space_idx) + " của sheet Sales (mã "
         + ", ".join(t4.Product_Code[i] for i in space_idx) + "); XLOOKUP (hoặc INDEX/MATCH) ra #N/A ở Category, Unit_Cost; LEN = 5",
         "TRIM (cột phụ hoặc Find & Replace dấu cách); không dùng IFERROR để che"),
        (2, f"Cài sẵn: {len(text_idx)} ô Quantity lưu dạng chữ", "Dòng " + ", ".join(str(i + 2) for i in text_idx) + f" của sheet Sales. Revenue vẫn đúng (phép nhân tự đổi chữ thành số) "
         f"nhưng SUMIFS bỏ qua → CuaHang!G lệch ở {tq}; COUNT(Quantity) = {vn(NT - len(text_idx))} ≠ {vn(NT)}",
         "VALUE (cột phụ rồi dán giá trị) hoặc gõ lại số; kiểm lại COUNT = số dòng"),
        (3, "WEEKDAY thiếu kiểu 2", f"Chủ nhật = 1, thứ Bảy = 7 → “≥ 6” bắt nhầm thứ Sáu, thứ Bảy: {vn(WRONG_WEEKEND)} dòng cuối tuần thay vì {vn(WKD['rows'])}", "Thêm kiểu 2: WEEKDAY(ngày,2)"),
        (4, "Tổng Miền × Ngành không khớp tổng doanh thu", "Quên $ hỗn hợp: kéo sang phải, tiêu chí Miền trôi", "$A5 (khóa cột) và B$4 (khóa dòng)"),
        (5, "Số đơn = số dòng", f"Ra {vn(NT)} thay vì {vn(T4ORD)}", "COUNTIFS thêm điều kiện Line_No = 1"),
        (6, "AOV / GM% dòng Tổng = AVERAGE các miền", f"AOV trung bình ba miền = {vn(AVG_AOV)} ≠ {vn(T4REV / T4ORD)}; GM% trung bình ba miền = {pct(AVG_GM, 2)} ≠ {pct(1 - T4COGS / T4REV, 2)}", "Tổng ÷ tổng"),
        (7, "Kéo nút điền sang phải ở Bảng 1", "Tên cột của Table trượt theo: C5 thành SUMIFS(tblSales_T4[Region],tblSales_T4[Store_Name],…) → ô ra 0 hoặc lỗi, Tổng không khớp", "Kéo xuống, rồi Ctrl + R (hoặc Copy → Paste) sang phải; hoặc khóa cột: tblSales_T4[[Revenue]:[Revenue]]"),
        (8, "RANK.EQ không khóa vùng", "Kéo xuống thì vùng trôi theo: hạng lặp hoặc sai ở các dòng dưới", "$F$5:$F$16"),
        (9, "Cảnh báo không khóa ô thống kê", "Kéo xuống thì ô Trung bình, Độ lệch chuẩn trôi: “Cần chú ý” sai cửa hàng", f"$B${ST0 + 1} và $B${ST0 + 5}")]
for i, rr in enumerate(rows, start=3):
    for j, val in enumerate(rr, start=1):
        c = ea.cell(row=i, column=j, value=val); c.font = HDR_FONT if i == 3 else BODY
        if i == 3: c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="top")
ea.cell(row=3 + len(rows) + 1, column=1,
        value="Học viên dùng Excel 2016/2019: INDEX + MATCH thay XLOOKUP và IF lồng thay IFS được chấm như nhau; so kết quả, không so tên hàm. Riêng Store_Name bắt buộc INDEX + MATCH.").font = NOTE
set_widths(ea, [4, 40, 56, 44])
lo = t4s.loc[LOW_S]; top = t4s.loc[TOP_S]
lo_lpo, top_lpo = lo.rows / lo.orders, top.rows / top.orders
assert CANH_BAO == [LOW_S] and lo.orders < top.orders and lo.rev / lo.orders < T4REV / T4ORD and lo_lpo < top_lpo, "Insight_mau cần viết lại theo số mới"
ins = wb.create_sheet("Insight_mau")
ins["A1"] = "INSIGHT MẪU (tham khảo khi chấm; học viên viết theo cách của mình)"; ins["A1"].font = TITLE
f1 = lambda x: f"{x:.1f}".replace(".", ",")
ins["A3"] = (f"\"Tháng 4/2025, {SN(LOW_S)} chỉ đạt {vn(lo.rev)} VNĐ, bằng {pct(lo.rev / top.rev, 0)} của {SN(TOP_S)} ({vn(top.rev)} VNĐ) và là cửa hàng duy nhất "
             f"thấp hơn trung bình trừ một độ lệch chuẩn. Do {LOW_S} vừa ít đơn ({vn(lo.orders)} so với {vn(top.orders)} đơn) vừa có giỏ hàng nhỏ "
             f"(AOV {vn(lo.rev / lo.orders)} so với {vn(T4REV / T4ORD)} của cả chuỗi; {f1(lo_lpo)} dòng hàng mỗi đơn so với {f1(top_lpo)}), "
             f"nên cần xem lượng khách theo ngày ở Buổi 3 và thử gợi ý mua kèm tại quầy để tăng số món mỗi đơn.\"")
ins["A3"].font = BODY; ins["A3"].alignment = Alignment(wrap_text=True, vertical="top")
ins["A5"] = "Chấm: đủ 3 thành phần (con số có so sánh · nguyên nhân khả dĩ · hàm ý) và con số khớp dữ liệu."; ins["A5"].font = NOTE
set_widths(ins, [120])
wb.save(f"{HW}/B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx"); dynamic_array(f"{HW}/B2_BTVN_MCI_Mart_T4_2025_Answer.xlsx")


json.dump(meta, open(os.path.join(os.path.dirname(__file__), "build_b2_meta.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
print(json.dumps(meta, ensure_ascii=False, indent=1, default=str))
