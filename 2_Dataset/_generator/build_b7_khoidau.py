r"""Dựng file khởi đầu Buổi 7: 1_Sessions/B7_Capstone/B7_KhoiDau_HatViet.xlsx.

File phát cho học viên ở đầu khối làm bài (Slide 14 của Slide_Script_B7.md). Đã dựng sẵn phần "nặng" của dự án
Hạt Việt Coffee, đúng các kỹ thuật B4 (Power Query) và B5 (Data Model), để 70 phút dành cho Brief, measure, dashboard, insight:

  DataFolder         tham số: thư mục Du_lieu_Capstone\ của máy dựng file, có dấu \ ở cuối (học viên đổi trước khi Refresh)
  Sales              From Folder DataFolder & "Sales" (Combine, 4 query trợ giúp như B4) → Using Locale vi-VN cho Order_Time
                     và Unit_Price, đổi kiểu, Trim Branch_Code, UPPERCASE SKU, Remove Duplicates, thêm cột Order_Date
  tblProduct         HatViet_Lookups.xlsx, sắp giảm dần Updated_At rồi Remove Duplicates theo SKU (BK03 trùng khóa)
  tblBranch, tblChannel, tblCustomer
  Target_2025        HatViet_Target_2025.xlsx: bỏ 2 dòng đầu, Promote Headers, bỏ dòng TỔNG CỘNG, Unpivot tháng, bỏ null,
                     Thang (số), Target, Ngay_Dau_Thang
  Calendar           List.Dates 01/01/2024–31/12/2025 (731 ngày): Date, Nam, Thang, Quy, Thu
  Mọi query nạp vào Data Model (Connection Only + Data Model); không có Table nào trên sheet.
  7 relationship     Sales → tblProduct (SKU), tblBranch (Branch_Code), tblChannel (Channel_Code), tblCustomer (Customer_ID),
                     Calendar (Order_Date → Date); Target_2025 → tblBranch, Calendar (Ngay_Dau_Thang → Date)
  6 measure          Total Revenue, Total COGS, Total Commission, Orders, Total Target (cơ sở) + Sales Rows (kiểm số dòng)
  Sheet              Huong_dan, Doi_soat (mẫu: số hiện tại và ô để học viên ghi số trước/sau Refresh), Kiem_tra_KhoiDau

Việc Excel không có API (bước làm tay sau khi dựng, script in hướng dẫn): Mark as Date Table cho Calendar; Hide from
Client Tools các cột khóa.

Số liệu kiểm: build_b7_khoidau_meta.json (tính từ CSV và Lookups): Sales 110.028 dòng, 5.733.508.000 VNĐ; T1/2025 236.751.800 ·
2.772 đơn · COGS 78.462.000 · hoa hồng 6.758.295; Target 3.167.400.000.

CHỈ CHẠY TRÊN WINDOWS (Excel qua COM, powerquery_com + datamodel_com). Từ thư mục MCI Excel:
    python 2_Dataset\_generator\build_b7_khoidau.py
    python 2_Dataset\_generator\build_b7_khoidau.py --print-m     # chỉ in mã M
Trước khi chạy: đóng B7_KhoiDau_HatViet.xlsx nếu đang mở trong Excel.
"""
import json, os, re, shutil, sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from powerquery_com import Query, ModelLoad, run as pq_run, set_query_groups, read_mashup
from datamodel_com import Rel, Measure, Cells, run as dm_run

for s_ in (sys.stdout, sys.stderr):
    if hasattr(s_, "reconfigure"):
        s_.reconfigure(encoding="utf-8", errors="replace")

GEN = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(GEN)))
B7 = os.path.join(ROOT, "1_Sessions", "B7_Capstone")
DATA = os.path.join(B7, "Du_lieu_Capstone")
HV = "--hoc-vien" in sys.argv  # bản phát cho học viên: chưa có quan hệ và measure (C3 học viên tự dựng)
OUT = (os.path.join(B7, "B7_KhoiDau_HatViet.xlsx") if HV
       else os.path.join(B7, "GiangVien", "B7_KhoiDau_DaCoMoHinh.xlsx"))
META = json.load(open(os.path.join(GEN, "build_b7_khoidau_meta.json"), encoding="utf-8"))

# ---------------------------------------------------------------- M code
M_DATAFOLDER = '"' + DATA.rstrip("\\/") + os.sep + '" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]'

M_SAMPLE_FILE = """let
    Source = Folder.Files(DataFolder & "Sales"),
    Navigation1 = Source{0}[Content]
in
    Navigation1"""

M_PARAMETER1 = '#"Sample File" meta [IsParameterQuery=true, BinaryIdentifier=#"Sample File", Type="Binary", IsParameterQueryRequired=true]'

M_TRANSFORM_SAMPLE_FILE = """let
    Source = Csv.Document(Parameter1,[Delimiter=",", Columns=10, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
in
    #"Promoted Headers\""""

M_TRANSFORM_FILE = """let
    Source = (Parameter1) => let
        Source = Csv.Document(Parameter1,[Delimiter=",", Columns=10, Encoding=65001, QuoteStyle=QuoteStyle.None]),
        #"Promoted Headers" = Table.PromoteHeaders(Source, [PromoteAllScalars=true])
    in
        #"Promoted Headers"
in
    Source"""

M_SALES = """let
    Source = Folder.Files(DataFolder & "Sales"),
    #"Filtered Hidden Files1" = Table.SelectRows(Source, each [Attributes]?[Hidden]? <> true),
    #"Invoke Custom Function1" = Table.AddColumn(#"Filtered Hidden Files1", "Transform File", each #"Transform File"([Content])),
    #"Renamed Columns1" = Table.RenameColumns(#"Invoke Custom Function1", {"Name", "Source.Name"}),
    #"Removed Other Columns1" = Table.SelectColumns(#"Renamed Columns1", {"Source.Name", "Transform File"}),
    #"Expanded Table Column1" = Table.ExpandTableColumn(#"Removed Other Columns1", "Transform File", Table.ColumnNames(#"Transform File"(#"Sample File"))),
    #"Removed Columns" = Table.RemoveColumns(#"Expanded Table Column1", {"Source.Name"}),
    #"Changed Type with Locale" = Table.TransformColumnTypes(#"Removed Columns", {{"Order_Time", type datetime}}, "vi-VN"),
    #"Changed Type with Locale1" = Table.TransformColumnTypes(#"Changed Type with Locale", {{"Unit_Price", Int64.Type}}, "vi-VN"),
    #"Changed Type" = Table.TransformColumnTypes(#"Changed Type with Locale1", {{"Order_ID", type text}, {"Line_No", Int64.Type}, {"Branch_Code", type text}, {"Channel_Code", type text}, {"Customer_ID", type text}, {"SKU", type text}, {"Qty", Int64.Type}, {"Discount_Pct", type number}}),
    #"Trimmed Text" = Table.TransformColumns(#"Changed Type", {{"Branch_Code", Text.Trim, type text}}),
    #"Uppercased Text" = Table.TransformColumns(#"Trimmed Text", {{"SKU", Text.Upper, type text}}),
    #"Removed Duplicates" = Table.Distinct(#"Uppercased Text"),
    #"Added Order_Date" = Table.AddColumn(#"Removed Duplicates", "Order_Date", each DateTime.Date([Order_Time]), type date)
in
    #"Added Order_Date\""""

M_PRODUCT = """let
    Source = Excel.Workbook(File.Contents(DataFolder & "HatViet_Lookups.xlsx"), null, true),
    tblProduct_Table = Source{[Item = "tblProduct", Kind = "Table"]}[Data],
    #"Changed Type" = Table.TransformColumnTypes(tblProduct_Table, {{"SKU", type text}, {"Product_Name", type text}, {"Category", type text}, {"Unit_Price", Int64.Type}, {"Unit_Cost", Int64.Type}, {"Launch_Date", type date}, {"Updated_At", type date}}),
    #"Sorted Rows" = Table.Sort(#"Changed Type", {{"Updated_At", Order.Descending}}),
    Buffered = Table.Buffer(#"Sorted Rows"),
    #"Removed Duplicates" = Table.Distinct(Buffered, {"SKU"})
in
    #"Removed Duplicates\""""

M_BRANCH = """let
    Source = Excel.Workbook(File.Contents(DataFolder & "HatViet_Lookups.xlsx"), null, true),
    tblBranch_Table = Source{[Item = "tblBranch", Kind = "Table"]}[Data],
    #"Changed Type" = Table.TransformColumnTypes(tblBranch_Table, {{"Branch_Code", type text}, {"Branch_Name", type text}, {"City", type text}, {"Region", type text}, {"Open_Date", type date}, {"Area_m2", Int64.Type}, {"Seats", Int64.Type}})
in
    #"Changed Type\""""

M_CHANNEL = """let
    Source = Excel.Workbook(File.Contents(DataFolder & "HatViet_Lookups.xlsx"), null, true),
    tblChannel_Table = Source{[Item = "tblChannel", Kind = "Table"]}[Data],
    #"Changed Type" = Table.TransformColumnTypes(tblChannel_Table, {{"Channel_Code", type text}, {"Channel_Name", type text}, {"Commission_Rate", type number}})
in
    #"Changed Type\""""

M_CUSTOMER = """let
    Source = Excel.Workbook(File.Contents(DataFolder & "HatViet_Lookups.xlsx"), null, true),
    tblCustomer_Table = Source{[Item = "tblCustomer", Kind = "Table"]}[Data],
    #"Changed Type" = Table.TransformColumnTypes(tblCustomer_Table, {{"Customer_ID", type text}, {"Join_Date", type date}, {"Tier", type text}, {"Home_Branch", type text}})
in
    #"Changed Type\""""

# "TỔNG CỘNG" viết bằng escape #(xxxx) của M để không phụ thuộc mã hóa của script PowerShell: Ổ = 1ED4, Ộ = 1ED8
M_TARGET = """let
    Source = Excel.Workbook(File.Contents(DataFolder & "HatViet_Target_2025.xlsx"), null, true),
    Target_2025_Sheet = Source{[Item = "Target_2025", Kind = "Sheet"]}[Data],
    #"Removed Top Rows" = Table.Skip(Target_2025_Sheet, 2),
    #"Promoted Headers" = Table.PromoteHeaders(#"Removed Top Rows", [PromoteAllScalars = true]),
    #"Removed Total Row" = Table.SelectRows(#"Promoted Headers", each [Branch_Code] <> "T#(1ED4)NG C#(1ED8)NG"),
    #"Unpivoted Other Columns" = Table.UnpivotOtherColumns(#"Removed Total Row", {"Branch_Code", "Branch_Name"}, "Attribute", "Value"),
    #"Removed Blanks" = Table.SelectRows(#"Unpivoted Other Columns", each [Value] <> null),
    #"Renamed Columns" = Table.RenameColumns(#"Removed Blanks", {{"Attribute", "Thang"}, {"Value", "Target"}}),
    #"Extracted Month Number" = Table.TransformColumns(#"Renamed Columns", {{"Thang", each Text.AfterDelimiter(_, " "), type text}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Extracted Month Number", {{"Branch_Code", type text}, {"Thang", Int64.Type}, {"Target", Int64.Type}}),
    #"Removed Columns" = Table.RemoveColumns(#"Changed Type", {"Branch_Name"}),
    #"Added Ngay_Dau_Thang" = Table.AddColumn(#"Removed Columns", "Ngay_Dau_Thang", each #date(2025, [Thang], 1), type date)
in
    #"Added Ngay_Dau_Thang\""""

M_CALENDAR = """let
    Source = List.Dates(#date(2024, 1, 1), 731, #duration(1, 0, 0, 0)),
    #"Converted to Table" = Table.FromList(Source, Splitter.SplitByNothing(), null, null, ExtraValues.Error),
    #"Renamed Columns" = Table.RenameColumns(#"Converted to Table", {{"Column1", "Date"}}),
    #"Changed Type" = Table.TransformColumnTypes(#"Renamed Columns", {{"Date", type date}}),
    #"Inserted Year" = Table.AddColumn(#"Changed Type", "Year", each Date.Year([Date]), Int64.Type),
    #"Inserted Month" = Table.AddColumn(#"Inserted Year", "Month", each Date.Month([Date]), Int64.Type),
    #"Inserted Quarter" = Table.AddColumn(#"Inserted Month", "Quarter", each Date.QuarterOfYear([Date]), Int64.Type),
    #"Inserted Day Name" = Table.AddColumn(#"Inserted Quarter", "Day Name", each Date.DayOfWeekName([Date]), type text),
    #"Renamed Columns1" = Table.RenameColumns(#"Inserted Day Name", {{"Year", "Nam"}, {"Month", "Thang"}, {"Quarter", "Quy"}, {"Day Name", "Thu"}})
in
    #"Renamed Columns1\""""

queries = [
    Query("DataFolder", M_DATAFOLDER, "Tham so: thu muc Du_lieu_Capstone (co dau \\ o cuoi). Mo file tren may khac: Manage Parameters -> sua gia tri nay"),
    Query("Sample File", M_SAMPLE_FILE),
    Query("Parameter1", M_PARAMETER1),
    Query("Transform Sample File", M_TRANSFORM_SAMPLE_FILE),
    Query("Transform File", M_TRANSFORM_FILE, is_function=True),
    Query("Sales", M_SALES, "From Folder Sales (Combine): Using Locale vi-VN, Trim Branch_Code, UPPERCASE SKU, Remove Duplicates, Order_Date"),
    Query("tblProduct", M_PRODUCT, "San pham, giu dong Updated_At moi nhat theo SKU (BK03 trung khoa)"),
    Query("tblBranch", M_BRANCH, "Chi nhanh"),
    Query("tblChannel", M_CHANNEL, "Kenh ban va ty le hoa hong"),
    Query("tblCustomer", M_CUSTOMER, "Khach thanh vien"),
    Query("Target_2025", M_TARGET, "Target 2025 da Unpivot: Branch_Code, Thang, Target, Ngay_Dau_Thang"),
    Query("Calendar", M_CALENDAR, "Bang ngay 01/01/2024-31/12/2025 (731 ngay)"),
]
model_loads = [ModelLoad(n) for n in ("Sales", "tblProduct", "tblBranch", "tblChannel", "tblCustomer", "Target_2025", "Calendar")]

G_COMBINE, G_HELPER = "f9b2bfa8-08a5-4938-9d5b-8ab1db2ea31f", "0c050e38-bc81-4f3b-aadd-702f34194e2b"
query_groups = [{"id": G_COMBINE, "name": "Transform File from Sales"},
                {"id": G_HELPER, "name": "Helper Queries", "parent": G_COMBINE}]
group_members = {"Sample File": G_HELPER, "Parameter1": G_HELPER, "Transform File": G_HELPER, "Transform Sample File": G_COMBINE}
function_bindings = {"Transform File": "Transform Sample File"}

if "--print-m" in sys.argv:
    for q in queries:
        print(f"\n=== {q.name} ===\n{q.formula}\n")
    sys.exit(0)

# ---------------------------------------------------------------- Data Model
rels = [
    Rel("Sales", "SKU", "tblProduct", "SKU"),
    Rel("Sales", "Branch_Code", "tblBranch", "Branch_Code"),
    Rel("Sales", "Channel_Code", "tblChannel", "Channel_Code"),
    Rel("Sales", "Customer_ID", "tblCustomer", "Customer_ID"),
    Rel("Sales", "Order_Date", "Calendar", "Date"),
    Rel("Target_2025", "Branch_Code", "tblBranch", "Branch_Code"),
    Rel("Target_2025", "Ngay_Dau_Thang", "Calendar", "Date"),
]
REV_LINE = "Sales[Qty] * Sales[Unit_Price] * (1 - Sales[Discount_Pct] / 100)"
measures = [
    Measure("Total Revenue", "Sales", f"SUMX(Sales, {REV_LINE})", "int",
            "Doanh thu = Qty x Unit_Price x (1 - Discount_Pct/100). Unit_Price lay tu Sales, khong lay tu tblProduct."),
    Measure("Total COGS", "Sales", "SUMX(Sales, Sales[Qty] * RELATED(tblProduct[Unit_Cost]))", "int", "Gia von = Qty x Unit_Cost (tblProduct)."),
    Measure("Total Commission", "Sales", f"SUMX(Sales, {REV_LINE} * RELATED(tblChannel[Commission_Rate]))", "int",
            "Hoa hong nen tang = doanh thu x Commission_Rate cua kenh."),
    Measure("Orders", "Sales", "DISTINCTCOUNT(Sales[Order_ID])", "int", "So don = dem Order_ID khac nhau."),
    Measure("Total Target", "Target_2025", "SUM(Target_2025[Target])", "int", "Target doanh thu, grain thang x chi nhanh; khong co chieu san pham."),
    Measure("Sales Rows", "Sales", "COUNTROWS(Sales)", "int", "So dong bang Sales (dung cho doi soat). Khong phai KPI."),
]

rels_full, measures_full = rels, measures
if HV:
    rels, measures = [], []

# ---------------------------------------------------------------- Sheet
def mem(field_, key):
    return f"{field_}.&[{key}]"


def cv(measure, *members):
    args = ",".join(f'"{x}"' for x in [f"[Measures].[{measure}]", *members])
    return f'=CUBEVALUE("ThisWorkbookDataModel",{args})'


Y25, T1 = mem("[Calendar].[Nam]", 2025), mem("[Calendar].[Thang]", 1)
T10 = mem("[Calendar].[Thang]", 10)

huong_dan = Cells("Huong_dan", [
    ("A1", "FILE KHỞI ĐẦU BUỔI 7: DỰ ÁN HẠT VIỆT COFFEE"),
    ("A2", "File đã có sẵn phần Power Query và Data Model (làm đúng các kỹ thuật Buổi 4 và Buổi 5). Việc của bạn trong 70 phút: "
           "Brief, measure dẫn xuất và KPI Card, dashboard, insight, bài kiểm tra Refresh."),
    ("A4", "BƯỚC ĐẦU TIÊN"),
    ("A5", "1"), ("B5", "File → Save As → B7_<HoTen>.xlsx."),
    ("A6", "2"), ("B6", "Data → Get Data → Launch Power Query Editor → Home → Manage Parameters → DataFolder: dán đường dẫn thư mục "
                        "Du_lieu_Capstone trên máy bạn, có dấu \\ ở cuối → OK → Close (không bấm Refresh All)."),
    ("A7", "3"), ("B7", "Mở sheet Kiem_tra_KhoiDau: mọi dòng phải ✔ (dữ liệu đã nằm sẵn trong Data Model, không cần Refresh)."),
    ("A9", "TRONG FILE CÓ GÌ"),
    ("A10", "Query"), ("B10", "DataFolder (tham số) · Sales (From Folder: Using Locale vi-VN, Trim, UPPERCASE, Remove Duplicates, Order_Date) · "
                              "tblProduct (giữ Updated_At mới nhất) · tblBranch · tblChannel · tblCustomer · Target_2025 (Unpivot) · Calendar (01/01/2024–31/12/2025)"),
    ("A11", "Data Model"), ("B11", "Sales và Target_2025 là hai fact, dùng chung tblBranch và Calendar. 7 relationship, quan hệ 1-*."),
    ("A12", "Measure có sẵn"), ("B12", "Total Revenue · Total COGS · Total Commission · Orders · Total Target · Sales Rows (kiểm số dòng, không phải KPI)."),
    ("A13", "Việc bạn làm"), ("B13", "Sheet Brief → measure dẫn xuất (AOV, GM %, Net GM %, Revenue vs Target %, YoY, like-for-like) và sheet KPI_Cards → "
                                    "Dashboard → sheet Insight → bài kiểm tra Refresh, ghi số vào Doi_soat → nộp file."),
    ("A15", "SỐ ĐỐI CHIẾU"),
    ("A16", "Sales (đã làm sạch)"), ("B16", "110.028 dòng · 5.733.508.000 VNĐ"),
    ("A17", "Target 2025"), ("B17", "3.167.400.000 VNĐ"),
], widths={"A": 20, "B": 120}, bold=["A4", "A9", "A15"], wrap=["B2:B17", "A2"], title="x")

if HV:
    huong_dan = Cells("Huong_dan", [
        ("A1", "FILE KHỞI ĐẦU BUỔI 7: DỰ ÁN HẠT VIỆT COFFEE"),
        ("A2", "File đã có Power Query (kỹ thuật Buổi 4) và bảng Calendar, đã nạp vào Data Model. CHƯA có quan hệ và measure: "
               "đó là phần Data Model bạn tự dựng ở nhà (kỹ thuật Buổi 5), trước Buổi 7. Mang file đã dựng đến lớp."),
        ("A4", "VIỆC LÀM Ở NHÀ"),
        ("A5", "1"), ("B5", "File → Save As → B7_<HoTen>.xlsx."),
        ("A6", "2"), ("B6", "Data → Get Data → Launch Power Query Editor → Home → Manage Parameters → DataFolder: dán đường dẫn thư mục "
                            "Du_lieu_Capstone trên máy bạn, có dấu \ ở cuối → OK → Close (không bấm Refresh All)."),
        ("A7", "3"), ("B7", "Data → Manage Data Model → Diagram View: tạo 7 quan hệ 1-* (bảng bên dưới)."),
        ("A8", "4"), ("B8", "Calendar: Design → Mark as Date Table (cột Date). Ẩn các cột khóa khỏi Client Tools."),
        ("A9", "5"), ("B9", "Tạo 6 measure cơ sở trong Data Model (bảng bên dưới), đúng tên."),
        ("A10", "6"), ("B10", "Mở sheet Kiem_tra_KhoiDau: mọi dòng phải ✔. Dòng nào ✘ thì quay lại quan hệ hoặc measure tương ứng."),
        ("A12", "7 QUAN HỆ (nhiều → một)"),
        ("A13", "Sales"), ("B13", "SKU → tblProduct[SKU] · Branch_Code → tblBranch[Branch_Code] · Channel_Code → tblChannel[Channel_Code] · "
                                  "Customer_ID → tblCustomer[Customer_ID] · Order_Date → Calendar[Date]"),
        ("A14", "Target_2025"), ("B14", "Branch_Code → tblBranch[Branch_Code] · Ngay_Dau_Thang → Calendar[Date]"),
        ("A16", "6 MEASURE CƠ SỞ (đúng tên)"),
        ("A17", "Total Revenue"), ("B17", "Tổng của Qty × Unit_Price × (1 − Discount_Pct/100) từng dòng. Unit_Price lấy từ bảng Sales, không lấy từ tblProduct."),
        ("A18", "Total COGS"), ("B18", "Tổng của Qty × Unit_Cost (Unit_Cost ở tblProduct)."),
        ("A19", "Total Commission"), ("B19", "Tổng của doanh thu dòng × Commission_Rate (tblChannel)."),
        ("A20", "Orders"), ("B20", "Số Order_ID khác nhau."),
        ("A21", "Total Target"), ("B21", "Tổng cột Target của Target_2025 (grain tháng × chi nhánh, không có chiều sản phẩm)."),
        ("A22", "Sales Rows"), ("B22", "Số dòng bảng Sales (để đối soát, không phải KPI)."),
        ("A24", "SỐ ĐỐI CHIẾU"),
        ("A25", "Sales (đã làm sạch)"), ("B25", "110.028 dòng · 5.733.508.000 VNĐ"),
        ("A26", "Target 2025"), ("B26", "3.167.400.000 VNĐ"),
    ], widths={"A": 20, "B": 120}, bold=["A4", "A12", "A16", "A24"], wrap=["B2:B26", "A2"], title="x")

doisoat = Cells("Doi_soat", [
    ("A1", "ĐỐI SOÁT TRƯỚC VÀ SAU KHI REFRESH"),
    ("A2", "Cột C đọc thẳng từ Data Model nên đổi theo mỗi lần Refresh. Ghi số của cột C vào cột D TRƯỚC khi thả file tháng mới và bấm Refresh, "
           "rồi ghi số sau Refresh vào cột E."),
    ("A4", "Chỉ tiêu"), ("B4", "Số theo brief (sạch)"), ("C4", "Số hiện tại"), ("D4", "Bạn ghi: TRƯỚC Refresh"), ("E4", "Bạn ghi: SAU Refresh"),
    ("A5", "Số dòng bảng Sales"), ("B5", 110028), ("C5", cv("Sales Rows")),
    ("A6", "Tổng doanh thu (VNĐ)"), ("B6", 5733508000), ("C6", cv("Total Revenue")),
    ("A8", "Ghi chú dòng bị loại và lý do (C2 Level 4):"),
], widths={"A": 40, "B": 22, "C": 22, "D": 26, "E": 26}, numfmt={"B5:E6": "#,##0"},
    bold=["A4:E4"], fill={"A4:E4": "203864"}, font_color={"A4:E4": "FFFFFF"}, wrap=["A2"], title="x")

kt_rows = [  # (chỉ tiêu, công thức, đáp án, sai số, định dạng)
    ("Sales: số dòng (đã làm sạch)", cv("Sales Rows"), META["rows"], 0, "#,##0"),
    ("Sales: tổng doanh thu (VNĐ)", cv("Total Revenue"), META["rev"], 0.5, "#,##0"),
    ("Sales: số đơn (Order_ID khác nhau)", cv("Orders"), META["orders_all"], 0, "#,##0"),
    ("Total Target: tổng 2025 (VNĐ)", cv("Total Target"), META["target_total"], 0.5, "#,##0"),
    ("Doanh thu T1/2025 (cần Sales→Calendar)", cv("Total Revenue", Y25, T1), META["t1"]["rev"], 0.5, "#,##0"),
    ("Số đơn T1/2025", cv("Orders", Y25, T1), META["t1"]["orders"], 0, "#,##0"),
    ("Giá vốn T1/2025 (cần Sales→tblProduct)", cv("Total COGS", Y25, T1), META["t1"]["cogs"], 0.5, "#,##0"),
    ("Hoa hồng T1/2025 (cần Sales→tblChannel)", cv("Total Commission", Y25, T1), META["t1"]["com"], 0.5, "#,##0"),
    ("Target T1/2025 (cần Target_2025→Calendar)", cv("Total Target", Y25, T1), META["target_t1"], 0.5, "#,##0"),
    ("Doanh thu kênh GRAB (cần Sales→tblChannel)", cv("Total Revenue", mem("[tblChannel].[Channel_Code]", "GRAB")), META["grab"], 0.5, "#,##0"),
    ("Doanh thu miền Trung T10/2025 (cần Sales→tblBranch)", cv("Total Revenue", Y25, T10, mem("[tblBranch].[Region]", "Trung")),
     META["trung_t10"], 0.5, "#,##0"),
    ("Doanh thu nhóm Cà phê (cần Sales→tblProduct)", cv("Total Revenue", mem("[tblProduct].[Category]", "Cà phê")), META["cafe"], 0.5, "#,##0"),
    ("Doanh thu khách hạng Silver (cần Sales→tblCustomer)", cv("Total Revenue", mem("[tblCustomer].[Tier]", "Silver")), META["silver"], 0.5, "#,##0"),
    ("Target HV10 (cần Target_2025→tblBranch; chỉ có tháng 9–12)", cv("Total Target", mem("[tblBranch].[Branch_Code]", "HV10")), META["target_hv10"], 0.5, "#,##0"),
    ("Target miền Trung T10/2025", cv("Total Target", Y25, T10, mem("[tblBranch].[Region]", "Trung")), META["target_trung_t10"], 0.5, "#,##0"),
]
kt = [("A1", "KIỂM TRA DATA MODEL: 7 quan hệ và 6 measure" if HV else "KIỂM TRA FILE KHỞI ĐẦU: Data Model và 6 measure"),
      ("A2", "Cột C: CUBEVALUE đọc measure trong Data Model. Cột D: đáp án tính lại từ CSV và Lookups. Mỗi relationship có một dòng chỉ đúng khi có quan hệ đó."),
      ("A4", "Chỉ tiêu"), ("C4", "Kết quả"), ("D4", "Đáp án"), ("E4", "Khớp?")]
kt_fmt = {}
for i, (label, formula, expected, tol, nf) in enumerate(kt_rows, start=5):
    kt += [(f"A{i}", label), (f"C{i}", formula), (f"D{i}", float(expected)),
           (f"E{i}", f'=IF(ISNUMBER(C{i}),IF(ABS(C{i}-D{i})<={tol},"✔","✘"),"✘")')]
    kt_fmt[f"C{i}:D{i}"] = nf
last = 4 + len(kt_rows)
kiemtra = Cells("Kiem_tra_KhoiDau", kt, widths={"A": 66, "B": 2, "C": 18, "D": 18, "E": 8}, numfmt=kt_fmt,
                bold=["A4:E4"], fill={"A4:E4": "203864"}, font_color={"A4:E4": "FFFFFF"}, wrap=["A2"], title="x")
checks = [] if HV else [f"Kiem_tra_KhoiDau!E{i}" for i in range(5, last + 1)]

if sys.platform != "win32":
    sys.exit("build_b7_khoidau.py chỉ chạy trên Windows (Excel qua COM). Dùng --print-m để xem mã M trên máy khác.")

# ---------------------------------------------------------------- dựng
import openpyxl
os.makedirs(B7, exist_ok=True)
for f in (OUT,):
    if os.path.exists(f):
        os.remove(f)
wb = openpyxl.Workbook()
wb.active.title = "Huong_dan"
wb.save(OUT)

print(f"Dựng {OUT}\nBước 1/3: Power Query (Excel qua COM, có thể mất vài phút)...")
pq_run(OUT, queries=queries, model_loads=model_loads)
print("Bước 2/3: gắn nhóm query trợ giúp, mở lại bằng Excel để Refresh All và lưu...")
set_query_groups(OUT, query_groups, group_members, function_bindings)
pq_run(OUT, queries=[])
sec, _ = read_mashup(OUT)
if "FunctionQueryBinding" not in sec:
    sys.exit("Mất liên kết Transform File ↔ Transform Sample File sau khi lưu lại")
print("Bước 3/3: Data Model (relationship, measure) và các sheet Huong_dan, Doi_soat, Kiem_tra_KhoiDau...")
result, log = dm_run(OUT, OUT, rels=rels, measures=measures, cells=[huong_dan, doisoat, kiemtra], checks=checks, active_sheet="Huong_dan")
for line in log:
    print("  ·", line)
bad = [] if HV else [(kt_rows[i][0], v) for i, v in enumerate(result) if v != "✔"]
print("Bản học viên: chưa có quan hệ/measure, Kiem_tra_KhoiDau ✘ cho đến khi học viên dựng." if HV
      else f"Kiem_tra_KhoiDau: {len(result) - len(bad)}/{len(result)} ✔")
for label, v in bad:
    print(f"  ✘ {label}: {v!r}")
print("""
Bước làm tay sau khi dựng (Excel không có API cho các việc này), trên Windows:
  1. Mở B7_KhoiDau_HatViet.xlsx → Data → Manage Data Model.
  2. Tab Calendar → Design → Mark as Date Table → Date → OK (cần cho YTD, YoY của học viên).
  3. Data View: chuột phải tiêu đề cột → Hide from Client Tools: Sales (Order_Date, Branch_Code, Channel_Code, SKU, Customer_ID,
     Order_Time, Line_No); Target_2025 (Branch_Code, Ngay_Dau_Thang, Thang).
  4. Lưu, đóng.""")
if bad:
    sys.exit(1)
