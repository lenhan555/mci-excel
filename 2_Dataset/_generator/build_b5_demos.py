r"""Dựng 2 file demo Buổi 5 (theo mẫu B3: mỗi file có bản giảng viên + bản _HocVien, sheet Huong_dan):

  Demo/B5_Demo_Model.xlsx   Data Model 6 bảng, 0 relationship, 0 measure        — Slide 5, 8, 10, 11, 12
  Demo/B5_Demo_DAX.xlsx     Data Model 6 bảng, 6 relationship, 0 measure        — Slide 15–17, 19–20, 22–25, 27–28, 30

Bắt đầu từ đáp án B4 (Practice/B4_MCI_Mart_Answer.xlsx), bỏ các sheet Pivot / kiểm tra của B2–B4, giữ Data Model nguyên
(không Refresh), giữ sheet Sales (tblSales), Product, Store, KPI_SUMIFS và Sales_PQ. DAX: thêm 6 relationship như
build_b5.py. Mọi con số trong Huong_dan đọc từ build_b5_meta.json.

Bản _HocVien: Huong_dan đứng đầu, tiêu đề "VÍ DỤ". Bản giảng viên mở ở sheet Sales, Huong_dan để cuối.
Excel không có API cho calculated column, Mark as Date Table, Hide from Client Tools: các bước này nằm trong Huong_dan
để làm trên lớp (Demo_DAX chưa có cột COGS, chưa Mark as Date Table, chưa ẩn cột).

CHỈ CHẠY TRÊN WINDOWS (Excel qua COM, datamodel_com.run). Từ thư mục MCI Excel:
    python 2_Dataset\_generator\build_b5_demos.py           # dựng cả 4 file
    python 2_Dataset\_generator\build_b5_demos.py --check   # chỉ mở 4 file, in bảng/relationship/measure/sheet
Trước khi chạy: đóng B4_MCI_Mart_Answer.xlsx và các file Demo B5 nếu đang mở.
"""
import json, os, subprocess, sys, tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from datamodel_com import Rel, Cells, run

for s_ in (sys.stdout, sys.stderr):
    if hasattr(s_, "reconfigure"):
        s_.reconfigure(encoding="utf-8", errors="replace")

GEN = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(GEN)))
B4_ANSWER = os.path.join(ROOT, "1_Sessions", "B4_Power_Query", "Practice", "B4_MCI_Mart_Answer.xlsx")
DEMO = os.path.join(ROOT, "1_Sessions", "B5_Data_Model_DAX", "Demo")
M = json.load(open(os.path.join(GEN, "build_b5_meta.json"), encoding="utf-8"))

DELETE = ["KPI_Card", "Kiem_tra_B4", "PV_Refresh", "PV_MienThang", "PV_NganhHang", "PV_Thang", "PV_Ngay", "PV_Thu",
          "PV_CuaHang", "ST07_T3_ChiTiet", "Kiem_tra"]
# Sheet Kiem_tra (B2) bị xóa ở DELETE, mà cột Pct_Share của tblSales chia cho Kiem_tra!$C$5 nên ra #REF! ở mọi dòng.
# Viết lại công thức: Revenue / tổng Revenue của bảng (cùng kết quả, không phụ thuộc sheet đã xóa). tblSales có 6.187 dòng
# (L2:L6188); số dòng đổi thì sửa vùng này.
PCT_SHARE_FIX = Cells("Sales", [("L2:L6188", "=tblSales[[#This Row],[Revenue]]/SUM(tblSales[Revenue])")])
RELS = [
    Rel("Sales", "Product_Code", "Product", "Product_Code"),
    Rel("Sales", "Store_Code", "Store", "Store_Code"),
    Rel("Sales", "Customer_ID", "Customer", "Customer_ID"),
    Rel("Sales", "Order_Date", "Calendar", "Date"),
    Rel("Target", "Store_Code", "Store", "Store_Code"),
    Rel("Target", "Ngay_Dau_Thang", "Calendar", "Date"),
]


def n(x):
    return f"{x:,.0f}".replace(",", ".")


def p(x, d=1):
    return f"{x * 100:.{d}f}".replace(".", ",") + "%"


def sg(x):
    return ("+" if x >= 0 else "−") + n(abs(x))


q1, tm, reg = M["q1"], M["target_by_month"], M["target_by_region"]
vt, vm, yy = M["vs_target_month"], M["variance_month"], M["yoy_month"]
cat = M["cat_vs_target_q1"]
sm = M["store_month"]
act = M["actual_2025"]
gmy = M["gm_year"]
share = M["share_q1"]
nam_q1 = q1["rev"] - M["reg_q1"]["Bắc"]["rev"] - M["reg_q1"]["Trung"]["rev"]

# ---------------------------------------------------------------- Huong_dan (bảng 5 cột như guide_table.py)
# Mỗi nhóm = (tên nhóm kèm slide, [(bước, yêu cầu, kết quả kỳ vọng, tự kiểm tra nhanh), ...]).
MODEL_GROUPS = [
    ("Mở Data Model (slide 5)", [
        ("Xem 6 bảng", "Data → Manage Data Model (cửa sổ Power Pivot). Nhìn các tab ở dưới cùng, chọn tab Sales.",
         f"6 tab: Product, Store, Customer, Target, Calendar, Sales (Sales ở cuối). Bảng Sales có {n(M['tables']['Sales'])} dòng.",
         "Đếm đủ 6 tab; thanh trạng thái phía dưới của tab Sales ghi số dòng như trên."),
        ("Diagram View lúc chưa nối", "Home → Diagram View.", "6 hộp bảng rời nhau (Sales, Product, Store, Customer, Target, Calendar); chưa có đường nối nào.",
         "Không có đường nối nào giữa các hộp."),
    ]),
    ("Merge hay Relationship (slide 8)", [
        ("So số ô lặp", "Chỉ đọc số liệu, không làm trên Excel: so sánh Merge với Relationship.",
         f"Merge cả Product, Store, Customer vào Sales: {n(M['merged_cells'])} ô lặp. Giữ lookup riêng: {n(M['lookup_cells'])} ô.",
         "Số ô lặp khi Merge lớn hơn nhiều lần số ô khi giữ lookup riêng."),
    ]),
    ("Dựng quan hệ và hình ngôi sao (slide 10, 11)", [
        ("Nối ba lookup bằng kéo thả", "Diagram View: kéo Sales[Product_Code] thả lên Product[Product_Code]; Sales[Store_Code] lên Store[Store_Code]; Sales[Customer_ID] lên Customer[Customer_ID].",
         "3 đường nối. Ký hiệu 1 ở đầu lookup, dấu * ở đầu Sales.",
         "Mỗi đường nối có số 1 ở phía bảng lookup và dấu * ở phía Sales."),
        ("Nối Calendar", "Design → Create Relationship: bảng Sales, cột Order_Date; bảng Calendar, cột Date → OK.", "Đường nối thứ 4: Sales → Calendar.",
         "Sales có 4 đường nối đi ra."),
        ("Sắp hình ngôi sao", "Diagram View: kéo hộp Sales vào giữa, bốn lookup xung quanh. Nhìn một đường nối.",
         "Hình ngôi sao: Sales ở giữa, 4 lookup xung quanh. Đầu lookup có số 1, đầu Sales có dấu *.",
         "Bốn lookup không nối với nhau, chỉ nối với Sales."),
        ("Kiểm tra bằng Manage Relationships", "Design → Manage Relationships.", "Danh sách 4 quan hệ, đều đang Active.",
         "Cột Active của cả 4 dòng đều Yes."),
        ("Chiều lọc", "Chỉ đọc, không làm trên Excel: nhìn lại hình ngôi sao vừa dựng.", "Bộ lọc chảy từ lookup (đầu 1) xuống Sales (đầu *); chiều ngược lại không có.",
         "Chỉ ra được mũi tên chiều lọc đi từ lookup sang Sales."),
    ]),
    ("Thêm bảng fact thứ hai: Target (slide 12)", [
        ("Pivot sai vì chưa nối Target", "Insert → PivotTable ▾ → From Data Model → Existing Worksheet, Location: ô A3 của sheet PV_Grain (đã có sẵn, đang trống). Rows: Product → Category; Values: Target → Target.",
         f"6 dòng (6 ngành), dòng nào cũng {n(M['target_total'])}. PivotTable Fields báo thanh vàng thiếu relationship. Target chưa nối với bảng nào, và cũng không có cột sản phẩm.",
         f"Cả 6 dòng ngành hàng cùng một số {n(M['target_total'])}."),
        ("Nối Target với Store và Calendar", "Diagram View: kéo Target[Store_Code] thả lên Store[Store_Code]. Design → Create Relationship: bảng Target, cột Ngay_Dau_Thang; bảng Calendar, cột Date → OK.",
         "Tổng 6 relationship. Sales và Target cùng nối vào Store và Calendar (hai fact, hai lookup chung).",
         "Manage Relationships liệt kê đúng 6 quan hệ."),
        ("Theo miền", "Quay lại PV_Grain: bỏ Category khỏi Rows, kéo Store → Region vào Rows.",
         f"Bắc {n(reg['Bắc'])} · Nam {n(reg['Nam'])} · Trung {n(reg['Trung'])} (tổng {n(M['target_total'])}).",
         f"Ba miền cộng lại bằng {n(M['target_total'])}."),
        ("Thêm lại ngành hàng", "Kéo Category trở lại Rows, dưới Region.", "Ngành hàng vẫn lặp cùng một số trong mỗi miền: đúng, vì Target chỉ lọc được theo cửa hàng, miền, tháng.",
         "Trong mỗi miền, các dòng ngành hàng đều cùng một số."),
    ]),
]

DAX_GROUPS = [
    ("Calculated column COGS (slide 15)", [
        ("Thêm cột COGS", "Power Pivot → Data View, tab Sales: bấm ô đầu tiên của cột Add Column, gõ trên thanh công thức =Sales[Quantity]*RELATED(Product[Unit_Cost]) → Enter; đổi tên cột thành COGS.",
         f"Cột COGS có giá trị cho cả {n(M['tables']['Sales'])} dòng. Tổng COGS Quý 1/2025 = {n(q1['cogs'])}.",
         "Không dòng nào của cột COGS trống hoặc báo lỗi."),
    ]),
    ("Vì sao cần measure (slide 16, 17)", [
        ("Cột tỷ lệ cho kết quả sai", "Ví dụ cho kết quả sai. Data View, tab Sales: Add Column =DIVIDE(Sales[Revenue]-Sales[COGS],Sales[Revenue]), đổi tên GM_Dong. Mở sheet PV_Loc (có sẵn, đang trống; trên file B5_<HoTen>.xlsx thì bấm dấu + cạnh tab sheet để thêm sheet mới, đặt tên PV_Loc), bấm ô A3. Insert → PivotTable ▾ → From Data Model → Existing Worksheet (Location: PV_Loc!$A$3); Filters: Calendar → Nam = 2025, Calendar → Quy = 1; Values: GM_Dong, đổi sang Average, định dạng %. Kéo GM_Dong lần nữa vào Values, để Sum.",
         f"Average of GM_Dong = {p(M['gm_wrong_avg_q1'], 2)}. Sum of GM_Dong = {n(M['gm_wrong_sum_q1'] * 100)}%, vô nghĩa. Số đúng: sheet KPI_SUMIFS, ô E30 = {p(q1['gm'], 2)}.",
         f"Average of GM_Dong khác KPI_SUMIFS!E30 ({p(q1['gm'], 2)}): trung bình các tỷ lệ không phải tỷ lệ của tổng."),
        ("Xóa cột sai", "Data View: chuột phải tiêu đề cột GM_Dong → Delete Columns. Giữ lại sheet PV_Loc.", "Cột GM_Dong biến mất, trường này cũng biến khỏi Pivot.",
         "Danh sách trường của Pivot không còn GM_Dong."),
        ("Implicit measure", "Trên PV_Loc: tick Sales → Revenue. Xem xong thì bỏ tick Revenue.", "Pivot hiện Sum of Revenue: implicit measure, không tên, không định dạng. Bỏ tick thì cột này biến mất.",
         "Cột Sum of Revenue chỉ có khi còn tick."),
        ("Explicit measure Total Revenue", "Power Pivot → Measures → New Measure: Table name Sales; Measure name Total Revenue; Formula =SUM(Sales[Revenue]); Check formula; Category Number, tick Use 1000 separator, Decimal places 0 → OK. Tick vào Values.",
         f"Measure có biểu tượng fx trong danh sách trường. Quý 1/2025 = {n(q1['rev'])}.",
         f"Grand Total bằng KPI_SUMIFS!E9 ({n(q1['rev'])})."),
        ("Total COGS và Gross Margin %", "New Measure: Total COGS =SUM(Sales[COGS]). New Measure: Gross Margin % =DIVIDE([Total Revenue]-[Total COGS],[Total Revenue]), Category Number, Format Percentage, Decimal places 1. Tick vào Values.",
         f"Total COGS = {n(q1['cogs'])}; Gross Margin % = {p(q1['gm'])}, khớp KPI_SUMIFS!E30.",
         f"Gross Margin % của Pivot = KPI_SUMIFS!E30 ({p(q1['gm'])})."),
    ]),
    ("Filter context (slide 19, 20)", [
        ("Miền × Tháng", "Trên PV_Loc: Values chỉ giữ Total Revenue; Rows: Store → Region; Columns: Calendar → Thang; Filters: Nam = 2025, Quy = 1. Bấm ô Bắc × 3.",
         f"Bắc × 3 = {n(M['bac_t3_2025'])} (sheet KPI_SUMIFS, ô D6). Grand Total = {n(q1['rev'])} (KPI_SUMIFS!E9).",
         f"Ô Bắc × 3 bằng KPI_SUMIFS!D6; Grand Total bằng KPI_SUMIFS!E9."),
        ("Lookup lọc được, fact thì không", "Insert → PivotTable ▾ → From Data Model → Existing Worksheet, Location: ô A3 của sheet PV_Lookup_vs_Fact (đã có sẵn, đang trống). Filters: Calendar → Nam = 2025; Rows: Calendar → Thang; Values: Total Revenue, Target → Target.",
         f"T1: doanh thu {n(act['1'])}, target {n(tm['1'])}. T2: {n(act['2'])} và {n(tm['2'])}. T5–T12 chỉ có target.",
         "Các tháng 5–12 có target nhưng ô doanh thu để trống."),
        ("Thang của Sales không lọc Target", "Chép Pivot sang cột G (Ctrl+C, dán ở G). Trong Pivot mới: bỏ Calendar → Thang và Total Revenue, kéo Sales → Thang vào Rows (giữ Sum of Target). Xem xong thì xóa Pivot bên phải.",
         f"Sum of Target = {n(M['target_total'])} ở mọi dòng, tháng nào cũng bằng cả năm: Thang của Sales không lọc được Target.",
         "Mọi dòng tháng đều ra cùng một số target."),
        ("Ẩn cột khóa", "Data View, bảng Sales: giữ Ctrl chọn tiêu đề Nam, Thang, Order_Date, Store_Code, Product_Code, Customer_ID → chuột phải → Hide from Client Tools. Làm tương tự cho Target: Store_Code, Thang, Ngay_Dau_Thang.",
         "Cột chuyển màu xám trong Data View và biến mất khỏi danh sách trường của Pivot.",
         "Trường Sales → Thang không còn trong danh sách trường của Pivot."),
    ]),
    ("CALCULATE và ALL (slide 22, 23)", [
        ("CALCULATE đổi filter", "Trên PV_Loc: bỏ Calendar → Thang khỏi Columns. New Measure: Revenue Mien Nam =CALCULATE([Total Revenue], Store[Region]=\"Nam\"). Tick vào Values.",
         f"Cột Revenue Mien Nam = {n(nam_q1)} ở cả ba dòng Bắc, Trung, Nam. Bộ lọc Region của CALCULATE thay bộ lọc của hàng; Quý 1 vẫn còn.",
         "Ba dòng Bắc, Trung, Nam cùng một số."),
        ("Xóa measure minh họa", "Power Pivot → Measures → Manage Measures → chọn Revenue Mien Nam → Delete.", "Measure minh họa bị xóa.",
         "Danh sách trường của Pivot không còn Revenue Mien Nam."),
        ("Tỷ trọng bằng ALL", "New Measure: Revenue All Stores =CALCULATE([Total Revenue], ALL(Store)), định dạng như Total Revenue (Category Number, tick Use 1000 separator, Decimal places 0). New Measure: % Revenue Share =DIVIDE([Total Revenue], [Revenue All Stores]), Format Percentage. Tick vào Values.",
         f"Revenue All Stores = {n(q1['rev'])} ở mọi dòng. % Revenue Share: Bắc {p(share['Bắc'])} · Nam {p(share['Nam'])} · Trung {p(share['Trung'])} (cùng Pct_Share Buổi 1). ALL(Store) chỉ bỏ lọc bảng Store: dùng được theo cửa hàng, loại cửa hàng; tỷ trọng theo ngành cần ALL(Product).",
         "Ba tỷ trọng miền cộng lại 100%."),
    ]),
    ("Target và Variance (slide 24, 25)", [
        ("Revenue vs Target %", "New Measure (Table name Target): Total Target =SUM(Target[Target]), định dạng số như Total Revenue. New Measure (Table name Sales): Revenue vs Target % =DIVIDE([Total Revenue],[Total Target]), Format Percentage. Insert → PivotTable ▾ → From Data Model → Existing Worksheet, Location: ô A3 của sheet PV_Target (đã có sẵn, đang trống); Filters: Nam = 2025; Rows: Calendar → Thang; Values: Total Revenue, Total Target, Revenue vs Target %.",
         f"T1 {p(vt['1'])} · T2 {p(vt['2'])} · T3 {p(vt['3'])} · T4 {p(vt['4'])}. T1 + T2 gộp {p(M['t1_t2_pct'])}.",
         f"Cột Total Target của T1 bằng {n(tm['1'])}."),
        ("Variance và tháng chưa có doanh thu", "New Measure: Variance =[Total Revenue]-[Total Target], định dạng số như Total Revenue; quan sát tháng 5. Rồi Manage Measures → Edit Variance: =IF(ISBLANK([Total Revenue]), BLANK(), [Total Revenue]-[Total Target]).",
         f"Trước khi sửa: T1 {sg(vm['1'])}, T5 {sg(M['variance_naive']['5'])} (chưa có doanh thu). Sau khi sửa: T2 {sg(vm['2'])}, T3 {sg(vm['3'])}, T4 {sg(vm['4'])}; T5–T12 để trống. Dòng Grand Total ra {p(M['ytd_2025']['4'] / M['target_total'])} và {'−' if M['ytd_2025']['4'] < M['target_total'] else ''}{n(abs(M['ytd_2025']['4'] - M['target_total']))}: doanh thu 4 tháng so với target cả năm, không đọc dòng này.",
         "Sau khi sửa, T5–T12 hết số âm lớn, ô để trống."),
        ("Target không có chiều ngành hàng", "Trên PV_Target: Rows → Product → Category; Filters thêm Calendar → Quy = 1.",
         f"Bánh kẹo {p(cat['Bánh kẹo'])}, Sữa {p(cat['Sữa'])}: vô nghĩa, vì Target không có chiều ngành hàng, mẫu số ở mọi dòng là target của cả chuỗi.",
         "Cột Total Target có cùng một số ở mọi ngành hàng."),
        ("Target theo cửa hàng", "Bỏ Quy khỏi Filters; Rows: Store → Store_Code; Columns: Calendar → Thang; Values chỉ giữ Revenue vs Target %; lọc tháng 1–4. Bấm ô ST07 × 3.",
         f"ST07 tháng 3 = {p(sm['ST07']['3']['pct'])} (doanh thu {n(sm['ST07']['3']['rev'])}, target {n(sm['ST07']['3']['target'])}); tháng 4 = {p(sm['ST07']['4']['pct'])}.",
         "ST07 tháng 3 thấp hơn rõ so với tháng 4."),
    ]),
    ("Time intelligence (slide 27, 28)", [
        ("Mark as Date Table", "Cửa sổ Power Pivot, tab Calendar → Design → Mark as Date Table → Date column: Date → OK.",
         f"Calendar thành bảng ngày ({n(M['tables']['Calendar'])} ngày liên tục, 01/01/2024–31/12/2025).",
         "Hộp thoại không báo lỗi về ngày trùng hoặc thiếu."),
        ("Revenue YTD và Revenue LY", "New Measure: Revenue YTD =CALCULATE([Total Revenue], DATESYTD(Calendar[Date])), định dạng số như Total Revenue. New Measure: Revenue LY =CALCULATE([Total Revenue], DATEADD(Calendar[Date], -1, YEAR)), định dạng số như Total Revenue. Insert → PivotTable ▾ → From Data Model → Existing Worksheet, Location: ô A3 của sheet PV_YoY (đã có sẵn, đang trống); Filters: Nam = 2025; Rows: Calendar → Thang; Values: Total Revenue, Revenue LY, Revenue YTD.",
         f"T1: {n(act['1'])}; cùng kỳ {n(M['rev_2024']['1'])}. YTD tới T4 = {n(M['ytd_2025']['4'])}.",
         "Revenue YTD của T4 bằng tổng Total Revenue của T1 đến T4."),
        ("Revenue YoY %", "New Measure: Revenue YoY % =DIVIDE([Total Revenue]-[Revenue LY],[Revenue LY]), Format Percentage. Quan sát T1, T2 rồi T5. Sau đó Edit thành =IF(ISBLANK([Total Revenue]), BLANK(), DIVIDE([Total Revenue]-[Revenue LY],[Revenue LY])) và lọc Thang 1–4.",
         f"T1 {'+' if yy['1'] >= 0 else '−'}{p(abs(yy['1']))} · T2 {'+' if yy['2'] >= 0 else '−'}{p(abs(yy['2']))} · T3 +{p(yy['3'])} · T4 +{p(yy['4'])}. Trước khi sửa, T5 = −100%. YTD tới T4 so cùng kỳ: +{p(M['ytd_yoy_t4'])}.",
         "Trước khi sửa, T5 hiện −100%; sau khi sửa, T5 trở thành ô trống."),
        ("YoY theo cửa hàng", "Trên PV_YoY: Rows → Store → Store_Code; Filters: Calendar → Thang chọn 1, 2, 3, 4; Values: Total Revenue, Revenue LY, Revenue YoY %.",
         f"ST12 có hai ô trống (Revenue LY và Revenue YoY %): khai trương 01/06/2024, không có kỳ gốc. Dòng tổng +{p(M['ytd_yoy_t4'])}.",
         "Chỉ ST12 có ô Revenue LY trống."),
        ("Like-for-like", "Bấm nút lọc ở ô Store_Code (Row Labels) của Pivot, bỏ tick ST12 → OK; đọc dòng Grand Total. Xem xong bấm lại nút lọc → tick (Select All) → OK.",
         f"Like-for-like ({M['hw']['lfl_stores']} cửa hàng): Grand Total Revenue YoY % = +{p(M['hw']['lfl_ytd_yoy'])}. Bài về nhà làm thành measure: CALCULATE([Total Revenue], Store[Open_Date] < DATE(2024,1,1)).",
         "Grand Total YoY khi bỏ ST12 khác dòng tổng khi còn ST12."),
    ]),
    ("Mô tả measure và giới hạn (slide 30)", [
        ("Ghi Description", "Manage Measures → Edit Gross Margin % → ô Description: (Doanh thu − giá vốn) ÷ doanh thu. Giá vốn: một bảng Product[Unit_Cost] cho mọi năm.",
         "Định nghĩa và giới hạn nằm trong mô hình.",
         "Mở lại Edit Gross Margin %: ô Description còn nguyên nội dung vừa gõ."),
        ("Biên lợi nhuận theo năm", "Trên PV_YoY: xóa mọi bộ lọc ở vùng Filters (Nam, Thang); Rows: Calendar → Nam; Values chỉ giữ Gross Margin %.",
         f"2024: {p(gmy['2024'])} · 2025: {p(gmy['2025'])}. Một bảng giá vốn cho cả hai năm nên biên 2024 thấp giả.",
         "Hai năm có hai biên khác nhau dù giá vốn dùng chung một cột."),
    ]),
]

SPECS = {
    "Model": dict(rels=[], groups=MODEL_GROUPS, slides="5–12",
                  head="DỮ LIỆU: Data Model 6 bảng, CHƯA có relationship, chưa có measure (như file khởi đầu Buổi 5). Làm theo thứ tự các nhóm bên dưới.",
                  what="DỰNG DATA MODEL: BẢNG, KHÓA, RELATIONSHIP, FACT THỨ HAI"),
    "DAX": dict(rels=RELS, groups=DAX_GROUPS, slides="15–30",
                head="DỮ LIỆU: Data Model đã nối đủ 6 relationship (Sales và Target nối Store, Calendar). CHƯA có measure, chưa có cột COGS, chưa Mark as Date Table, chưa ẩn cột. Làm theo thứ tự các nhóm bên dưới.",
                what="CALCULATED COLUMN, MEASURE, FILTER CONTEXT, CALCULATE, TARGET, TIME INTELLIGENCE"),
}


def huong_dan(kind, student):
    sp = SPECS[kind]
    word = "VÍ DỤ" if student else "DEMO"
    items = [("A1", f"{word} B5 — {sp['what']} (slide {sp['slides']})"),
             ("A2", sp["head"]),
             ("A3", "Chỉ dùng 6 bảng của Data Model (tab All của PivotTable Fields còn hiện các bảng tblSales, tblProduct, tblStore của B1–B3: không kéo trường của chúng). "
                    "Không bấm Refresh All: tham số DataFolder trỏ tới máy dựng file, dữ liệu đã nằm sẵn trong Data Model. Sheet KPI_SUMIFS (Buổi 2) dùng để đối chiếu."),
             ("A5", "#"), ("B5", "Bước"), ("C5", "Yêu cầu"), ("D5", "Kết quả kỳ vọng"), ("E5", "Tự kiểm tra nhanh")]
    r = 6
    group_rows, step_rows = [], []
    for gi, (gname, steps) in enumerate(sp["groups"], start=1):
        items += [(f"A{r}", "'" + str(gi)), (f"B{r}", gname)]       # dấu nháy đơn: giữ "1.1" là chữ, không thành số 1,1
        group_rows.append(r); r += 1
        for si, (buoc, yeu_cau, ket_qua, tu_kiem) in enumerate(steps, start=1):
            items += [(f"A{r}", f"'{gi}.{si}"), (f"B{r}", buoc), (f"C{r}", yeu_cau), (f"D{r}", ket_qua), (f"E{r}", tu_kiem)]
            step_rows.append(r); r += 1
    last = r - 1
    return Cells("Huong_dan", items, widths={"A": 6, "B": 24, "C": 62, "D": 46, "E": 40},
                 bold=["A5:E5"] + [f"A{g}:E{g}" for g in group_rows] + [f"B{s}" for s in step_rows],
                 fill={"A5:E5": "203864", **{f"A{g}:E{g}": "DDEBF7" for g in group_rows}},
                 font_color={"A5:E5": "FFFFFF", **{f"A{g}:E{g}": "203864" for g in group_rows}},
                 wrap=[f"A6:E{last}", "A2:E3"], merge=[f"B{g}:E{g}" for g in group_rows] + ["A2:E2", "A3:E3"],
                 borders=[f"A5:E{last}"], autofit=[f"A6:E{last}"], heights={2: 30, 3: 45}, title="x")


# Sheet trống để Pivot của slide 16 đặt vào (Existing Worksheet). Chỉ file DAX có.
# Sheet trống đặt tên sẵn theo Huong_dan (Existing Worksheet, ô A3); không dựng Pivot. Bản _HocVien tô xanh nhạt ô A3.
PV_TRONG = {"Model": ["PV_Grain"], "DAX": ["PV_Loc", "PV_Lookup_vs_Fact", "PV_Target", "PV_YoY"]}


def pv_trong(name):
    return Cells(name, [("A1", f"Đặt PivotTable tại ô A3 (Insert → PivotTable → From Data Model → Existing Worksheet, Location: ô A3 của sheet này). "
                               f"Trên file B5_<HoTen>.xlsx: thêm sheet mới tên {name} rồi làm tương tự.")])


def title_only(kind, student):
    sp = SPECS[kind]
    word = "VÍ DỤ" if student else "DEMO"
    return Cells("Huong_dan", [("A1", f"{word} B5 — {sp['what']} (slide {sp['slides']})")], title="x")


def check_ps(path):
    p_ = path.replace("'", "''")
    return r"""
$ErrorActionPreference = 'Stop'
function Com([scriptblock]$b) { for ($i = 0; ; $i++) { try { return (& $b) } catch { if ($_.Exception.ToString() -match '0x80010001|0x8001010A|RPC_E_CALL_REJECTED' -and $i -lt 300) { Start-Sleep -Milliseconds 500 } else { throw } } } }
$before = @(Get-Process EXCEL -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$x = New-Object -ComObject Excel.Application
$mine = @(Get-Process EXCEL -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
try {
  Com { $x.Visible = $false; $x.DisplayAlerts = $false; $x.AskToUpdateLinks = $false }
  $wb = Com { $x.Workbooks.Open('""" + p_ + r"""', 0, $true) }
  $m = $null
  for ($i=0; $i -lt 40; $i++) { $c = 0; try { $m = $wb.Model; $c = $m.ModelTables.Count } catch { }; if ($c -gt 0) { break }; Start-Sleep -Seconds 3 }
  $t = @(); foreach ($mt in $m.ModelTables) { $t += ($mt.Name + '=' + $mt.RecordCount) }
  'tables: ' + ($t -join ', ')
  'relationships: ' + (Com { $m.ModelRelationships.Count }) + '  measures: ' + (Com { $m.ModelMeasures.Count })
  $s = @(); foreach ($w in $wb.Worksheets) { $s += $w.Name }
  'sheets: ' + ($s -join ' | ')
  'pivots: ' + (@($wb.Worksheets | ForEach-Object { $_.PivotTables().Count } | Measure-Object -Sum).Sum)
  Com { $wb.Close($false) }
} finally {
  if ($mine.Count -gt 0) { try { $x.Quit() } catch { } }
  Start-Sleep -Milliseconds 800
  foreach ($id in $mine) { Stop-Process -Id $id -Force -ErrorAction SilentlyContinue }
}
"""


def main():
    if sys.platform != "win32":
        sys.exit("build_b5_demos.py chỉ chạy trên Windows (Excel qua COM).")
    files = [(k, os.path.join(DEMO, f"B5_Demo_{k}.xlsx"), os.path.join(DEMO, f"B5_Demo_{k}_HocVien.xlsx")) for k in ("Model", "DAX")]
    if "--check" in sys.argv:
        for k, teacher, student in files:
            for f in (teacher, student):
                if not os.path.exists(f):
                    print(f"[thiếu] {f}")
                    continue
                ps1 = os.path.join(tempfile.gettempdir(), "mci_check_demo.ps1")
                with open(ps1, "w", encoding="utf-8-sig") as fh:
                    fh.write(check_ps(f))
                r = subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", ps1],
                                   capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=600)
                print(f"== {os.path.basename(f)}\n{r.stdout}{r.stderr}")
        return
    if not os.path.exists(B4_ANSWER):
        sys.exit(f"Không thấy file khởi đầu: {B4_ANSWER}")
    os.makedirs(DEMO, exist_ok=True)
    for k, teacher, student in files:
        sp = SPECS[k]
        print(f"Dựng {os.path.basename(teacher)} (từ đáp án B4, Excel qua COM, vài phút)...")
        _, log = run(B4_ANSWER, teacher, delete_sheets=DELETE, rels=sp["rels"], cells=[pv_trong(x) for x in PV_TRONG[k]] + [huong_dan(k, False), PCT_SHARE_FIX], active_sheet="Sales")
        for line in log:
            print("  ·", line)
        print(f"Dựng {os.path.basename(student)} (từ bản giảng viên: Huong_dan lên đầu, tiêu đề VÍ DỤ)...")
        _, log = run(teacher, student, cells=[title_only(k, True)] + [Cells(x, [], fill={"A3": "E2EFDA"}) for x in PV_TRONG[k]], first_sheets=["Huong_dan"], active_sheet="Huong_dan")
        for line in log:
            print("  ·", line)
    print("\nXong. Chạy lại với --check để in số bảng / relationship / measure / sheet của 4 file.")


if __name__ == "__main__":
    main()
