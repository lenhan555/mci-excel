r"""Dựng bản mẫu giảng viên Buổi 7: 1_Sessions/B7_Capstone/GiangVien/B7_Mau_GiangVien.xlsx.

Xuất phát từ GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx (đã có query, Data Model, 7 quan hệ, 6 measure cơ sở; file gốc không bị sửa).
Thêm (Excel qua COM, datamodel_com.py; số liệu đối chiếu tính từ CSV + Lookups bằng pandas, không gõ tay):

  Measure   Revenue PY, Revenue LFL, Revenue LFL PY, Target Guard (trợ giúp) và 6 measure dẫn xuất:
            AOV, GM %, Net GM %, Revenue vs Target %, Revenue YoY %, Revenue LFL YoY %
  Sheet     Dashboard, Brief, KPI_Cards, Pivot_Target, Insight, Doi_soat, Ghi_chu_DAX, Kiem_tra_Mau, Kiem_tra_KhoiDau,
            Huong_dan (cuối); ẩn: Pivot_Nguon (PivotTable nguồn của PivotChart), Data_Dash (CUBEVALUE cho thẻ KPI, bảng RAG)
  Dashboard thẻ KPI, 2 PivotChart xu hướng, 1 PivotChart theo kênh, cột RAG theo chi nhánh, cột YoY và like-for-like, bảng RAG;
            3 Slicer (Tháng, Kênh, Chi nhánh); Protect Sheet (Slicer mở khóa, tick Use PivotTable & PivotChart)

Việc Excel không làm được qua COM (script không làm, ghi trong Ghi_chu_DAX): Mark as Date Table (mô hình nhúng của Excel ở mức
tương thích 1103, không nhận TMSL/XMLA), Hide from Client Tools.

CHỈ CHẠY TRÊN WINDOWS. Từ thư mục MCI Excel:
    python 2_Dataset\_generator\build_b7_mau.py
Mỗi lần chạy mở một phiên Excel riêng (không đụng phiên Excel của người dùng). Đóng B7_Mau_GiangVien.xlsx nếu đang mở.
"""
import glob, json, os, sys

GEN = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, GEN)
import pandas as pd
import openpyxl
from datamodel_com import Measure, Cells, run as dm_run, _ps, _bgr, _sheet_get_or_add

for s_ in (sys.stdout, sys.stderr):
    if hasattr(s_, "reconfigure"):
        s_.reconfigure(encoding="utf-8", errors="replace")

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(GEN)))
B7 = os.path.join(ROOT, "1_Sessions", "B7_Capstone")
DATA = os.path.join(B7, "Du_lieu_Capstone")
SRC = os.path.join(B7, "GiangVien", "B7_KhoiDau_DaCoMoHinh.xlsx")
OUT = os.path.join(B7, "GiangVien", "B7_Mau_GiangVien.xlsx")
CN = "ThisWorkbookDataModel"

# ---------------------------------------------------------------- số liệu nguồn (pandas)


def vn(x, nd=0):
    """Số kiểu Việt trong chữ: 1.234.567,8"""
    s = f"{x:,.{nd}f}"
    return s.replace(",", "X").replace(".", ",").replace("X", ".")


def pc(x, nd=1):
    return vn(x * 100, nd) + "%"


def lookup(name):
    wb = openpyxl.load_workbook(os.path.join(DATA, "HatViet_Lookups.xlsx"), data_only=True)
    for ws in wb:
        if name in ws.tables:
            rows = [[c.value for c in r] for r in ws[ws.tables[name].ref]]
            return pd.DataFrame(rows[1:], columns=rows[0])


def load_sales(files):
    parts = [pd.read_csv(f, dtype=str, encoding="utf-8-sig", keep_default_na=False) for f in files]
    raw = sum(len(p) for p in parts)
    df = pd.concat(parts)
    pad = int((df.Branch_Code != df.Branch_Code.str.strip()).sum())
    low = int((df.SKU != df.SKU.str.upper()).sum())
    df["Branch_Code"] = df.Branch_Code.str.strip()
    df["SKU"] = df.SKU.str.upper()
    clean = df.drop_duplicates()
    return clean.copy(), dict(raw=raw, clean=len(clean), dup=raw - len(clean), pad=pad, low=low)


def enrich(df):
    df["Order_Time"] = pd.to_datetime(df.Order_Time, format="%d/%m/%Y %H:%M")
    df["Unit_Price"] = df.Unit_Price.str.replace(".", "", regex=False).astype(int)
    df["Qty"] = df.Qty.astype(int)
    df["Disc"] = df.Discount_Pct.astype(float)
    prod = lookup("tblProduct").sort_values("Updated_At", ascending=False).drop_duplicates("SKU")
    ch, br = lookup("tblChannel"), lookup("tblBranch")
    df = (df.merge(prod[["SKU", "Product_Name", "Category", "Unit_Cost"]], on="SKU", how="left")
            .merge(ch, on="Channel_Code", how="left")
            .merge(br[["Branch_Code", "Region", "Open_Date"]], on="Branch_Code", how="left"))
    df["Rev"] = df.Qty * df.Unit_Price * (1 - df.Disc / 100)
    df["COGS"] = df.Qty * df.Unit_Cost.astype(float)
    df["Com"] = df.Rev * df.Commission_Rate.astype(float)
    df["Y"], df["M"] = df.Order_Time.dt.year, df.Order_Time.dt.month
    return df, br, prod


def reference():
    base = sorted(glob.glob(os.path.join(DATA, "Sales", "*.csv")))
    dec_path = os.path.join(B7, "GiangVien", "New_Month", "Sales_2025-12.csv")
    df0, st0 = load_sales(base)
    df, br, prod = enrich(df0)
    _, st_dec = load_sales([dec_path])
    dec_df = enrich(load_sales([dec_path])[0])[0]
    tg = openpyxl.load_workbook(os.path.join(DATA, "HatViet_Target_2025.xlsx"), data_only=True).active
    T = {}
    for r in list(tg.iter_rows(values_only=True))[3:13]:
        for m in range(1, 13):
            T[(r[0], m)] = r[1 + m] or 0
    d25 = df[df.Y == 2025]
    R = dict(df=df, d25=d25, T=T, br=br, prod=prod, st=st0, st_dec=st_dec)
    R["rows"], R["rev"] = len(df), float(df.Rev.sum())
    R["dec_rows"], R["dec_rev"], R["dec_orders"] = len(dec_df), float(dec_df.Rev.sum()), dec_df.Order_ID.nunique()
    R["blank_cust"] = float((df.Customer_ID == "").mean())

    def stats(d):
        rev = float(d.Rev.sum())
        return dict(rev=rev, orders=d.Order_ID.nunique(), cogs=float(d.COGS.sum()), com=float(d.Com.sum()))
    R["stats"] = stats
    mon = {}
    for m in range(1, 12):
        s = stats(d25[d25.M == m])
        s["target"] = sum(T[(b, m)] for b in br.Branch_Code)
        s["aov"] = s["rev"] / s["orders"]
        s["gm"] = (s["rev"] - s["cogs"]) / s["rev"]
        s["net"] = (s["rev"] - s["cogs"] - s["com"]) / s["rev"]
        s["att"] = s["rev"] / s["target"]
        mon[m] = s
    R["mon"] = mon
    d24 = df[df.Y == 2024]
    lfl = lambda d: d[d.Branch_Code != "HV10"]
    R["yoy"] = {m: d25[d25.M == m].Rev.sum() / d24[d24.M == m].Rev.sum() - 1 for m in range(1, 12)}
    R["lfl"] = {m: lfl(d25)[lfl(d25).M == m].Rev.sum() / lfl(d24)[lfl(d24).M == m].Rev.sum() - 1 for m in range(1, 12)}
    R["rev24"] = {m: float(d24[d24.M == m].Rev.sum()) for m in range(1, 13)}
    R["rev25_lfl_t1"] = float(lfl(d25)[lfl(d25).M == 1].Rev.sum())
    R["rev24_lfl_t1"] = float(lfl(d24)[lfl(d24).M == 1].Rev.sum())
    R["att_br"] = lambda b, m: (d25[(d25.Branch_Code == b) & (d25.M == m)].Rev.sum() / T[(b, m)]) if T[(b, m)] else None
    # kênh
    chan = {}
    for m in (1, 11):
        x = d25[d25.M == m]
        for c, g in x.groupby("Channel_Code"):
            s = stats(g)
            chan[(c, m)] = dict(aov=s["rev"] / s["orders"], gm=(s["rev"] - s["cogs"]) / s["rev"], net=(s["rev"] - s["cogs"] - s["com"]) / s["rev"])
    R["chan"] = chan
    R["deliv_share"] = {m: float(d25[(d25.M == m) & d25.Channel_Code.isin(["GRAB", "SHOPEE"])].Rev.sum() / d25[d25.M == m].Rev.sum()) for m in (1, 11)}
    R["com_deliv_ytd"] = float(d25[d25.Channel_Code.isin(["GRAB", "SHOPEE"])].Com.sum())
    R["net_drop_vnd"] = (mon[1]["net"] - mon[11]["net"]) * mon[11]["rev"]
    # phép thử C4: danh mục Cà phê tháng 1/2025
    cf = d25[(d25.M == 1) & (d25.Category == "Cà phê")]
    R["cf_t1"] = dict(rev=float(cf.Rev.sum()), orders=cf.Order_ID.nunique(), lines=len(cf))
    # bão
    storm = ("HV04", "HV05", "HV06")
    R["storm_target"] = sum(T[(b, 10)] for b in storm)
    R["storm_rev"] = float(sum(d25[(d25.Branch_Code == b) & (d25.M == 10)].Rev.sum() for b in storm))
    oth = [b for b in br.Branch_Code if b not in storm and b != "HV10"]
    R["others_t10"] = float(d25[(d25.Branch_Code.isin(oth)) & (d25.M == 10)].Rev.sum() / sum(T[(b, 10)] for b in oth))
    R["hv10_t11_rev"] = float(d25[(d25.Branch_Code == "HV10") & (d25.M == 11)].Rev.sum())
    # Cold Brew
    cafe = d25[d25.Category == "Cà phê"]
    sh = lambda m, sku: float(cafe[(cafe.M == m) & (cafe.SKU == sku)].Rev.sum() / cafe[cafe.M == m].Rev.sum())
    gmc = lambda m: float((cafe[cafe.M == m].Rev.sum() - cafe[cafe.M == m].COGS.sum()) / cafe[cafe.M == m].Rev.sum())
    R["cb"] = dict(cb6=sh(6, "CF08"), cb11=sh(11, "CF08"), cf02_5=sh(5, "CF02"), cf02_11=sh(11, "CF02"), gm6=gmc(6), gm11=gmc(11))
    x = d25[d25.M == 11]
    gmp = lambda sku: float((x[x.SKU == sku].Rev.sum() - x[x.SKU == sku].COGS.sum()) / x[x.SKU == sku].Rev.sum())
    R["cb"].update(rev11=float(x[x.SKU == "CF08"].Rev.sum()), gm_cb11=gmp("CF08"), gm_cf02_11=gmp("CF02"))
    # Doanh thu 2025 T1..T11 / Target năm
    R["target_total"] = sum(T.values())
    return R


R = reference()
M1 = R["mon"][1]

# số khóa người dùng giao: lệch là dừng (không im lặng)
assert round(M1["rev"]) == 236751800 and M1["orders"] == 2772, "T1 doanh thu / đơn lệch số khóa"
assert round(M1["aov"]) == 85408 and round(M1["gm"], 3) == 0.669 and round(M1["net"], 3) == 0.640, "AOV / GM / Net GM lệch số khóa"
assert round(M1["att"], 3) == 0.866 and round(R["mon"][2]["att"], 3) == 1.054 and round(R["mon"][3]["att"], 3) == 0.979, "Đạt target lệch số khóa"
assert R["rows"] == 110028 and round(R["rev"]) == 5733508000 and R["dec_rows"] == 6099 and round(R["dec_rev"]) == 338081500

# ---------------------------------------------------------------- measure
REV_LINE = "Sales[Qty] * Sales[Unit_Price] * (1 - Sales[Discount_Pct] / 100)"
GUARD = ("IF(ISCROSSFILTERED(tblChannel[Channel_Code]) || ISCROSSFILTERED(tblProduct[SKU]) || ISCROSSFILTERED(tblCustomer[Customer_ID]), "
         "BLANK(), [Total Target])")
LFL_FILTER = "tblBranch[Open_Date] < DATE(2025, 1, 1)"
NEW = [  # (tên, bảng, DAX, định dạng, tầng, ghi chú)
    ("Revenue PY", "Sales", "CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))", "int", "Trợ giúp",
     "Doanh thu cùng kỳ năm trước: dời bộ lọc Calendar[Date] lùi một năm."),
    ("Revenue LFL", "Sales", f"CALCULATE([Total Revenue], {LFL_FILTER})", "int", "Trợ giúp",
     "Doanh thu chỉ tính chi nhánh khai trương trước 01/01/2025 (bỏ HV10, mở 01/09/2025)."),
    ("Revenue LFL PY", "Sales", f"CALCULATE([Revenue PY], {LFL_FILTER})", "int", "Trợ giúp",
     "Doanh thu cùng kỳ năm trước của đúng nhóm chi nhánh like-for-like."),
    ("Target Guard", "Target_2025", GUARD, "int", "Trợ giúp",
     "Total Target, trả BLANK khi đang lọc theo kênh, sản phẩm hoặc khách (Target_2025 không có các chiều này)."),
    ("AOV", "Sales", "DIVIDE([Total Revenue], [Orders])", "int", "Dẫn xuất", "Doanh thu chia số đơn."),
    ("GM %", "Sales", "DIVIDE([Total Revenue] - [Total COGS], [Total Revenue])", "pct1", "Dẫn xuất", "Biên lợi nhuận gộp, tổng chia tổng."),
    ("Net GM %", "Sales", "DIVIDE([Total Revenue] - [Total COGS] - [Total Commission], [Total Revenue])", "pct1", "Dẫn xuất",
     "Biên sau hoa hồng nền tảng."),
    ("Revenue vs Target %", "Sales", "DIVIDE([Total Revenue], [Target Guard])", "pct1", "Dẫn xuất",
     "Doanh thu chia Target; BLANK khi lọc kênh, sản phẩm hoặc khách vì Target không có các chiều đó."),
    ("Revenue YoY %", "Sales", "DIVIDE([Total Revenue] - [Revenue PY], [Revenue PY])", "pct1", "So sánh", "Tăng trưởng so với cùng kỳ năm trước, toàn chuỗi."),
    ("Revenue LFL YoY %", "Sales", "DIVIDE([Revenue LFL] - [Revenue LFL PY], [Revenue LFL PY])", "pct1", "So sánh",
     "Như YoY nhưng chỉ tính chi nhánh có mặt ở cả hai kỳ."),
]
measures = [Measure(n, t, d, f, desc) for n, t, d, f, _, desc in NEW]

# ---------------------------------------------------------------- công thức cube


def q(s):
    return '"' + s + '"'


def cv(measure, *args):
    """args: chuỗi member (có dấu [ ), tên Slicer (Slicer_...), hoặc biểu thức bắt đầu bằng '@' (giữ nguyên)."""
    out = [q(CN), q(f"[Measures].[{measure}]")]
    for a in args:
        if a.startswith("@"):
            out.append(a[1:])
        elif a.startswith("Slicer_"):
            out.append(a)
        else:
            out.append(q(a))
    return "=CUBEVALUE(" + ",".join(out) + ")"


def mem(field, key):
    return f"{field}.&[{key}]"


NAM25 = mem("[Calendar].[Nam]", 2025)


def mth(m, y=2025):
    return [mem("[Calendar].[Nam]", y), mem("[Calendar].[Thang]", m)]


SLC = ["Slicer_Thang", "Slicer_Kenh", "Slicer_ChiNhanh"]

# ---------------------------------------------------------------- Data_Dash (ẩn)
DD = [
    ("A1", "Data_Dash: số liệu thô cho Dashboard (CUBEVALUE từ Data Model, nghe Slicer Tháng, Kênh, Chi nhánh). Sheet ẩn, không chỉnh tay."),
    ("A3", "Tháng đang chọn"), ("B3", f'=IFERROR(VALUE(CUBERANKEDMEMBER("{CN}",Slicer_Thang,1)),0)'),
    ("A4", "Kênh đang chọn"), ("B4", f'=IFERROR(IF(CUBERANKEDMEMBER("{CN}",Slicer_Kenh,1)="All","Tất cả kênh",CUBERANKEDMEMBER("{CN}",Slicer_Kenh,1)),"")'),
    ("A5", "Chi nhánh đang chọn"), ("B5", f'=IFERROR(IF(CUBERANKEDMEMBER("{CN}",Slicer_ChiNhanh,1)="All","Tất cả chi nhánh","đang lọc chi nhánh"),"")'),
    ("A6", "Năm của kỳ trước"), ("B6", "=IF(B3=1,2024,2025)"),
    ("A7", "Tháng của kỳ trước"), ("B7", "=IF(B3=1,12,B3-1)"),
    ("A8", "Ngưỡng Đạt (RAG)"), ("B8", 1.0),
    ("A9", "Ngưỡng Cảnh báo (RAG)"), ("B9", 0.9),
    ("A11", "KPI"), ("B11", "Hiện tại"), ("C11", "Tháng trước"),
]
KP = [("Total Revenue", 12), ("Orders", 13), ("AOV", 14), ("GM %", 15), ("Net GM %", 16)]
for name, r in KP:
    DD += [(f"A{r}", name),
           (f"B{r}", cv(name, NAM25, *SLC)),
           (f"C{r}", cv(name, '@"[Calendar].[Nam].&["&$B$6&"]"', '@"[Calendar].[Thang].&["&$B$7&"]"', "Slicer_Kenh", "Slicer_ChiNhanh"))]
for name, r in (("Target Guard", 17), ("Revenue vs Target %", 18), ("Revenue YoY %", 19), ("Revenue LFL YoY %", 20)):
    DD += [(f"A{r}", name), (f"B{r}", cv(name, NAM25, "Slicer_Thang", "Slicer_Kenh", "Slicer_ChiNhanh"))]
DD += [("A21", "Trạng thái RAG"),
       ("B21", '=IF(ISNUMBER(B18),IF(B18>=B8,"✔ Đạt",IF(B18>=B9,"▲ Cảnh báo","✘ Không đạt")),"Target không có chiều Kênh")')]
# khối chi nhánh: A..F cho biểu đồ (A là nhãn, B:D ba chuỗi RAG, E:F hai đường ngưỡng); H.. dữ liệu
DD += [("A24", "Chi nhánh"), ("B24", "Đạt (≥100%)"), ("C24", "Cảnh báo (90% đến dưới 100%)"), ("D24", "Không đạt (dưới 90%)"),
       ("E24", "Ngưỡng 100%"), ("F24", "Ngưỡng 90%"), ("H24", "Tên chi nhánh"), ("I24", "Doanh thu"), ("J24", "% target"), ("K24", "RAG")]
BR = R["br"].reset_index(drop=True)
BR_ROW0 = 25
for i, row in BR.iterrows():
    r = BR_ROW0 + i
    code = row.Branch_Code
    bm = mem("[tblBranch].[Branch_Code]", code)
    DD += [(f"A{r}", code),
           (f"B{r}", f"=IF(ISNUMBER(J{r}),IF(J{r}>=$B$8,J{r},NA()),NA())"),
           (f"C{r}", f"=IF(ISNUMBER(J{r}),IF(AND(J{r}<$B$8,J{r}>=$B$9),J{r},NA()),NA())"),
           (f"D{r}", f"=IF(ISNUMBER(J{r}),IF(J{r}<$B$9,J{r},NA()),NA())"),
           (f"E{r}", "=$B$8"), (f"F{r}", "=$B$9"),
           (f"H{r}", row.Branch_Name.replace("Hạt Việt ", "")),
           (f"I{r}", cv("Total Revenue", bm, NAM25, "Slicer_Thang", "Slicer_Kenh")),
           (f"J{r}", cv("Revenue vs Target %", bm, NAM25, "Slicer_Thang", "Slicer_Kenh")),
           (f"K{r}", f'=IF(ISNUMBER(J{r}),IF(J{r}>=$B$8,"✔",IF(J{r}>=$B$9,"▲","✘")),"-")')]
BR_ROWN = BR_ROW0 + len(BR) - 1
# khối YoY / like-for-like T9..T11
DD += [("A37", "Tháng"), ("B37", "Toàn chuỗi (YoY)"), ("C37", "Like-for-like (bỏ HV10)")]
for i, m in enumerate((9, 10, 11)):
    r = 38 + i
    DD += [(f"A{r}", f"T{m}/2025"),
           (f"B{r}", cv("Revenue YoY %", *mth(m), "Slicer_Kenh", "Slicer_ChiNhanh")),
           (f"C{r}", cv("Revenue LFL YoY %", *mth(m), "Slicer_Kenh", "Slicer_ChiNhanh"))]
# tiêu đề biểu đồ (câu kết luận) và dòng phụ của Dashboard
DD += [("A44", "Tiêu đề chart RAG"),
       ("B44", f'="Tháng "&B3&"/2025: "&COUNTIF(K{BR_ROW0}:K{BR_ROWN},"✘")&" chi nhánh dưới 90% target, "&COUNTIF(K{BR_ROW0}:K{BR_ROWN},"▲")&" cảnh báo, "&COUNTIF(K{BR_ROW0}:K{BR_ROWN},"✔")&" đạt"'),
       ("A45", "Tiêu đề chart YoY"),
       ("B45", '=IF(AND(ISNUMBER(B40),ISNUMBER(C40)),"Bỏ HV10, tăng trưởng tháng 11 còn "&ROUND(C40*100,1)&"% thay vì "&ROUND(B40*100,1)&"%","Tăng trưởng cùng kỳ: toàn chuỗi và like-for-like")'),
       ("A46", "Dòng phụ Dashboard"),
       ("B46", '="Người xem: Ban điều hành Hạt Việt Coffee  ·  Tháng "&B3&"/2025  ·  "&B4&"  ·  "&B5&"  ·  Dữ liệu: Data Model (Sales, Target_2025), làm mới hằng tháng"')]
dd = Cells("Data_Dash", DD, widths={"A": 26, "B": 18, "C": 22, "D": 22, "E": 14, "F": 14, "H": 22, "I": 16, "J": 12, "K": 8},
           numfmt={"B12:C14": "#,##0", "B15:C16": "0.0%", "B17": "#,##0", "B18:B20": "0.0%", f"B{BR_ROW0}:F{BR_ROWN}": "0.0%",
                   f"I{BR_ROW0}:I{BR_ROWN}": "#,##0", f"J{BR_ROW0}:J{BR_ROWN}": "0.0%", "B38:C40": "0.0%", "B8:B9": "0%"},
           bold=["A11:C11", "A24:K24", "A37:C37"])

# ---------------------------------------------------------------- Dashboard (ô; định dạng ở raw_post)
CARDS = [  # (nhãn, ô Data_Dash hiện tại, định dạng, ô tháng trước)
    ("DOANH THU (VNĐ)", "B12", "#,##0", "C12"),
    ("SỐ ĐƠN", "B13", "#,##0", "C13"),
    ("AOV (GIÁ TRỊ ĐƠN TRUNG BÌNH, VNĐ)", "B14", "#,##0", "C14"),
    ("BIÊN LỢI NHUẬN GỘP (GM %)", "B15", "0.0%", "C15"),
    ("BIÊN SAU HOA HỒNG (NET GM %)", "B16", "0.0%", "C16"),
]
CARD_COL0 = [2, 5, 8, 11, 14]   # B, E, H, K, N (mỗi thẻ 3 cột)


def col(n):
    return openpyxl.utils.get_column_letter(n)


DSH = [("B2", "Hạt Việt Coffee  ·  Báo cáo kinh doanh hằng tháng"), ("B3", "=Data_Dash!B46")]
for (lab, cur, nf, prev), c0 in zip(CARDS, CARD_COL0):
    a, b, c = col(c0), col(c0 + 1), col(c0 + 2)
    DSH += [(f"{a}5", lab), (f"{a}6", f"=Data_Dash!{cur}"), (f"{a}11", "Tháng trước"), (f"{c}11", f"=Data_Dash!{prev}")]
# thẻ Doanh thu: target, % target, RAG, cùng kỳ
DSH += [("B7", "Target tháng"), ("D7", "=Data_Dash!B17"), ("B8", "Đạt target"), ("D8", "=Data_Dash!B18"),
        ("B9", "=Data_Dash!B21"), ("B10", "So với cùng kỳ năm trước"), ("D10", "=Data_Dash!B19")]
DSH += [("B13", "XU HƯỚNG VÀ SO SÁNH"), ("B31", "CHI TIẾT THEO CHI NHÁNH VÀ KÊNH")]
DSH += [("B29", "Chú thích: tháng 10 đạt 99,0% target vì bão miền Trung 07 đến 20/10 (HV04, HV05, HV06). Tháng 1 là tháng duy nhất dưới 90%. Tháng 12 chưa có doanh thu."),
        ("I29", "HV10 khai trương 01/09/2025 nên chưa có cùng kỳ năm 2024: cột Toàn chuỗi cao hơn like-for-like.")]
# bảng RAG M32:P42
DSH += [("M32", "Chi nhánh"), ("N32", "Doanh thu"), ("O32", "% target"), ("P32", "RAG")]
for i in range(len(BR)):
    r, d = 33 + i, BR_ROW0 + i
    DSH += [(f"M{r}", f"=Data_Dash!A{d}&\" \"&Data_Dash!H{d}"), (f"N{r}", f"=Data_Dash!I{d}"), (f"O{r}", f"=Data_Dash!J{d}"), (f"P{r}", f"=Data_Dash!K{d}")]
DSH += [("M44", "RAG: ✔ Đạt từ 100% · ▲ Cảnh báo từ 90% đến dưới 100% · ✘ Không đạt dưới 90% (theo Warning 90% của KPI Dictionary)")]
DSH += [("B48", "Cách đọc: Slicer Tháng, Kênh và Chi nhánh đổi thẻ KPI, cột YoY (cột RAG theo chi nhánh chỉ nghe Tháng và Kênh, vì mỗi cột đã là một chi nhánh) và các PivotChart. Hai chart xu hướng theo tháng (doanh thu so với target, biên) "
                "chỉ nối Slicer Kênh và Chi nhánh vì trục của chúng đã là tháng. Chọn một kênh thì target không so sánh được (Target_2025 không có chiều kênh), "
                "thẻ hiện 'Target không có chiều Kênh'."),
        ("B49", "Nguồn: Power Query (Sales, lookups, Target_2025, Calendar) → Data Model → measure → CUBEVALUE và PivotChart. Không có công thức KPI ở tầng hiển thị.")]
dash = Cells("Dashboard", DSH)

# ---------------------------------------------------------------- Brief
Q = [  # (câu hỏi, chỉ số, chiều, thời gian, mốc so sánh, visual, câu vì sao tiếp theo)
    ("Q1. Doanh thu tháng 11/2025 đạt bao nhiêu % target, so với tháng 10 và cùng kỳ 2024?", "Total Revenue, Revenue vs Target %, Revenue YoY %", "Toàn chuỗi",
     "Tháng 11/2025", "Target tháng, tháng 10/2025, tháng 11/2024", "Thẻ Doanh thu (target, RAG, cùng kỳ, tháng trước) và combo doanh thu so với target",
     "Vì sao tháng 1 chỉ đạt 86,6% target trong khi các tháng sau gần 100%?"),
    ("Q2. Chi nhánh nào dưới 90% target trong tháng 10 và 11/2025?", "Revenue vs Target %", "Chi nhánh", "Tháng 10 và 11/2025",
     "Ngưỡng 90% và 100% (RAG)", "Cột RAG theo chi nhánh và bảng RAG",
     "Chi nhánh dưới 90% là do làm kém hay do sự kiện bên ngoài (thời tiết, khai trương)?"),
    ("Q3. Biên lợi nhuận gộp sau hoa hồng theo kênh bán thay đổi thế nào từ tháng 1 đến tháng 11/2025?", "GM %, Net GM %", "Kênh bán, tháng",
     "Tháng 1 đến tháng 11/2025", "GM % trước hoa hồng; tháng 1/2025", "Line GM % và Net GM % theo tháng; cột biên theo kênh",
     "Kênh giao hàng tăng tỷ trọng thì biên sau hoa hồng của cả chuỗi giảm bao nhiêu?"),
    ("Q4. Tăng trưởng YoY tháng 9 đến 11/2025 của chuỗi là bao nhiêu, và còn bao nhiêu nếu bỏ chi nhánh khai trương trong năm?",
     "Revenue YoY %, Revenue LFL YoY %", "Toàn chuỗi, chi nhánh", "Tháng 9 đến 11/2025", "Cùng kỳ 2024; toàn chuỗi so với like-for-like",
     "Cột YoY và like-for-like", "Chi nhánh mới (HV10) đang ở đâu trên đường tăng dần đến target?"),
]
BRIEF = [("A1", "BRIEF DASHBOARD HẠT VIỆT COFFEE (bản mẫu giảng viên)"),
         ("A2", "Dùng ở Slide 15 và Slide 21. Mỗi câu hỏi có đủ chỉ số, chiều, thời gian và mốc so sánh; cột G chỉ visual trên sheet Dashboard trả lời câu đó."),
         ("A4", "Người xem"), ("B4", "Lan Phương, Giám đốc Vận hành Hạt Việt Coffee, và Ban điều hành họp cuối năm."),
         ("A5", "Tần suất refresh"), ("B5", "Hằng tháng, khi phòng Vận hành xuất file POS mới: thả file vào thư mục Sales rồi Data → Refresh All."),
         ("A6", "Quyết định hỗ trợ"), ("B6", "Chi nhánh và kênh nào cần can thiệp; điều chỉnh target 2026; chính sách cho kênh giao hàng."),
         ("A8", "CÂU HỎI ĐO LƯỜNG ĐƯỢC"),
         ("A9", "#"), ("B9", "Câu hỏi"), ("C9", "Chỉ số"), ("D9", "Chiều"), ("E9", "Thời gian"), ("F9", "Mốc so sánh"), ("G9", "Visual trả lời"),
         ("H9", "Câu hỏi 'vì sao' tiếp theo")]
for i, qq in enumerate(Q):
    r = 10 + i
    BRIEF += [(f"A{r}", i + 1), (f"B{r}", qq[0]), (f"C{r}", qq[1]), (f"D{r}", qq[2]), (f"E{r}", qq[3]), (f"F{r}", qq[4]), (f"G{r}", qq[5]), (f"H{r}", qq[6])]
BRIEF += [("A15", "DỮ LIỆU CHƯA TRẢ LỜI ĐƯỢC"),
          ("A16", "1"), ("B16", f"{pc(R['blank_cust'])} số dòng bán (gần hai phần ba) không có Customer_ID: không biết khách ngoài thẻ thành viên là ai, nên chưa trả lời được "
                                "câu hỏi về khách mới hay khách quay lại."),
          ("A17", "2"), ("B17", "Target_2025 chỉ có chiều chi nhánh và tháng: không đánh giá được mức đạt target theo sản phẩm hay theo kênh."),
          ("A18", "3"), ("B18", "Chưa có chi phí vận hành (thuê mặt bằng, nhân sự): chỉ tính được biên gộp và biên sau hoa hồng, chưa phải lợi nhuận ròng."),
          ("A19", "4"), ("B19", "Chưa có lịch sự kiện (bão, khuyến mãi, ngày lễ): nguyên nhân ngoài dữ liệu phải hỏi phòng Vận hành.")]
brief = Cells("Brief", BRIEF, widths={"A": 18, "B": 52, "C": 30, "D": 22, "E": 20, "F": 30, "G": 40, "H": 40},
              bold=["A4:A6", "A8", "A15", "A9:H9"], fill={"A9:H9": "203864"}, font_color={"A9:H9": "FFFFFF"}, wrap=["B4:B6", "A10:H13", "B16:B19", "A2"], title="x")

# ---------------------------------------------------------------- KPI_Cards
KC0 = 5  # dòng đầu bảng thẻ
KPI = [  # (measure, tầng, định nghĩa, nhãn công thức, grain, chiều, target, định dạng, cube args, ô tay, chú thích đối soát)
    ("Total Revenue", "Cơ sở", "Qty x Unit_Price x (1 - Discount_Pct/100), Unit_Price lấy từ Sales", "SUMX(Sales, Qty*Unit_Price*(1-Discount_Pct/100))",
     "Dòng bán", "Chi nhánh, kênh, sản phẩm, khách, ngày", "Target_2025 (chi nhánh x tháng)", "#,##0", "=B26"),
    ("Total COGS", "Cơ sở", "Qty x Unit_Cost (tblProduct)", "SUMX(Sales, Qty*RELATED(tblProduct[Unit_Cost]))", "Dòng bán",
     "Chi nhánh, kênh, sản phẩm, khách, ngày", "Không có", "#,##0", "=B28"),
    ("Total Commission", "Cơ sở", "Doanh thu dòng x Commission_Rate của kênh (thang tỷ lệ: 0,25 = 25%)", "SUMX(Sales, doanh thu dòng * RELATED(tblChannel[Commission_Rate]))",
     "Dòng bán", "Chi nhánh, kênh, sản phẩm, khách, ngày", "Không có", "#,##0", "=B29"),
    ("Orders", "Cơ sở", "Số Order_ID khác nhau", "DISTINCTCOUNT(Sales[Order_ID])", "Đơn", "Chi nhánh, kênh, sản phẩm, khách, ngày", "Không có", "#,##0", "=B27"),
    ("Total Target", "Cơ sở", "Tổng Target_2025", "SUM(Target_2025[Target])", "Chi nhánh x tháng", "Chi nhánh, ngày (Calendar). Không có sản phẩm, kênh",
     "Là target", "#,##0", "=B30"),
    ("AOV", "Dẫn xuất", "Total Revenue chia Orders", "DIVIDE([Total Revenue], [Orders])", "Đơn", "Như Total Revenue", "Không có", "#,##0", "=B26/B27"),
    ("GM %", "Dẫn xuất", "(Doanh thu - COGS) chia Doanh thu", "DIVIDE([Total Revenue] - [Total COGS], [Total Revenue])", "Dòng bán", "Như Total Revenue",
     "Không có", "0.0%", "=(B26-B28)/B26"),
    ("Net GM %", "Dẫn xuất", "(Doanh thu - COGS - Hoa hồng) chia Doanh thu", "DIVIDE([Total Revenue] - [Total COGS] - [Total Commission], [Total Revenue])", "Dòng bán",
     "Như Total Revenue", "Không có", "0.0%", "=(B26-B28-B29)/B26"),
    ("Revenue vs Target %", "Dẫn xuất", "Doanh thu chia Target cùng chi nhánh, cùng tháng", "DIVIDE([Total Revenue], [Target Guard])", "Chi nhánh x tháng",
     "Chi nhánh, ngày. BLANK khi lọc kênh, sản phẩm, khách", "RAG: ✔ từ 100% · ▲ 90% đến dưới 100% · ✘ dưới 90%", "0.0%", "=B26/B30"),
    ("Revenue YoY %", "So sánh", "Doanh thu so với cùng kỳ năm trước", "DIVIDE([Total Revenue] - [Revenue PY], [Revenue PY])", "Tháng", "Chi nhánh, kênh, sản phẩm, khách",
     "Không có", "0.0%", "=B26/B31-1"),
    ("Revenue LFL YoY %", "So sánh", "Như YoY, chỉ tính chi nhánh khai trương trước 01/01/2025", "DIVIDE([Revenue LFL] - [Revenue LFL PY], [Revenue LFL PY])", "Tháng",
     "Chi nhánh, kênh, sản phẩm, khách", "Không có", "0.0%", "=B32/B33-1"),
]
KC = [("A1", "THẺ KPI VÀ ĐỐI SOÁT THÁNG 1/2025 (bản mẫu giảng viên)"),
      ("A2", "Mỗi dòng là một thẻ KPI: định nghĩa, công thức, grain, chiều lọc được, target. Cột H đọc measure từ Data Model; cột I tính tay từ số nguồn ở khối bên dưới "
             "(ô B26 đến B33); ba cột cuối cho biết hai cách tính có khớp nhau không."),
      ("A4", "Measure"), ("B4", "Tầng"), ("C4", "Định nghĩa (theo brief)"), ("D4", "Công thức DAX (rút gọn)"), ("E4", "Grain"), ("F4", "Chiều lọc được"),
      ("G4", "Target / ngưỡng"), ("H4", "Measure tháng 1/2025"), ("I4", "Tính tay từ số nguồn"), ("J4", "Chênh"), ("K4", "Khớp?")]
kc_fmt = {}
for i, (nm, tang, d, f, grain, dim, tgt, nf, hand) in enumerate(KPI):
    r = KC0 + i
    KC += [(f"A{r}", nm), (f"B{r}", tang), (f"C{r}", d), (f"D{r}", f), (f"E{r}", grain), (f"F{r}", dim), (f"G{r}", tgt),
           (f"H{r}", cv(nm, *mth(1))), (f"I{r}", hand), (f"J{r}", f"=H{r}-I{r}"),
           (f"K{r}", f'=IF(ABS(J{r})<={0.0005 if nf == "0.0%" else 0.5},"✔","✘")')]
    kc_fmt[f"H{r}:J{r}"] = nf
KC_LAST = KC0 + len(KPI) - 1
src_rows = [  # (nhãn, giá trị)  B26.. : khối số nguồn
    ("Doanh thu T1/2025", M1["rev"]), ("Số đơn T1/2025", M1["orders"]), ("Giá vốn T1/2025", M1["cogs"]), ("Hoa hồng T1/2025", M1["com"]),
    ("Target T1/2025", M1["target"]), ("Doanh thu T1/2024", R["rev24"][1]),
    ("Doanh thu T1/2025, không tính HV10", R["rev25_lfl_t1"]), ("Doanh thu T1/2024, không tính HV10", R["rev24_lfl_t1"]),
]
KC += [("A24", "SỐ NGUỒN THÁNG 1/2025 (tính trực tiếp từ CSV và Lookups, không qua Data Model)"),
       ("A25", "Chỉ tiêu"), ("B25", "Số nguồn"), ("C25", "Ghi chú")]
for i, (lab, v) in enumerate(src_rows):
    KC += [(f"A{26 + i}", lab), (f"B{26 + i}", float(v))]
KC += [("C26", "Qty x Unit_Price x (1 - Discount_Pct/100) từng dòng, cộng lại"),
       ("C27", "Đếm Order_ID khác nhau"), ("C28", "Qty x Unit_Cost của tblProduct (giữ dòng Updated_At mới nhất cho BK03)"),
       ("C29", "Doanh thu dòng x Commission_Rate của kênh"), ("C30", "Tổng Target_2025 tháng 1 của 9 chi nhánh (HV10 chưa có target)"),
       ("C32", "HV10 mở 01/09/2025 nên tháng 1 không có doanh thu HV10: like-for-like bằng toàn chuỗi")]
# phép thử C4
CF = R["cf_t1"]
KC += [("A36", "PHÉP THỬ C4 (Slide 23): lọc danh mục Cà phê, tháng 1/2025, tính tay AOV rồi so với measure"),
       ("A37", "Doanh thu danh mục Cà phê (nguồn)"), ("B37", float(CF["rev"])),
       ("A38", "Số đơn có dòng Cà phê (nguồn)"), ("B38", float(CF["orders"])),
       ("A39", "AOV tính tay: doanh thu chia số đơn"), ("B39", "=B37/B38"),
       ("A40", "AOV measure (lọc Category = Cà phê)"), ("B40", cv("AOV", *mth(1), mem("[tblProduct].[Category]", "Cà phê"))),
       ("A41", "Chênh"), ("B41", "=B40-B39"), ("A42", "Khớp?"), ("B42", '=IF(ABS(B41)<0.5,"✔","✘")'),
       ("A43", "Sai: trung bình doanh thu theo dòng"), ("B43", f"=B37/{CF['lines']}"),
       ("C43", f"AVERAGE trên {vn(CF['lines'])} dòng, không phải trên {vn(CF['orders'])} đơn: một đơn nhiều dòng bị tính nhiều lần, nên lệch AOV.")]
kc_fmt.update({"B26:B33": "#,##0", "B37:B41": "#,##0", "B43": "#,##0"})
kpi_cards = Cells("KPI_Cards", KC, widths={"A": 34, "B": 16, "C": 46, "D": 56, "E": 18, "F": 34, "G": 30, "H": 20, "I": 20, "J": 10, "K": 8},
                  numfmt=kc_fmt, bold=["A4:K4", "A24", "A25:C25", "A36"], fill={"A4:K4": "203864", "A25:C25": "203864"},
                  font_color={"A4:K4": "FFFFFF", "A25:C25": "FFFFFF"}, wrap=[f"A{KC0}:G{KC_LAST}", "A2", "C26:C32", "C43"], title="x")

# ---------------------------------------------------------------- Ghi_chu_DAX
GD = [("A1", "GHI CHÚ DAX: công thức đầy đủ của 16 measure và những chỗ cần biết"),
      ("A2", "Sáu measure cơ sở có sẵn trong file khởi đầu; bốn measure trợ giúp và sáu measure dẫn xuất do bản mẫu thêm. Gõ trong Power Pivot, "
             "hoặc Data → Manage Data Model → Calculation Area."),
      ("A4", "Measure"), ("B4", "Tầng"), ("C4", "Bảng chứa"), ("D4", "Công thức DAX"), ("E4", "Ghi chú")]
base_dax = [
    ("Total Revenue", "Cơ sở", "Sales", f"SUMX(Sales, {REV_LINE})", "Discount_Pct thang phần trăm (0, 10, 20), nên chia 100. Unit_Price lấy từ Sales, không lấy từ tblProduct."),
    ("Total COGS", "Cơ sở", "Sales", "SUMX(Sales, Sales[Qty] * RELATED(tblProduct[Unit_Cost]))", "Unit_Cost của dòng tblProduct hiện hành (đã giữ Updated_At mới nhất cho BK03)."),
    ("Total Commission", "Cơ sở", "Sales", f"SUMX(Sales, {REV_LINE} * RELATED(tblChannel[Commission_Rate]))",
     "Commission_Rate thang tỷ lệ: DINE và TAKE 0, SHOPEE 0,22, GRAB 0,25. Nhân thẳng, không chia 100."),
    ("Orders", "Cơ sở", "Sales", "DISTINCTCOUNT(Sales[Order_ID])", "Một đơn có nhiều dòng nên không dùng COUNTROWS."),
    ("Total Target", "Cơ sở", "Target_2025", "SUM(Target_2025[Target])", "Grain chi nhánh x tháng; không có chiều sản phẩm, kênh, khách."),
    ("Sales Rows", "Cơ sở", "Sales", "COUNTROWS(Sales)", "Chỉ để đối soát số dòng, không phải KPI."),
]
for i, (n, tg, tb, d, note) in enumerate(base_dax + [(n, t, tb, d, desc) for n, tb, d, _, t, desc in NEW]):
    r = 5 + i
    GD += [(f"A{r}", n), (f"B{r}", tg), (f"C{r}", tb), (f"D{r}", d), (f"E{r}", note)]
GD_N = 5 + len(base_dax) + len(NEW)
r0 = GD_N + 1
GD += [(f"A{r0}", "NHỮNG ĐIỀU CẦN BIẾT"),
       (f"A{r0 + 1}", "Thang của Commission_Rate"),
       (f"B{r0 + 1}", "Đã kiểm trên dữ liệu thật (tblChannel): 0, 0, 0,25, 0,22, tức thang TỶ LỆ. Discount_Pct ở Sales thì thang PHẦN TRĂM (giá trị 0, 10, 20), phải chia 100."),
       (f"A{r0 + 2}", "Revenue vs Target % có chốt"),
       (f"B{r0 + 2}", "Định nghĩa trong brief là Total Revenue chia Total Target. Bản mẫu chia cho Target Guard: cùng kết quả khi chỉ lọc chi nhánh và thời gian, "
                      "nhưng trả BLANK khi lọc kênh, sản phẩm hoặc khách. Lý do: Target_2025 không nối các bảng đó, nên Total Target giữ nguyên toàn bộ trong khi doanh thu co lại, "
                      "và tỷ lệ ra thấp giả. Bản không chốt: DIVIDE([Total Revenue], [Total Target])."),
       (f"A{r0 + 3}", "Like-for-like"),
       (f"B{r0 + 3}", "Điều kiện tblBranch[Open_Date] < DATE(2025, 1, 1) loại đúng HV10 (mở 01/09/2025). Sang năm 2026 phải đổi mốc ngày. Cách viết gọn tương đương: tblBranch[Branch_Code] <> \"HV10\"."),
       (f"A{r0 + 4}", "Cùng kỳ năm trước"),
       (f"B{r0 + 4}", "SAMEPERIODLASTYEAR(Calendar[Date]) chạy đúng khi Calendar liền ngày và cột Date kiểu ngày; kết quả đã đối chiếu với CSV trong sheet Kiem_tra_Mau."),
       (f"A{r0 + 5}", "Mark as Date Table"),
       (f"B{r0 + 5}", "CHƯA đánh dấu. Mô hình nhúng của Excel chạy ở mức tương thích 1103, không nhận lệnh TMSL hoặc XMLA, và mô hình đối tượng Excel không có thuộc tính này. "
                      "Việc tay: Data → Manage Data Model → chọn bảng Calendar → Design → Mark as Date Table → cột Date. Các measure YoY ở trên vẫn ra đúng khi chưa đánh dấu."),
       (f"A{r0 + 6}", "Hide from Client Tools"),
       (f"B{r0 + 6}", "Cũng không có API. Việc tay: Manage Data Model → Data View, chuột phải tiêu đề cột khóa → Hide from Client Tools."),
       (f"A{r0 + 7}", "Phép thử C4"),
       (f"B{r0 + 7}", "Sheet KPI_Cards, khối 'Phép thử C4' (ô B37 đến B42): AOV danh mục Cà phê tháng 1/2025 tính tay bằng doanh thu chia số đơn rồi so với measure AOV.")]
ghi_chu = Cells("Ghi_chu_DAX", GD, widths={"A": 26, "B": 14, "C": 14, "D": 80, "E": 70}, bold=["A4:E4", f"A{r0}", f"A{r0 + 1}:A{r0 + 7}"],
                fill={"A4:E4": "203864"}, font_color={"A4:E4": "FFFFFF"}, wrap=[f"A5:E{GD_N}", "A2"], title="x")

# ---------------------------------------------------------------- Insight
cb, ch = R["cb"], R["chan"]
INS = [("A1", "INSIGHT: BỐN CÂU CHUYỆN THEO SITUATION · COMPLICATION · RESOLUTION (bản mẫu giảng viên)"),
       ("A2", "Câu chuyện 1 và 3 là bản mẫu làm trên lớp (Slide 25); câu 2 và 4 mở sau khi học viên nộp bài (Slide 26). Cột A xếp theo tác động kinh doanh ước lượng. "
              "Mọi con số đối chiếu được ở sheet Kiem_tra_Mau hoặc bằng thao tác ghi ở cột H."),
       ("A4", "Hạng tác động"), ("B4", "Câu chuyện"), ("C4", "Situation (con số có mốc so sánh)"), ("D4", "Complication (nguyên nhân đã kiểm chứng)"),
       ("E4", "Resolution (đề xuất, gửi ai)"), ("F4", "Tác động ước lượng"), ("G4", "Thao tác kiểm chứng trên Dashboard"), ("H4", "Giới hạn của dữ liệu"), ("I4", "Dùng ở")]
st1 = ("1", "#1 Kênh giao hàng tăng nhanh, hoa hồng kéo biên xuống",
       f"Tỷ trọng doanh thu kênh giao hàng (GrabFood, ShopeeFood) tăng từ {pc(R['deliv_share'][1])} (tháng 1/2025) lên {pc(R['deliv_share'][11])} (tháng 11/2025).",
       f"GM % trước hoa hồng tăng từ {pc(R['mon'][1]['gm'])} lên {pc(R['mon'][11]['gm'])}, nhưng Net GM % giảm từ {pc(R['mon'][1]['net'])} xuống {pc(R['mon'][11]['net'])}, "
       f"vì hoa hồng 22% đến 25% chỉ đánh vào kênh giao hàng. Tháng 1, GrabFood có GM % {pc(ch[('GRAB', 1)]['gm'])} nhưng Net GM % chỉ {pc(ch[('GRAB', 1)]['net'])}. "
       f"AOV tháng 11: GRAB {vn(ch[('GRAB', 11)]['aov'])}, SHOPEE {vn(ch[('SHOPEE', 11)]['aov'])}, DINE {vn(ch[('DINE', 11)]['aov'])}, TAKE {vn(ch[('TAKE', 11)]['aov'])}.",
       "Gửi Giám đốc Vận hành và Ban điều hành: đàm phán hoa hồng, giá menu riêng cho app, giới hạn voucher; theo dõi biên sau hoa hồng chứ không chỉ doanh thu.",
       f"Nếu biên sau hoa hồng giữ như tháng 1, doanh thu tháng 11 đã cho thêm khoảng {vn(R['net_drop_vnd'] / 1e6, 1)} triệu VNĐ lợi nhuận gộp. "
       f"Hoa hồng đã trả kênh giao hàng từ tháng 1 đến tháng 11: {vn(R['com_deliv_ytd'] / 1e6, 1)} triệu VNĐ.",
       "Dashboard: Slicer Kênh chọn lần lượt ShopeeFood, GrabFood rồi Tại quán, nhìn line GM % và Net GM %, cột biên theo kênh và thẻ Net GM %. Slicer Tháng chọn 1 rồi 11.",
       "Chỉ có dữ liệu hoa hồng theo tỷ lệ cố định, chưa có phí quảng cáo hay voucher của nền tảng. Tương quan giữa tỷ trọng giao hàng và biên chưa chứng minh nhân quả theo từng đơn.",
       "Slide 25")
st2 = ("2", "#2 Bão miền Trung 07 đến 20/10/2025",
       f"Tháng 10, HV04 đạt {pc(R['att_br']('HV04', 10))}, HV05 {pc(R['att_br']('HV05', 10))}, HV06 {pc(R['att_br']('HV06', 10))} target; "
       f"các chi nhánh còn lại (trừ HV10) {pc(R['others_t10'])}. Tháng 11 hồi phục: {pc(R['att_br']('HV04', 11))}, {pc(R['att_br']('HV05', 11))}, {pc(R['att_br']('HV06', 11))}.",
       "Ba chi nhánh cùng miền Trung cùng tụt trong đúng đợt bão (đóng cửa 07 đến 09/10, hạn chế đến 20/10) rồi cùng hồi phục, trong khi miền khác vượt target: "
       "nguyên nhân là sự kiện thời tiết, không phải chất lượng vận hành từng chi nhánh.",
       "Gửi Ban điều hành và phòng Kế hoạch: không kết luận chi nhánh kém; ghi nhận sự kiện, cân nhắc điều chỉnh target tháng 10, lập kế hoạch dự phòng mùa bão.",
       f"Doanh thu ba chi nhánh thấp hơn target {vn((R['storm_target'] - R['storm_rev']) / 1e6, 1)} triệu VNĐ trong tháng 10 (một lần).",
       "Dashboard: Slicer Tháng chọn 10, đọc cột RAG theo chi nhánh; Slicer Chi nhánh chọn HV04, HV05, HV06 rồi chọn tháng 11. Pivot Chi nhánh x Ngày để thấy ngày đóng cửa.",
       "Dữ liệu không ghi sự kiện bão; nguyên nhân suy ra từ thời điểm và vùng địa lý, cần phòng Vận hành xác nhận.",
       "Slide 26")
st3 = ("3", "#3 HV10 khai trương, tăng trưởng chuỗi bị thổi phồng",
       f"YoY toàn chuỗi tháng 11/2025 là {pc(R['yoy'][11])}, nhưng bỏ HV10 chỉ còn {pc(R['lfl'][11])} (like-for-like).",
       f"HV10 Cần Thơ khai trương 01/09/2025 nên không có cùng kỳ năm 2024. YoY toàn chuỗi so với like-for-like: tháng 9 {pc(R['yoy'][9])} và {pc(R['lfl'][9])}; "
       f"tháng 10 {pc(R['yoy'][10])} và {pc(R['lfl'][10])}; tháng 11 {pc(R['yoy'][11])} và {pc(R['lfl'][11])}. "
       f"HV10 đạt target tháng 9 {pc(R['att_br']('HV10', 9))}, tháng 10 {pc(R['att_br']('HV10', 10))}, tháng 11 {pc(R['att_br']('HV10', 11))}.",
       "Gửi Ban điều hành: báo cáo hai số (toàn chuỗi và like-for-like); theo dõi HV10 theo đường tăng dần, không so với chi nhánh trưởng thành.",
       f"Chênh {vn((R['yoy'][11] - R['lfl'][11]) * 100, 1)} điểm phần trăm ở tháng 11, tương đương {vn(R['hv10_t11_rev'] / 1e6, 1)} triệu VNĐ doanh thu HV10; "
       "ảnh hưởng đến cách đọc tăng trưởng, không quy ra tiền.",
       "Dashboard: cột YoY và like-for-like (tháng 9 đến 11); Slicer Chi nhánh chọn tất cả trừ HV10 thì cột YoY bằng like-for-like. Slicer Chi nhánh chọn riêng HV10 xem RAG theo tháng.",
       "Chỉ có hai tháng đầu của HV10 nên chưa thấy được mức ổn định; cùng kỳ 2024 của chuỗi gồm một số tháng có Tết lệch mùa.",
       "Slide 25")
st4 = ("4", "#4 Cold Brew ra mắt 01/06/2025, ăn một phần vào Cà phê sữa đá",
       f"Tỷ trọng Cold Brew trong doanh thu nhóm Cà phê tăng từ {pc(cb['cb6'])} (tháng 6) lên {pc(cb['cb11'])} (tháng 11); GM % nhóm Cà phê từ {pc(cb['gm6'])} lên {pc(cb['gm11'])}.",
       f"Cà phê sữa đá (CF02) giảm từ {pc(cb['cf02_5'])} (tháng 5, trước Cold Brew) xuống {pc(cb['cf02_11'])} (tháng 11) trong nhóm Cà phê. "
       f"Cold Brew có biên gộp {pc(cb['gm_cb11'])}, cao hơn Cà phê sữa đá {pc(cb['gm_cf02_11'])} (tháng 11): khách chuyển sang món biên cao hơn.",
       "Gửi Giám đốc Vận hành: đẩy Cold Brew (biên cao); cân nhắc việc ăn doanh thu của Cà phê sữa đá khi định giá và khuyến mãi.",
       f"Doanh thu Cold Brew tháng 11: {vn(cb['rev11'] / 1e6, 1)} triệu VNĐ. Chênh biên so với Cà phê sữa đá: {vn((cb['gm_cb11'] - cb['gm_cf02_11']) * 100, 1)} điểm phần trăm.",
       "Pivot Sản phẩm x Tháng với % of Column Total trong nhóm Cà phê (Slicer Tháng chọn 5, 6, 11); measure GM % lọc theo Category.",
       "Giảm tỷ trọng CF02 có thể do cả thời tiết hoặc thay đổi menu; dữ liệu chưa tách được khách đổi món với khách mới.",
       "Slide 26")
for i, st in enumerate((st1, st2, st4, st3)):  # xếp theo tác động: 1, 2, 4, 3
    r = 5 + i
    rank = {"1": 1, "2": 2, "4": 3, "3": 4}[st[0]]
    INS += [(f"A{r}", rank)] + [(f"{c}{r}", v) for c, v in zip("BCDEFGHI", st[1:])]
insight = Cells("Insight", INS, widths={"A": 10, "B": 30, "C": 46, "D": 62, "E": 46, "F": 40, "G": 46, "H": 40, "I": 10},
                bold=["A4:I4"], fill={"A4:I4": "203864"}, font_color={"A4:I4": "FFFFFF"}, wrap=["A5:I8", "A2"], title="x")

# ---------------------------------------------------------------- Doi_soat (giữ dòng 1 đến 6 của file khởi đầu, bổ sung)
ST, SD = R["st"], R["st_dec"]
total_after = R["rows"] + R["dec_rows"]
rev_after = R["rev"] + R["dec_rev"]
DS = [("A1", "ĐỐI SOÁT TRƯỚC VÀ SAU KHI REFRESH (bản mẫu giảng viên)"),
      ("A2", "Cột C đọc thẳng từ Data Model. Cột D: số trước khi thả Sales_2025-12.csv vào thư mục Sales; cột E: số sau Refresh All. "
             "Cột C của file này vẫn là số trước Refresh vì chưa thả file tháng 12."),
      ("D4", "TRƯỚC Refresh"), ("E4", "SAU Refresh"),
      ("D5", float(R["rows"])), ("E5", float(total_after)), ("D6", float(R["rev"])), ("E6", float(rev_after)),
      ("F4", "Chênh (sau - trước)"), ("F5", "=E5-D5"), ("F6", "=E6-D6"),
      ("A8", "Dòng bị loại và lý do (C2 Level 4):"), ("B8", "Số dòng"), ("C8", "Lý do và cách xử lý"),
      ("A9", "Dòng trùng tuyệt đối"), ("B9", float(ST["dup"])),
      ("C9", f"Mỗi file 2025 có 1 dòng trùng (11 file, {ST['dup']} dòng). Query Sales bước Remove Duplicates đặt SAU Trim và UPPERCASE nên nhận ra trùng khi mã còn dính dấu cách hoặc viết thường."),
      ("A10", "Branch_Code dính dấu cách"), ("B10", float(ST["pad"])), ("C10", "18 dòng mỗi file 2025: Trim, không loại dòng. Thiếu bước này thì có 20 mã cho 10 chi nhánh."),
      ("A11", "SKU viết thường"), ("B11", float(ST["low"])), ("C11", "5 dòng mỗi file 2025: UPPERCASE, không loại dòng. Thiếu bước này thì dòng không nối được tblProduct."),
      ("A12", "Tháng 12/2025 (file mới)"), ("B12", float(SD["dup"])),
      ("C12", f"Cùng ba lỗi: {SD['dup']} dòng trùng, {SD['pad']} mã dính dấu cách, {SD['low']} SKU viết thường; query đã xử lý nên không cần sửa tay. "
              f"Tháng 12 thêm {vn(R['dec_rows'])} dòng và {vn(R['dec_rev'])} VNĐ."),
      ("A14", "Số mong đợi sau Refresh khớp Dap_an_Capstone_HatViet.xlsx, sheet Doi_soat: 116.127 dòng, 6.071.589.500 VNĐ. Ai ra 116.138 là 11 dòng trùng chưa bị loại.")]
doisoat = Cells("Doi_soat", DS, numfmt={"B5:B6": "#,##0", "D5:F6": "#,##0", "B9:B12": "#,##0"}, bold=["D4:F4", "A8:C8", "A9:A12"], wrap=["C9:C12", "A2", "A14"], fill={"F4": "203864"}, font_color={"F4": "FFFFFF"},
                widths={"A": 40, "B": 22, "C": 70, "D": 26, "E": 26, "F": 22})

# ---------------------------------------------------------------- Kiem_tra_Mau
KT = []  # (nhãn, công thức, đáp án, sai số, định dạng, nguồn)
def add(label, formula, expected, tol, nf, src):
    KT.append((label, formula, float(expected), tol, nf, src))
mmm = R["mon"]
for m in (1, 2, 3):
    add(f"Doanh thu tháng {m}/2025", cv("Total Revenue", *mth(m)), mmm[m]["rev"], 0.5, "#,##0", "Số khóa" if m == 1 else "CSV")
add("Số đơn tháng 1/2025", cv("Orders", *mth(1)), mmm[1]["orders"], 0, "#,##0", "Số khóa 2.772")
add("AOV tháng 1/2025", cv("AOV", *mth(1)), mmm[1]["aov"], 0.5, "#,##0", "Số khóa 85.408")
add("GM % tháng 1/2025", cv("GM %", *mth(1)), mmm[1]["gm"], 0.0005, "0.0%", "Số khóa 66,9%")
add("Net GM % tháng 1/2025", cv("Net GM %", *mth(1)), mmm[1]["net"], 0.0005, "0.0%", "Số khóa 64,0%")
for m, tag in ((1, "86,6% ✘"), (2, "105,4% ✔"), (3, "97,9% ▲")):
    add(f"Revenue vs Target % tháng {m}/2025", cv("Revenue vs Target %", *mth(m)), mmm[m]["att"], 0.0005, "0.0%", f"Số khóa {tag}")
add("Guard: Revenue vs Target % khi lọc kênh GRAB phải BLANK", cv("Revenue vs Target %", *mth(1), mem("[tblChannel].[Channel_Code]", "GRAB")), -1, 0, "General",
    "BLANK: Target không có chiều kênh")
add("Revenue YoY % tháng 1/2025", cv("Revenue YoY %", *mth(1)), R["yoy"][1], 0.0005, "0.0%", "CSV (Tết lệch mùa)")
for m in (9, 10, 11):
    add(f"Revenue YoY % tháng {m}/2025", cv("Revenue YoY %", *mth(m)), R["yoy"][m], 0.0005, "0.0%", "Slide 25")
    add(f"Revenue LFL YoY % tháng {m}/2025", cv("Revenue LFL YoY %", *mth(m)), R["lfl"][m], 0.0005, "0.0%", "Slide 25")
for m in (1, 11):
    add(f"GM % tháng {m}/2025", cv("GM %", *mth(m)), mmm[m]["gm"], 0.0005, "0.0%", "Slide 25")
    add(f"Net GM % tháng {m}/2025", cv("Net GM %", *mth(m)), mmm[m]["net"], 0.0005, "0.0%", "Slide 25")
for c in ("GRAB", "SHOPEE", "DINE", "TAKE"):
    add(f"AOV tháng 11/2025, kênh {c}", cv("AOV", *mth(11), mem("[tblChannel].[Channel_Code]", c)), ch[(c, 11)]["aov"], 0.5, "#,##0", "Slide 25")
for m in (9, 10, 11):
    add(f"Revenue vs Target % HV10 tháng {m}/2025", cv("Revenue vs Target %", *mth(m), mem("[tblBranch].[Branch_Code]", "HV10")), R["att_br"]("HV10", m), 0.0005, "0.0%", "Slide 25")
for b in ("HV04", "HV05", "HV06"):
    add(f"Revenue vs Target % {b} tháng 10/2025", cv("Revenue vs Target %", *mth(10), mem("[tblBranch].[Branch_Code]", b)), R["att_br"](b, 10), 0.0005, "0.0%", "Slide 26")
add("AOV danh mục Cà phê tháng 1/2025 (phép thử C4)", cv("AOV", *mth(1), mem("[tblProduct].[Category]", "Cà phê")), CF["rev"] / CF["orders"], 0.5, "#,##0", "Slide 23")
add("Total Target của một sản phẩm (CF01) bằng tổng Target: giá trị lặp", cv("Total Target", mem("[tblProduct].[SKU]", "CF01")), R["target_total"], 0.5, "#,##0", "Slide 22")
add("Sales Rows (số dòng sau làm sạch)", cv("Sales Rows"), R["rows"], 0, "#,##0", "Số khóa 110.028")
add("Total Revenue (sau làm sạch)", cv("Total Revenue"), R["rev"], 0.5, "#,##0", "Số khóa 5.733.508.000")
KTR0 = 5
ktl = [("A1", "KIỂM TRA BẢN MẪU GIẢNG VIÊN"),
       ("A2", "Cột C: CUBEVALUE đọc measure trong Data Model (tháng viết thẳng trong công thức, không phụ thuộc Slicer). Cột D: đáp án tính lại từ CSV và Lookups bằng pandas. "
              "Hai dòng cuối kiểm Dashboard đang hiển thị tháng 1/2025."),
       ("A4", "Chỉ tiêu"), ("C4", "Kết quả"), ("D4", "Đáp án"), ("E4", "Khớp?"), ("F4", "Nguồn của số")]
ktf = {}
for i, (label, formula, exp, tol, nf, src) in enumerate(KT):
    r = KTR0 + i
    if exp == -1.0 and "BLANK" in src:
        ktl += [(f"A{r}", label), (f"C{r}", formula), (f"D{r}", "(trống)"), (f"E{r}", f'=IF(OR(C{r}="",ISERROR(C{r})),"✔","✘")'), (f"F{r}", src)]
        continue
    ktl += [(f"A{r}", label), (f"C{r}", formula), (f"D{r}", exp), (f"E{r}", f'=IF(ISNUMBER(C{r}),IF(ABS(C{r}-D{r})<={tol},"✔","✘"),"✘")'), (f"F{r}", src)]
    ktf[f"C{r}:D{r}"] = nf
r = KTR0 + len(KT)
ktl += [(f"A{r}", "Dashboard: thẻ Doanh thu (ô B6) khi Slicer Tháng = 1"), (f"C{r}", "=Dashboard!B6"), (f"D{r}", float(mmm[1]["rev"])),
        (f"E{r}", f'=IF(ISNUMBER(C{r}),IF(ABS(C{r}-D{r})<=0.5,"✔","✘"),"✘")'), (f"F{r}", "Số khóa 236.751.800")]
ktf[f"C{r}:D{r}"] = "#,##0"
ktl += [(f"A{r + 1}", "Dashboard: trạng thái RAG ô B9 khi Slicer Tháng = 1"), (f"C{r + 1}", "=Dashboard!B9"), (f"D{r + 1}", "✘ Không đạt"),
        (f"E{r + 1}", f'=IF(C{r + 1}=D{r + 1},"✔","✘")'), (f"F{r + 1}", "Số khóa 86,6% ✘")]
KT_LAST = r + 1
ktl += [(f"A{KT_LAST + 2}", "Tổng"), (f"E{KT_LAST + 2}", f'=COUNTIF(E{KTR0}:E{KT_LAST},"✔")&"/"&COUNTA(E{KTR0}:E{KT_LAST})&" ✔"')]
kiemtra = Cells("Kiem_tra_Mau", ktl, widths={"A": 66, "B": 2, "C": 18, "D": 18, "E": 10, "F": 36}, numfmt=ktf, bold=["A4:F4", f"A{KT_LAST + 2}:E{KT_LAST + 2}"],
                fill={"A4:F4": "203864"}, font_color={"A4:F4": "FFFFFF"}, wrap=["A2"], title="x")
checks = [f"Kiem_tra_Mau!E{i}" for i in range(KTR0, KT_LAST + 1)] + [f"Kiem_tra_Mau!E{KT_LAST + 2}", "Dashboard!B6", "Dashboard!B9", "Dashboard!B8"]

# ---------------------------------------------------------------- Huong_dan (giảng viên, để cuối)
HD = [("A1", "HƯỚNG DẪN DÙNG BẢN MẪU GIẢNG VIÊN: B7_Mau_GiangVien.xlsx"),
      ("A2", "Bản này xuất phát từ GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx rồi thêm measure dẫn xuất và các sheet bên dưới. Dùng ở phần Sửa bài chung (Slide 20 đến 26) và để chụp ảnh. "
             "Dựng lại bằng 2_Dataset/_generator/build_b7_mau.py (chỉ Windows). Mở file ở sheet Dashboard; sheet Huong_dan để cuối."),
      ("A4", "Slide"), ("B4", "Thao tác"), ("C4", "Kết quả mong đợi"), ("D4", "Sheet · ô")]
guide = [
    ("14", "Phiếu lý lịch query Sales, Diagram View: giảng viên mở file khởi đầu, không dùng file này.", "-", "-"),
    ("15, 21", "Mở sheet Brief, đọc 4 câu hỏi và mục dữ liệu chưa trả lời được.", "4 câu hỏi, mỗi câu có mốc so sánh; Customer_ID trống " + pc(R['blank_cust']) + " số dòng.", "Brief · A8:H13, A15:B19"),
    ("16", "Mở KPI_Cards: đọc thẻ Net GM %, so cột H (measure) với cột I (tính tay).", "Doanh thu 236.751.800 · 2.772 đơn · AOV 85.408 · GM % 66,9% · Net GM % 64,0% · Revenue vs Target % 86,6%; cột K toàn ✔.",
     f"KPI_Cards · A{KC0}:K{KC_LAST}"),
    ("17", "Mở Dashboard (đang ở tháng 1/2025). Bấm Slicer Tháng chọn 2 rồi 3, quay lại 1.", "Thẻ Doanh thu 236.751.800, 86,6% ✘; tháng 2: 105,4% ✔; tháng 3: 97,9% ▲.", "Dashboard · B6, D8, B9"),
    ("17", "Bấm Slicer Kênh chọn GrabFood.", "Thẻ Doanh thu 19.761.300; ô Đạt target trống, ô B9 hiện 'Target không có chiều Kênh'.", "Dashboard · slicer Kênh"),
    ("22", "Mở Pivot_Target: cột Total Target theo Product_Name.", "Mọi sản phẩm cùng 3.167.400.000 (Target không có chiều sản phẩm); bảng bên phải theo chi nhánh thì khác nhau.", "Pivot_Target · A5, F5"),
    ("23", "Phép thử C4: đọc khối 'Phép thử C4' rồi mở Ghi_chu_DAX.", "AOV danh mục Cà phê tháng 1/2025 tính tay và measure khớp (✔); công thức DAX đầy đủ ở Ghi_chu_DAX.",
     "KPI_Cards · B37:B43; Ghi_chu_DAX · D5:D20"),
    ("24", "Review → Unprotect Sheet (không mật khẩu), rồi Protect Sheet lại để chụp hộp thoại.", "Tick Use PivotTable & PivotChart; Slicer đã bỏ Locked nên vẫn bấm được khi sheet khóa.", "Dashboard · Review"),
    ("25", "Chọn Slicer Kênh từng kênh, mở Net GM %. Chọn Slicer Chi nhánh bỏ HV10.", "Net GM % GrabFood tháng 1 là " + pc(ch[('GRAB', 1)]['net']) + "; bỏ HV10 thì cột YoY tháng 11 bằng " + pc(R['lfl'][11]) + " thay vì " + pc(R['yoy'][11]) + ".",
     "Dashboard · slicer; Insight · A5:I8"),
    ("19", "Số trước và sau Refresh: đọc Doi_soat.", "Trước 110.028 dòng, 5.733.508.000 VNĐ; sau 116.127 dòng, 6.071.589.500 VNĐ.", "Doi_soat · D5:E6"),
    ("-", "Kiểm số toàn bản mẫu.", "Kiem_tra_Mau cột E toàn ✔ (tổng ở cuối cột E).", "Kiem_tra_Mau"),
]
for i, (s, a, b, c) in enumerate(guide):
    HD += [(f"A{5 + i}", s), (f"B{5 + i}", a), (f"C{5 + i}", b), (f"D{5 + i}", c)]
HD_LAST = 4 + len(guide)
HD += [(f"A{HD_LAST + 2}", "Việc tay còn lại"),
       (f"A{HD_LAST + 3}", "1"), (f"B{HD_LAST + 3}", "Mark as Date Table cho Calendar (Manage Data Model → Design). Excel không có API; xem Ghi_chu_DAX."),
       (f"A{HD_LAST + 4}", "2"), (f"B{HD_LAST + 4}", "Hide from Client Tools các cột khóa (Manage Data Model → Data View)."),
       (f"A{HD_LAST + 5}", "3"), (f"B{HD_LAST + 5}", "Nếu mở trên máy khác: Power Query → Manage Parameters → DataFolder trỏ thư mục Du_lieu_Capstone của máy đó (chưa Refresh).")]
huong_dan = Cells("Huong_dan", HD, widths={"A": 10, "B": 70, "C": 70, "D": 36}, bold=["A4:D4", f"A{HD_LAST + 2}"], fill={"A4:D4": "203864"},
                  font_color={"A4:D4": "FFFFFF"}, wrap=[f"A5:D{HD_LAST}", "A2", f"B{HD_LAST + 3}:B{HD_LAST + 5}"], title="x")

# ---------------------------------------------------------------- Pivot + Slicer (raw_pre)
PTY = "Com { $pt.CubeFields.Item('[Calendar].[Nam]').Orientation = 3 }\nCom { $pt.PivotFields('[Calendar].[Nam].[Nam]').CurrentPageName = '[Calendar].[Nam].&[2025]' }"


def pivot(var, sheet, anchor, name, rows=(), cols=(), vals=(), fmts=(), page=True, caps=None):
    o = [_sheet_get_or_add(sheet),
         "$pcn = Com { $wb.PivotCaches().Create(2, $wb.Connections.Item('ThisWorkbookDataModel'), 6) }",
         f"${var} = Com {{ $pcn.CreatePivotTable($sh.Range({_ps(anchor)}), {_ps(name)}) }}",
         f"$pt = ${var}"]
    if page:
        o.append(PTY)
    for f in rows:
        o.append(f"Com {{ $pt.CubeFields.Item({_ps(f)}).Orientation = 1 }}")
    for f in cols:
        o.append(f"Com {{ $pt.CubeFields.Item({_ps(f)}).Orientation = 2 }}")
    for v in vals:
        o.append(f"Com {{ $pt.CubeFields.Item({_ps('[Measures].[' + v + ']')}).Orientation = 4 }}")
    for i, nf in enumerate(fmts, start=1):
        o.append(f"try {{ Com {{ $pt.PivotFields({_ps('[Measures].[' + vals[i - 1] + ']')}).NumberFormat = {_ps(nf)} }} }} catch {{ [void]$log.Add('khong dat NumberFormat pivot {name} #{i}') }}")
    if caps:
        for k, v in caps.items():
            o.append(f"try {{ Com {{ $pt.PivotFields({_ps('[Measures].[' + k + ']')}).Caption = {_ps(v)} }} }} catch {{ [void]$log.Add('khong doi caption {k}') }}")
    o.append("try { Com { $pt.RowAxisLayout(1) } } catch { }")
    return "\n".join(o)


def slicer(var, cache_name, pt_var, field, others, sheet, sname, caption, top, left, w, h, ncol, select=None):
    o = [f"${var} = Com {{ $wb.SlicerCaches.Add2(${pt_var}, {_ps(field)}) }}",
         f"Com {{ ${var}.Name = {_ps(cache_name)} }}"]
    for p in others:
        o.append(f"Com {{ [void]${var}.PivotTables.AddPivotTable(${p}) }}")
    o.append(f"$sl = Com {{ ${var}.Slicers.Add($wb.Worksheets.Item({_ps(sheet)}), [Type]::Missing, {_ps(sname)}, {_ps(caption)}, {top}, {left}, {w}, {h}) }}")
    o.append(f"Com {{ $sl.NumberOfColumns = {ncol}; $sl.Style = 'SlicerStyleLight1' }}")
    if select:
        o.append(f"Com {{ ${var}.VisibleSlicerItemsList = [object[]]@({', '.join(_ps(s) for s in select)}) }}")
    return "\n".join(o)


PRE = [_sheet_get_or_add("Dashboard"), _sheet_get_or_add("Data_Dash"), _sheet_get_or_add("Pivot_Nguon"), _sheet_get_or_add("Pivot_Target")]
PRE.append(pivot("ptCombo", "Pivot_Nguon", "A8", "PT_Combo", rows=["[Calendar].[Thang]"], vals=["Total Revenue", "Target Guard"], fmts=["#,##0", "#,##0"], caps={"Total Revenue": "Doanh thu", "Target Guard": "Target"}))
PRE.append(pivot("ptLine", "Pivot_Nguon", "F8", "PT_Line", rows=["[Calendar].[Thang]"], vals=["GM %", "Net GM %"], fmts=["0.0%", "0.0%"]))
PRE.append(pivot("ptKenh", "Pivot_Nguon", "K8", "PT_Kenh", rows=["[tblChannel].[Channel_Name]"], vals=["GM %", "Net GM %"], fmts=["0.0%", "0.0%"]))
PRE.append(pivot("ptPT1", "Pivot_Target", "A5", "PT_Target_SanPham", rows=["[tblProduct].[Product_Name]"], vals=["Total Target", "Total Revenue"], fmts=["#,##0", "#,##0"], page=False))
PRE.append(pivot("ptPT2", "Pivot_Target", "F5", "PT_Target_ChiNhanh", rows=["[tblBranch].[Branch_Name]"], vals=["Total Target", "Total Revenue"], fmts=["#,##0", "#,##0"], page=False))
# Slicer: Tháng chỉ nối PT_Kenh (hai chart xu hướng có trục tháng); Kênh nối cả ba; Chi nhánh nối cả ba
PRE.append(slicer("scT", "Slicer_Thang", "ptKenh", "[Calendar].[Thang]", [], "Dashboard", "Thang", "Tháng", "$wb.Worksheets.Item('Dashboard').Range('R5').Top", "$wb.Worksheets.Item('Dashboard').Range('R5').Left", 225, 175, 3,
                  select=["[Calendar].[Thang].&[1]"]))
PRE.append(slicer("scK", "Slicer_Kenh", "ptKenh", "[tblChannel].[Channel_Name]", ["ptCombo", "ptLine"], "Dashboard", "Kenh", "Kênh bán",
                  "$wb.Worksheets.Item('Dashboard').Range('R17').Top", "$wb.Worksheets.Item('Dashboard').Range('R17').Left", 225, 120, 2))
PRE.append(slicer("scC", "Slicer_ChiNhanh", "ptKenh", "[tblBranch].[Branch_Code]", ["ptCombo", "ptLine"], "Dashboard", "ChiNhanh", "Chi nhánh",
                  "$wb.Worksheets.Item('Dashboard').Range('R26').Top", "$wb.Worksheets.Item('Dashboard').Range('R26').Left", 225, 200, 2))
PRE.append("foreach ($c in $wb.PivotCaches()) { try { $c.RefreshOnFileOpen = $true } catch { [void]$log.Add('khong dat RefreshOnFileOpen cho cache') } }")
PRE.append("[void]$log.Add('slicer caches=' + $wb.SlicerCaches.Count)")
RAW_PRE = "\n".join(PRE)

# ---------------------------------------------------------------- định dạng, chart, protect (raw_post)
P = ["function ComR([scriptblock]$b) { for ($i = 0; $i -lt 8; $i++) { try { return (Com $b) } catch { Start-Sleep -Milliseconds 500 } }; return (Com $b) }"]


def mark(txt):
    pass


def sh(name):
    mark("sheet " + name)
    P.append(f"$sh = Com {{ $wb.Worksheets.Item({_ps(name)}) }}")


def S(addr, merge=False, bold=None, size=None, color=None, fill=None, h=None, v=None, nf=None, wrap=None, italic=None, fname=None, box=None, bottom=None):
    r = f"$sh.Range({_ps(addr)})"
    if fill:
        P.append(f"ComR {{ {r}.Interior.Color = {_bgr(fill)} }}")
    if merge:
        P.append(f"ComR {{ {r}.Merge() }}")
    props = []
    if bold is not None: props.append(f"{r}.Font.Bold = ${str(bold).lower()}")
    if italic is not None: props.append(f"{r}.Font.Italic = ${str(italic).lower()}")
    if size: props.append(f"{r}.Font.Size = {size}")
    if color: props.append(f"{r}.Font.Color = {_bgr(color)}")
    if fname: props.append(f"{r}.Font.Name = {_ps(fname)}")
    if nf: props.append(f"{r}.NumberFormat = {_ps(nf)}")
    if h: props.append(f"{r}.HorizontalAlignment = {h}")
    if v: props.append(f"{r}.VerticalAlignment = {v}")
    if wrap is not None: props.append(f"{r}.WrapText = ${str(wrap).lower()}")
    for p in props:
        P.append(f"ComR {{ {p} }}")
    for ed in ((7, 8, 9, 10) if box else ()):
        P.append(f"ComR {{ {r}.Borders.Item({ed}).LineStyle = 1; {r}.Borders.Item({ed}).Weight = 2; {r}.Borders.Item({ed}).Color = {_bgr(box)} }}")
    if bottom:
        P.append(f"ComR {{ {r}.Borders.Item(9).LineStyle = 1; {r}.Borders.Item(9).Weight = 2; {r}.Borders.Item(9).Color = {_bgr(bottom)} }}")


NAVY, GREY, BG, WHITE = "203864", "585858", "F3F5F9", "FFFFFF"
GREEN, AMBER, RED = "0C7A3D", "B26B00", "C0392B"
CENTER, LEFT, RIGHT = -4108, -4131, -4152

# --- Dashboard: nền, cột, hàng
sh("Dashboard")
P.append("try { Com { $sh.Activate(); $x.ActiveWindow.DisplayGridlines = $false } } catch { }")
S("A1:W60", fill=BG, fname="Segoe UI")
P.append("Com { $sh.Columns('A').ColumnWidth = 2; $sh.Range('B:P').ColumnWidth = 11.5; $sh.Columns('Q').ColumnWidth = 2; $sh.Range('R:T').ColumnWidth = 11 }")
for rr, hh in ((1, 8), (2, 34), (3, 18), (4, 6), (5, 18), (6, 34), (12, 8), (13, 20), (30, 8), (31, 20)):
    P.append(f"Com {{ $sh.Rows({rr}).RowHeight = {hh} }}")
S("B2:P2", merge=True, bold=True, size=20, color=WHITE, fill=NAVY, v=CENTER, h=LEFT)
S("B3:P3", merge=True, size=9, color=GREY, v=CENTER)
for c0 in CARD_COL0:
    a, c = col(c0), col(c0 + 2)
    S(f"{a}5:{c}11", fill=WHITE, box="BFC5D2")
    S(f"{a}5:{c}5", merge=True, bold=True, size=9, color=GREY, h=CENTER, v=CENTER)
    S(f"{a}6:{c}6", merge=True, bold=True, size=22, color=NAVY, h=CENTER, v=CENTER)
    S(f"{a}11:{col(c0 + 1)}11", merge=True, size=9, color=GREY, h=LEFT)
    S(f"{c}11", size=9, color=GREY, h=RIGHT)
for (lab, cur, nf, prev), c0 in zip(CARDS, CARD_COL0):
    S(f"{col(c0)}6", nf=nf)
    S(f"{col(c0 + 2)}11", nf=nf)
# thẻ Doanh thu: các dòng phụ
S("B7:C7", merge=True, size=9, color=GREY, h=LEFT); S("D7", nf="#,##0", size=9, color=GREY, h=RIGHT)
S("B8:C8", merge=True, size=9, color=GREY, h=LEFT); S("D8", nf="0.0%", bold=True, size=11, h=RIGHT)
S("B9:D9", merge=True, bold=True, size=12, h=CENTER, fname="Segoe UI Symbol")
S("B10:C10", merge=True, size=9, color=GREY, h=LEFT); S("D10", nf="+0.0%;-0.0%", size=9, color=GREY, h=RIGHT)
P.append("""Com {
  $rg = $sh.Range('B9'); $rg.FormatConditions.Delete()
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="✔"'); $f.Font.Color = %d; $f.Interior.Color = %d
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="▲"'); $f.Font.Color = %d; $f.Interior.Color = %d
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="✘"'); $f.Font.Color = %d; $f.Interior.Color = %d
  $rg2 = $sh.Range('D8'); $rg2.FormatConditions.Delete()
  $f = $rg2.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="✔"'); $f.Font.Color = %d
  $f = $rg2.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="▲"'); $f.Font.Color = %d
  $f = $rg2.FormatConditions.Add(2, [Type]::Missing, '=LEFT($B$9,1)="✘"'); $f.Font.Color = %d
}""" % (_bgr(GREEN), _bgr("DFF3E6"), _bgr(AMBER), _bgr("FFF1D6"), _bgr(RED), _bgr("FBE0DC"), _bgr(GREEN), _bgr(AMBER), _bgr(RED)))
# mục
for rr, txt in ((13, None), (31, None)):
    S(f"B{rr}:P{rr}", merge=True, bold=True, size=11, color=NAVY, bottom=NAVY, v=CENTER)
S("B29:H29", merge=True, size=9, italic=True, color=GREY, wrap=True, v=-4160)
S("I29:P29", merge=True, size=9, italic=True, color=GREY, wrap=True, v=-4160)
P.append("Com { $sh.Rows(29).RowHeight = 36 }")
# bảng RAG
S("M32:P32", bold=True, size=9, color=WHITE, fill=NAVY, h=CENTER, v=CENTER)
S(f"M33:P{32 + len(BR)}", size=9, fill=WHITE, v=CENTER, box="BFC5D2")
S(f"N33:N{32 + len(BR)}", nf="#,##0", h=RIGHT)
S(f"O33:O{32 + len(BR)}", nf="0.0%", h=RIGHT)
S(f"P33:P{32 + len(BR)}", h=CENTER, bold=True, fname="Segoe UI Symbol")
P.append(f"""Com {{
  $rg = $sh.Range('P33:P{32 + len(BR)}'); $rg.FormatConditions.Delete()
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=P33="✔"'); $f.Font.Color = {_bgr(GREEN)}; $f.Interior.Color = {_bgr("DFF3E6")}
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=P33="▲"'); $f.Font.Color = {_bgr(AMBER)}; $f.Interior.Color = {_bgr("FFF1D6")}
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=P33="✘"'); $f.Font.Color = {_bgr(RED)}; $f.Interior.Color = {_bgr("FBE0DC")}
}}""")
S("M44:P46", merge=True, size=8, italic=True, color=GREY, wrap=True, v=-4160)
S("B48:P48", merge=True, size=9, color=GREY, wrap=True, v=-4160)
S("B49:P49", merge=True, size=9, color=GREY, wrap=True, v=-4160)
P.append("Com { $sh.Rows(48).RowHeight = 40; $sh.Rows(49).RowHeight = 18 }")

# --- biểu đồ
mark("charts begin")
P.append("""function AddCh($ws, $tl, $br, $type, $nm) {
  $rg = $ws.Range($tl + ':' + $br)
  $s = $ws.Shapes.AddChart2(-1, $type, $rg.Left, $rg.Top, $rg.Width, $rg.Height)
  $s.Name = $nm
  return $s
}
function Titl($ch, $txt, $link) {
  $ch.HasTitle = $true
  if ($link) { try { $ch.ChartTitle.Formula = $link } catch { $ch.ChartTitle.Text = $txt } } else { $ch.ChartTitle.Text = $txt }
  $ch.ChartTitle.Font.Size = 11; $ch.ChartTitle.Font.Bold = $true; $ch.ChartTitle.Font.Color = %d
}""" % _bgr(NAVY))
P.append("$pn = Com { $wb.Worksheets.Item('Pivot_Nguon') }")
P.append("$dd = Com { $wb.Worksheets.Item('Data_Dash') }")
# combo
mark("combo")
P.append(f"""$shp = Com {{ AddCh $sh 'B14' 'F28' 51 'chtCombo' }}
$ch = $shp.Chart
Com {{ $ch.SetSourceData($ptCombo.TableRange1) }}
Com {{ $ch.SeriesCollection(2).ChartType = 65 }}
Com {{ $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = {_bgr('2F5597')} }}
Com {{ $ch.SeriesCollection(2).Format.Line.ForeColor.RGB = {_bgr(RED)}; $ch.SeriesCollection(2).Format.Line.DashStyle = 4; $ch.SeriesCollection(2).Format.Line.Weight = 2 }}
Com {{ Titl $ch 'Cả năm bám sát target; chỉ tháng 1 dưới 90%' $null }}
Com {{ $ch.HasLegend = $true; $ch.Legend.Position = -4107; $ch.ShowAllFieldButtons = $false }}
Com {{ $ch.Axes(2).TickLabels.NumberFormat = '#,##0,,"tr"' }}
Com {{ $shp.AlternativeText = 'Biểu đồ cột và đường: doanh thu thực tế (cột) so với target (đường nét đứt) theo tháng 2025. Tháng 1 dưới 90% target, các tháng còn lại từ 97% đến 108%.' }}""")
# line GM
mark("line")
P.append(f"""$shp = Com {{ AddCh $sh 'G14' 'K28' 65 'chtGM' }}
$ch = $shp.Chart
Com {{ $ch.SetSourceData($ptLine.TableRange1) }}
Com {{ $ch.SeriesCollection(1).Format.Line.ForeColor.RGB = {_bgr('2F5597')}; $ch.SeriesCollection(2).Format.Line.ForeColor.RGB = {_bgr(RED)} }}
Com {{ Titl $ch 'Biên sau hoa hồng ngày càng thấp hơn biên gộp' $null }}
Com {{ $ch.HasLegend = $true; $ch.Legend.Position = -4107; $ch.ShowAllFieldButtons = $false }}
Com {{ $ch.Axes(2).TickLabels.NumberFormat = '0%'; $ch.Axes(2).MinimumScale = 0.55; $ch.Axes(2).MaximumScale = 0.75 }}
Com {{ $shp.AlternativeText = 'Biểu đồ đường: GM % trước hoa hồng và Net GM % sau hoa hồng theo tháng 2025. Khoảng cách giữa hai đường rộng dần từ tháng 1 đến tháng 11.' }}""")
# YoY / LFL
mark("yoy")
P.append(f"""$shp = Com {{ AddCh $sh 'L14' 'P28' 51 'chtYoY' }}
$ch = $shp.Chart
Com {{ $ch.SetSourceData($dd.Range('A37:C40'), 2) }}
Com {{ $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = {_bgr('2F5597')}; $ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = {_bgr('7F8FA9')} }}
Com {{ Titl $ch 'Tăng trưởng cùng kỳ: toàn chuỗi và like-for-like' '=Data_Dash!$B$45' }}
Com {{ $ch.HasLegend = $true; $ch.Legend.Position = -4107 }}
Com {{ $ch.SeriesCollection(1).HasDataLabels = $true; $ch.SeriesCollection(2).HasDataLabels = $true }}
Com {{ $ch.SeriesCollection(1).DataLabels().NumberFormat = '0.0%'; $ch.SeriesCollection(2).DataLabels().NumberFormat = '0.0%' }}
Com {{ $ch.Axes(2).TickLabels.NumberFormat = '0%' }}
Com {{ $shp.AlternativeText = 'Biểu đồ cột: tăng trưởng doanh thu so với cùng kỳ năm 2024 của toàn chuỗi và của nhóm like-for-like (bỏ HV10), tháng 9 đến tháng 11/2025.' }}""")
# RAG theo chi nhánh
mark("rag")
P.append(f"""$shp = Com {{ AddCh $sh 'B32' 'G46' 51 'chtRAG' }}
$ch = $shp.Chart
Com {{ $ch.SetSourceData($dd.Range('A24:F{BR_ROWN}'), 2) }}
Com {{ $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = {_bgr('2E9E5B')}; $ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = {_bgr('E0A100')}; $ch.SeriesCollection(3).Format.Fill.ForeColor.RGB = {_bgr('D0453A')} }}
Com {{ $ch.SeriesCollection(4).ChartType = 4; $ch.SeriesCollection(5).ChartType = 4 }}
Com {{ $ch.SeriesCollection(4).Format.Line.ForeColor.RGB = {_bgr('7F7F7F')}; $ch.SeriesCollection(4).Format.Line.DashStyle = 4; $ch.SeriesCollection(4).Format.Line.Weight = 1 }}
Com {{ $ch.SeriesCollection(5).Format.Line.ForeColor.RGB = {_bgr('7F7F7F')}; $ch.SeriesCollection(5).Format.Line.DashStyle = 3; $ch.SeriesCollection(5).Format.Line.Weight = 1 }}
Com {{ $ch.ChartGroups(1).Overlap = 100; $ch.ChartGroups(1).GapWidth = 50 }}
Com {{ for ($i = 1; $i -le 3; $i++) {{ $ch.SeriesCollection($i).HasDataLabels = $true; $ch.SeriesCollection($i).DataLabels().NumberFormat = '0%' }} }}
Com {{ Titl $ch 'Revenue vs Target % theo chi nhánh' '=Data_Dash!$B$44' }}
Com {{ $ch.HasLegend = $true; $ch.Legend.Position = -4107 }}
Com {{ $ch.Legend.LegendEntries(5).Delete(); $ch.Legend.LegendEntries(4).Delete() }}
Com {{ $ch.Axes(2).TickLabels.NumberFormat = '0%'; $ch.Axes(2).MinimumScale = 0 }}
Com {{ $shp.AlternativeText = 'Biểu đồ cột: Revenue vs Target % của từng chi nhánh trong tháng đang chọn; xanh là đạt từ 100%, vàng từ 90% đến dưới 100%, đỏ dưới 90%.' }}""")
# biên theo kênh
mark("kenh")
P.append(f"""$shp = Com {{ AddCh $sh 'H32' 'L46' 51 'chtKenh' }}
$ch = $shp.Chart
Com {{ $ch.SetSourceData($ptKenh.TableRange1) }}
Com {{ $ch.SeriesCollection(1).Format.Fill.ForeColor.RGB = {_bgr('2F5597')}; $ch.SeriesCollection(2).Format.Fill.ForeColor.RGB = {_bgr(RED)} }}
Com {{ Titl $ch 'Hoa hồng kéo biên kênh giao hàng thấp hơn rõ rệt kênh tự bán' $null }}
Com {{ $ch.HasLegend = $true; $ch.Legend.Position = -4107; $ch.ShowAllFieldButtons = $false }}
Com {{ $ch.SeriesCollection(1).HasDataLabels = $true; $ch.SeriesCollection(2).HasDataLabels = $true; $ch.SeriesCollection(1).DataLabels().NumberFormat = '0%'; $ch.SeriesCollection(2).DataLabels().NumberFormat = '0%' }}
Com {{ $ch.Axes(2).TickLabels.NumberFormat = '0%'; $ch.Axes(2).MinimumScale = 0 }}
Com {{ $shp.AlternativeText = 'Biểu đồ cột: GM % và Net GM % theo kênh bán trong tháng đang chọn. Kênh GrabFood và ShopeeFood có Net GM % thấp hơn GM % vì hoa hồng 22% đến 25%.' }}""")

mark("text sheets")
# --- các sheet văn bản: định dạng dòng
def fit(name, extra=None):
    sh(name)
    P.append("Com { $sh.Cells.Font.Name = 'Segoe UI'; $sh.Cells.Font.Size = 10 }")
    if extra:
        P.extend(extra)
    P.append("Com { $sh.Rows.AutoFit() | Out-Null }")


for n in ("Brief", "KPI_Cards", "Insight", "Ghi_chu_DAX", "Doi_soat", "Huong_dan", "Kiem_tra_Mau"):
    fit(n)
    P.append("Com { $sh.Range('A1').Font.Size = 14; $sh.Range('A1').Font.Bold = $true }")
for n, rng in (("Brief", "A2:H2"), ("KPI_Cards", "A2:K2"), ("Insight", "A2:I2"), ("Ghi_chu_DAX", "A2:E2"), ("Doi_soat", "A2:F2"), ("Huong_dan", "A2:D2"), ("Kiem_tra_Mau", "A2:F2")):
    sh(n)
    S(rng, merge=True, wrap=True, v=-4160, italic=True, color=GREY)
    P.append("Com { $sh.Rows(2).RowHeight = 48 }")
sh("Pivot_Target")
P.append(f"""Com {{ $sh.Range('A1').Value2 = 'Slide 22: Target_2025 không có chiều sản phẩm'; $sh.Range('A1').Font.Bold = $true; $sh.Range('A1').Font.Size = 14; $sh.Range('A1').Font.Color = {_bgr(NAVY)} }}
Com {{ $sh.Range('A2').Value2 = 'Bên trái: Product_Name x Total Target. Mọi sản phẩm cùng 3.167.400.000 vì Target_2025 chỉ nối tblBranch và Calendar, không nối tblProduct; Total Revenue thì khác nhau theo sản phẩm. Bên phải: Branch_Name x Total Target, các chi nhánh khác nhau vì có quan hệ.' }}
Com {{ $sh.Range('A2:K2').Merge(); $sh.Range('A2').WrapText = $true; $sh.Range('A2').VerticalAlignment = -4160; $sh.Range('A2').Font.Italic = $true; $sh.Rows(2).RowHeight = 48 }}
Com {{ $sh.Columns('A').ColumnWidth = 26; $sh.Range('B:C').ColumnWidth = 18; $sh.Columns('D:E').ColumnWidth = 3; $sh.Columns('F').ColumnWidth = 24; $sh.Range('G:H').ColumnWidth = 18 }}""")
# Data_Dash
sh("Data_Dash")
P.append("Com { $sh.Range('A1').Font.Bold = $true }")
# Kiem_tra_Mau: tô màu ✔ ✘
sh("Kiem_tra_Mau")
P.append(f"""Com {{
  $rg = $sh.Range('E{KTR0}:E{KT_LAST + 2}'); $rg.FormatConditions.Delete(); $rg.HorizontalAlignment = -4108
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=LEFT(E{KTR0},1)="✔"'); $f.Font.Color = {_bgr(GREEN)}
  $f = $rg.FormatConditions.Add(2, [Type]::Missing, '=LEFT(E{KTR0},1)="✘"'); $f.Font.Color = {_bgr(RED)}; $f.Font.Bold = $true
}}""")
sh("KPI_Cards")
P.append(f"""Com {{ $rg = $sh.Range('K{KC0}:K{KC_LAST}'); $rg.HorizontalAlignment = -4108 }}
Com {{ $sh.Range('A{KC0}:A{KC_LAST}').Font.Bold = $true }}""")
sh("Insight")
P.append("Com { $sh.Range('A5:A8').HorizontalAlignment = -4108; $sh.Range('A5:B8').Font.Bold = $true }")

mark("finish")
# --- kết thúc: ẩn sheet kỹ thuật, Slicer mở khóa, Protect Dashboard, màu tab
P.append("""$dash = Com { $wb.Worksheets.Item('Dashboard') }
foreach ($c in $wb.SlicerCaches) {
  foreach ($s in $c.Slicers) { try { Com { $s.Shape.Locked = $false } } catch { [void]$log.Add('khong mo khoa slicer ' + $s.Name) } }
}
Com { $dash.Activate(); $dash.Range('A1').Select() }
Com { $dash.Protect([Type]::Missing, $true, $true, $true, $false, $false, $false, $false, $false, $false, $false, $false, $false, $false, $false, $true) }
[void]$log.Add('Dashboard protected=' + $dash.ProtectContents + ' pivots_allowed=' + $dash.Protection.AllowUsingPivotTables)
Com { $wb.Worksheets.Item('Pivot_Nguon').Visible = 0 }
Com { $wb.Worksheets.Item('Data_Dash').Visible = 0 }
""")
RAW_POST = "\n".join(P)

SHEETS_ORDER = ["Dashboard", "Brief", "KPI_Cards", "Pivot_Target", "Insight", "Doi_soat", "Ghi_chu_DAX", "Kiem_tra_Mau", "Kiem_tra_KhoiDau", "Huong_dan"]

if "--print-ps" in sys.argv:
    print(RAW_PRE)
    print(RAW_POST)
    sys.exit(0)

if sys.platform != "win32":
    sys.exit("build_b7_mau.py chỉ chạy trên Windows (Excel qua COM).")

print(f"Dựng {OUT}\n(từ {SRC}) ...")
result, log = dm_run(SRC, OUT, delete_sheets=("Huong_dan",), measures=measures,
                     cells=[dd, dash, brief, kpi_cards, ghi_chu, insight, doisoat, kiemtra, huong_dan],
                     checks=checks, active_sheet="Dashboard", first_sheets=SHEETS_ORDER, raw_pre=RAW_PRE, raw_post=RAW_POST)
for line in log:
    print("  ·", line)
res = result[: len(checks) - 4]
extra = result[len(checks) - 4:]
print("Dashboard (Slicer Tháng = 1):", " | ".join(extra[1:]), "· Tổng Kiem_tra_Mau:", extra[0])
bad = [(KTR0 + i, v) for i, v in enumerate(res) if v != "✔"]
print(f"Kiem_tra_Mau: {len(res) - len(bad)}/{len(res)} ✔")
for r, v in bad:
    print(f"  ✘ dòng {r}: {v!r}")
if bad:
    sys.exit(1)
