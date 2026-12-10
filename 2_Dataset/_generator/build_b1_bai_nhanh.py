"""Dựng bài nhanh Buổi 1: Practice/B1_Bai_Nhanh.xlsx (học viên) và B1_Bai_Nhanh_Answer.xlsx (đáp án, giảng viên).

Bản phác: 3_Design_Reviews/Phac_Bai_Nhanh_B1_B2_2026-12-10.md. File này chứa BN1–BN4 và bài mở rộng; BN5 dùng hai cột
chép nguyên từ file Dirty. BN6–BN8 làm thẳng trên Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx (không nằm trong file này).
Mọi số tự kiểm tính từ dataset; script in meta ra màn hình và ghi build_b1_bai_nhanh_meta.json.
"""
import json
import os

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from guide_table import guide_table

ROOT = os.path.normpath(os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
B1 = f"{ROOT}/1_Sessions/B1_Nen_tang_Excel_Du_lieu"
OUT = f"{B1}/Practice"
MASTER = f"{ROOT}/2_Dataset/MCI_Mart_Master.xlsx"
ANS = f"{B1}/Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx"
DIRTY = f"{B1}/Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx"

F = "Arial"
HDR_FONT = Font(name=F, bold=True, color="FFFFFF")
HDR_FILL = PatternFill("solid", fgColor="203864")
TITLE = Font(name=F, size=14, bold=True, color="203864")
BODY = Font(name=F, size=10)
BOLD = Font(name=F, size=10, bold=True)
INPUT = Font(name=F, size=10, color="0000FF")
NOTE = Font(name=F, size=10, italic=True, color="585858")
CHECK = Font(name=F, size=10, bold=True, color="00B050")
TODO_FILL = PatternFill("solid", fgColor="E2EFDA")
CHECK_FILL = PatternFill("solid", fgColor="FFF2CC")
NUM, PCT, DATE = "#,##0", "0.0%", "dd/mm/yyyy"


def vn(n):
    return f"{n:,.0f}".replace(",", ".")


def widths(ws, ws_widths):
    for i, w in enumerate(ws_widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def header(ws, row, labels, col=1):
    for j, h in enumerate(labels, start=col):
        c = ws.cell(row=row, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
        c.alignment = Alignment(wrap_text=True, vertical="center")


def put(ws, addr, value, font=BODY, fmt=None):
    c = ws[addr]; c.value = value; c.font = font
    if fmt: c.number_format = fmt
    return c


def title(ws, text, sub):
    put(ws, "A1", text, TITLE); put(ws, "A2", sub, NOTE)


def check(ws, addr, label_addr, label, formula):
    if label is not None: put(ws, label_addr, label, BOLD).fill = CHECK_FILL
    c = put(ws, addr, formula, CHECK); c.fill = CHECK_FILL; c.alignment = Alignment(horizontal="center")


def ok(cond):
    return f'=IF({cond},"✔","✘")'


def py(v):
    if isinstance(v, pd.Timestamp): return v.to_pydatetime()
    return v.item() if hasattr(v, "item") else v


# ---------------------------------------------------------------- dữ liệu gốc
sales = pd.read_excel(ANS, "Sales", usecols="A:J")
stores = pd.read_excel(ANS, "Store")
product = pd.read_excel(MASTER, "Product").drop_duplicates("Product_Code", keep="last").set_index("Product_Code")
target = pd.read_excel(MASTER, "Target_2025")
sales["Revenue"] = sales.Quantity * sales.Unit_Price
sales["Thang"] = sales.Order_Date.dt.month
assert len(sales) == 6187 and sales.Revenue.sum() == 941_454_000 and sales.Quantity.sum() == 10_990

meta = {}
blank = []      # (sheet, vùng) ô để trống ở bản học viên; assert là công thức
typed = []      # (sheet, ô) ô học viên tự gõ giá trị (không phải công thức), để trống ở bản học viên
student_fix = {}  # (sheet, ô) -> giá trị bản học viên khác bản đáp án (BN4: bản học viên giữ lỗi)

wb = Workbook(); g = wb.active; g.title = "Huong_dan"

# ---------------------------------------------------------------- BN1 Phím tắt
ws = wb.create_sheet("BN1_PhimTat")
cols = list(sales.columns[:10])
header(ws, 1, cols)
for i, row in enumerate(sales[cols].itertuples(index=False), start=2):
    for j, v in enumerate(row, start=1):
        c = ws.cell(row=i, column=j, value=py(v)); c.font = BODY
        if cols[j - 1] == "Order_Date": c.number_format = DATE
        if cols[j - 1] == "Unit_Price": c.number_format = NUM
widths(ws, [9, 15, 7, 12, 10, 11, 11, 34, 9, 11, 3, 46, 14, 6])
ws.freeze_panes = "A2"
st07 = int((sales.Store_Code == "ST07").sum())
bn1 = [("Dòng cuối có dữ liệu (số dòng, đọc ở Name Box)", 6188),
       ("Count của cột Order_ID (không gồm tiêu đề)", 6187),
       ("Sum của cột Quantity", 10990),
       ("Số dòng của ST07 khi lọc Store_Code", st07)]
header(ws, 1, ["Câu hỏi (dùng phím tắt, đọc Status Bar)", "Bạn ghi", "Tự kiểm"], col=12)
for k, (q, a) in enumerate(bn1, start=2):
    put(ws, f"L{k}", q).alignment = Alignment(wrap_text=True)
    put(ws, f"M{k}", a, INPUT, NUM); typed.append(("BN1_PhimTat", f"M{k}"))
    check(ws, f"N{k}", None, None, ok(f"M{k}={a}"))
meta["bn1_st07_rows"] = st07

# ---------------------------------------------------------------- BN2 Công thức đầu tiên
ws = wb.create_sheet("BN2_CongThuc")
title(ws, "BN2 — CÔNG THỨC ĐẦU TIÊN: DOANH THU SO VỚI TARGET, QUÝ 1/2025",
      "Doanh thu tính từ dữ liệu bán hàng Quý 1/2025; Target lấy từ bảng Target_2025 (cộng 12 cửa hàng). Đơn vị: VNĐ.")
header(ws, 4, ["Tháng", "Doanh thu", "Target", "Chênh lệch", "% đạt", "", "Tự kiểm"])
rev_m = sales.groupby("Thang").Revenue.sum()
tgt_m = {m: int(target[f"2025-{m:02d}"].sum()) for m in (1, 2, 3)}
for k, m in enumerate((1, 2, 3), start=5):
    put(ws, f"A{k}", f"T{m}/2025", BOLD)
    put(ws, f"B{k}", int(rev_m[m]), INPUT, NUM); put(ws, f"C{k}", tgt_m[m], INPUT, NUM)
    put(ws, f"D{k}", f"=B{k}-C{k}", BODY, NUM); put(ws, f"E{k}", f"=B{k}/C{k}", BODY, PCT)
    p = round(rev_m[m] / tgt_m[m], 3)
    check(ws, f"G{k}", f"G{k}", None, ok(f"ROUND(E{k},3)={p}"))
    meta[f"bn2_pct_t{m}"] = p
put(ws, "A8", "Quý 1", BOLD)
put(ws, "B8", "=SUM(B5:B7)", BOLD, NUM); put(ws, "C8", "=SUM(C5:C7)", BOLD, NUM)
put(ws, "D8", "=B8-C8", BOLD, NUM); put(ws, "E8", "=B8/C8", BOLD, PCT)
q1p = round(941_454_000 / sum(tgt_m.values()), 3)
check(ws, "G8", "G8", None, ok(f"ROUND(E8,3)={q1p}"))
blank += [("BN2_CongThuc", "D5:E8")]
widths(ws, [12, 15, 15, 15, 10, 3, 10])
meta.update(bn2_target=tgt_m, bn2_pct_q1=q1p)

# ---------------------------------------------------------------- BN3 Tham chiếu trộn
ws = wb.create_sheet("BN3_ThamChieu")
title(ws, "BN3 — DỰ PHÓNG DOANH THU THEO MIỀN, THÁNG 4–9/2025",
      "Giả định: mỗi miền tăng đều theo tốc độ ở cột B, tính từ doanh thu thực tế tháng 3/2025. Một công thức ở D5, kéo ra cả bảng D5:I7.")
put(ws, "C3", "Số tháng sau T3 →", NOTE)
for j, n in enumerate(range(1, 7), start=4):
    put(ws, f"{get_column_letter(j)}3", n, INPUT)
header(ws, 4, ["Miền", "Tăng/tháng", "T3/2025 (thực tế)", "T4", "T5", "T6", "T7", "T8", "T9"])
growth = {"Bắc": 0.03, "Trung": 0.02, "Nam": 0.04}
t3 = sales[sales.Thang == 3].groupby("Region").Revenue.sum()
total = 0.0
for k, reg in enumerate(("Bắc", "Trung", "Nam"), start=5):
    put(ws, f"A{k}", reg, BOLD)
    put(ws, f"B{k}", growth[reg], INPUT, PCT); put(ws, f"C{k}", int(t3[reg]), INPUT, NUM)
    for j in range(4, 10):
        L = get_column_letter(j)
        put(ws, f"{L}{k}", f"=$C{k}*(1+$B{k})^{L}$3", BODY, NUM)
        total += int(t3[reg]) * (1 + growth[reg]) ** (j - 3)
put(ws, "A8", "Tổng", BOLD)
for j in range(3, 10):
    L = get_column_letter(j); put(ws, f"{L}8", f"=SUM({L}5:{L}7)", BOLD, NUM)
i7 = int(t3["Nam"]) * 1.04 ** 6
check(ws, "C11", "A11", "Tổng D5:I7 đúng?", ok(f"ROUND(SUM(D5:I7),0)={round(total)}"))
check(ws, "C12", "A12", "Ô I7 (Nam, T9) đúng?", ok(f"ROUND(I7,0)={round(i7)}"))
blank += [("BN3_ThamChieu", "D5:I7")]
widths(ws, [12, 11, 17, 13, 13, 13, 13, 13, 13])
meta.update(bn3_t3=t3.astype(int).to_dict(), bn3_total=round(total), bn3_i7=round(i7))

# ---------------------------------------------------------------- BN4 Sửa báo cáo hỏng
ws = wb.create_sheet("BN4_SuaLoi")
title(ws, "BN4 — DỰ TOÁN MỞ CỬA HÀNG MỚI: SỬA BÁO CÁO HỎNG",
      "Doanh thu dự kiến lấy bằng doanh thu bình quân tháng Q1/2025 của ST01; biên lợi nhuận gộp lấy từ Q1/2025. Các chi phí là giả định.")
cost = sales.Product_Code.map(product.Unit_Cost) * sales.Quantity
gm = round(1 - cost.sum() / 941_454_000, 3)
st01 = round(sales[sales.Store_Code == "ST01"].Revenue.sum() / 3)
header(ws, 3, ["Giả định", "Giá trị"])
inputs = [("Diện tích (m²)", 40, NUM), ("Giá thuê (VNĐ/m²/tháng)", 50_000, NUM), ("Số nhân viên", 1, NUM),
          ("Lương bình quân (VNĐ/tháng)", 4_000_000, NUM), ("Điện nước, chi phí khác (VNĐ/tháng)", 1_200_000, NUM),
          ("Doanh thu dự kiến (VNĐ/tháng)", st01, NUM), ("Biên lợi nhuận gộp", gm, PCT), ("Vốn đầu tư ban đầu (VNĐ)", 50_000_000, NUM)]
for k, (lab, v, fmt) in enumerate(inputs, start=4):
    put(ws, f"A{k}", lab); put(ws, f"B{k}", v, INPUT, fmt)
student_fix[("BN4_SuaLoi", "B7")] = "4.000.000đ"             # #VALUE! ở B14
header(ws, 12, ["Kết quả", "Giá trị"])
outputs = [("Chi phí thuê/tháng", "=B4*B5", "=B4*#REF!"),            # #REF!
           ("Lương/tháng", "=B6*B7", "=B6*B7"),                       # #VALUE! do B7 là chữ
           ("Tổng chi phí/tháng", "=SUM(B13,B14,B8)", "=SUM(B13,B14,DienNuoc)"),   # #NAME?: tên chưa đặt (không gõ sai tên hàm, vì Excel sẽ tự thêm @)
           ("Lợi nhuận gộp/tháng", "=B9*B10", "=B9*B10"),
           ("Lợi nhuận ròng/tháng", "=B16-B15", "=B16-B15"),
           ("Số tháng hoàn vốn", "=B11/B17", "=B11/B19")]             # #DIV/0!: mẫu số trỏ ô trống
for k, (lab, f_ok, f_bad) in enumerate(outputs, start=13):
    put(ws, f"A{k}", lab, BOLD); put(ws, f"B{k}", f_ok, BODY, "0.0" if k == 18 else NUM)
    if f_bad != f_ok: student_fix[("BN4_SuaLoi", f"B{k}")] = f_bad
header(ws, 3, ["Tháng", "LN ròng lũy kế"], col=4)
for k, m in enumerate(range(1, 13), start=4):
    put(ws, f"D{k}", m, BODY)
    put(ws, f"E{k}", "=B17" if k == 4 else f"=E{k-1}+$B$17", BODY, NUM)
    if k > 4: student_fix[("BN4_SuaLoi", f"E{k}")] = f"=E{k-1}+B{k+12}"   # quên $: trôi xuống ô trống, sai mà không báo lỗi
net = st01 * gm - (40 * 50_000 + 4_000_000 + 1_200_000)
payback = round(50_000_000 / net, 1)
check(ws, "H4", "G4", "Số ô lỗi còn lại = 0?", ok("SUMPRODUCT(--ISERROR(B13:B18))+SUMPRODUCT(--ISERROR(E4:E15))=0"))
check(ws, "H5", "G5", "Lũy kế tháng 12 = 12 × LN ròng?", '=IFERROR(IF(ROUND(E15,0)=ROUND(12*B17,0),"✔","✘"),"✘")')
check(ws, "H6", "G6", "Số tháng hoàn vốn đúng?", f'=IFERROR(IF(ROUND(B18,1)={payback},"✔","✘"),"✘")')
widths(ws, [34, 14, 3, 7, 6, 3, 30, 6])   # cột E hẹp: số hiện ###### (lỗi thứ 6, chỉ cần nới cột)
meta.update(bn4_gm=gm, bn4_doanhthu=st01, bn4_ln_rong=round(net), bn4_payback=payback)

# ---------------------------------------------------------------- BN5 Hồ sơ chất lượng cột
from openpyxl import load_workbook
dws = load_workbook(DIRTY, read_only=True).active
raw = [(r[3], r[8]) for r in dws.iter_rows(min_row=6, values_only=True)]
while raw and raw[-1] == (None, None): raw.pop()
ws = wb.create_sheet("BN5_HoSoCot")
title(ws, "BN5 — HỒ SƠ CHẤT LƯỢNG HAI CỘT CỦA FILE DIRTY",
      f"Cột A, B chép nguyên Order_Date và Quantity từ dòng 6 trở xuống của file Dirty ({vn(len(raw))} dòng, kể cả dòng tổng và dòng trống).")
header(ws, 4, ["Order_Date", "Quantity"])
n_date_txt = n_qty_txt = n_blank_d = n_blank_q = 0
for k, (d, q) in enumerate(raw, start=5):
    put(ws, f"A{k}", d, BODY, DATE if not isinstance(d, str) else None); put(ws, f"B{k}", q)
    n_date_txt += isinstance(d, str); n_qty_txt += isinstance(q, str)
    n_blank_d += d is None; n_blank_q += q is None
last = 4 + len(raw)
header(ws, 4, ["Chỉ số", "Order_Date", "Quantity", "", "Tự kiểm"], col=4)
prof = [("Số ô (ROWS)", "ROWS({c}5:{c}%d)" % last), ("Ô có dữ liệu (COUNTA)", "COUNTA({c}5:{c}%d)" % last),
        ("Ô là số / ngày (COUNT)", "COUNT({c}5:{c}%d)" % last), ("Ô trống (COUNTBLANK)", "COUNTBLANK({c}5:{c}%d)" % last)]
for k, (lab, f) in enumerate(prof, start=5):
    put(ws, f"D{k}", lab, BOLD)
    put(ws, f"E{k}", "=" + f.format(c="A"), BODY, NUM); put(ws, f"F{k}", "=" + f.format(c="B"), BODY, NUM)
put(ws, "D9", "Ô không phải số (COUNTA − COUNT)", BOLD)
put(ws, "E9", "=E6-E7", BOLD, NUM); put(ws, "F9", "=F6-F7", BOLD, NUM)
check(ws, "H5", "H4", None, ok("AND(E5=E6+E8,F5=F6+F8)"))
put(ws, "I5", "Số ô = có dữ liệu + trống", NOTE)
check(ws, "H9", "H9", None, ok(f"AND(E9={n_date_txt},F9={n_qty_txt})"))
put(ws, "I9", "Đúng số ô ngày và số lượng đang là chữ", NOTE)
blank += [("BN5_HoSoCot", "E5:F9")]
widths(ws, [12, 10, 3, 32, 12, 12, 3, 8, 34])
meta.update(bn5_rows=len(raw), bn5_date_text=n_date_txt, bn5_qty_text=n_qty_txt, bn5_date_blank=n_blank_d, bn5_qty_blank=n_blank_q)

neg = [r for r in load_workbook(DIRTY, read_only=True).active.iter_rows(min_row=6, values_only=True)
       if isinstance(r[8], (int, float)) and r[8] < 0]
assert len(neg) == 2, neg
meta["bn6_qty_truoc_bn8"] = int(10_990 + 2 * sum(r[8] for r in neg))
meta["bn7_rev_truoc_bn8"] = int(941_454_000 + 2 * sum(r[8] * r[9] for r in neg))

# ---------------------------------------------------------------- Mở rộng: Flash Fill
ws = wb.create_sheet("BN_MoRong")
title(ws, "MỞ RỘNG — FLASH FILL (Ctrl + E)", "Gõ mẫu ở dòng đầu, xuống ô dưới nhấn Ctrl + E. Không dùng công thức.")
header(ws, 4, ["Store_Code", "Store_Name", "Tên ngắn", "Mã – Thành phố"])
for k, r in enumerate(stores.itertuples(index=False), start=5):
    put(ws, f"A{k}", r.Store_Code); put(ws, f"B{k}", r.Store_Name)
    put(ws, f"C{k}", r.Store_Name.replace("MCI Mart ", ""), INPUT); put(ws, f"D{k}", f"{r.Store_Code} – {r.City}", INPUT)
    typed += [("BN_MoRong", f"C{k}"), ("BN_MoRong", f"D{k}")]
check(ws, "C18", "A18", "Đủ 12 tên ngắn đúng?", ok("SUMPRODUCT(--(C5:C16=MID(B5:B16,10,99)))=12"))
widths(ws, [11, 26, 18, 24])

# ---------------------------------------------------------------- Huong_dan
guide_table(g, "BÀI NHANH B1 — LÀM NGAY SAU MỖI PHẦN", [
    ("BN1 · Phím tắt (sau slide Phím tắt) · sheet BN1_PhimTat", [
        ("Dòng cuối", "Bấm A1 → Ctrl + ↓. Đọc số dòng ở Name Box, ghi vào M2.", "Dòng 6188.", "N2 hiện ✔."),
        ("Count Order_ID", "Bấm B2 → Ctrl + Shift + ↓. Đọc Count trên Status Bar, ghi vào M3.", "6.187.", "N3 hiện ✔. Ra 6.188 là đã chọn cả ô tiêu đề."),
        ("Sum Quantity", "Bấm I2 → Ctrl + Shift + ↓. Đọc Sum, ghi vào M4. Ctrl + Home để về A1.", "10.990.", "N4 hiện ✔."),
        ("Lọc bằng phím", "Alt, A, T bật Filter → lọc Store_Code = ST07 → đọc số bản ghi ở góc trái Status Bar, ghi vào M5. Alt, A, T lần nữa để tắt.",
         f"{vn(st07)} dòng.", "N5 hiện ✔."),
    ]),
    ("BN2 · Công thức đầu tiên (sau slide Formula Syntax) · sheet BN2_CongThuc", [
        ("Chênh lệch", "D5 gõ =B5-C5, kéo xuống D8.", "T1 dương, T2 và T3 âm.", "D8 = B8 − C8."),
        ("% đạt", "E5 gõ =B5/C5, kéo xuống E8.",
         f"T1 {meta['bn2_pct_t1']*100:.1f}% · T2 {meta['bn2_pct_t2']*100:.1f}% · T3 {meta['bn2_pct_t3']*100:.1f}%".replace(".", ","),
         "Cột G hiện ✔ cả 4 dòng."),
    ]),
    ("BN3 · Tham chiếu trộn (sau slide Reference Types) · sheet BN3_ThamChieu", [
        ("Một công thức cho cả bảng", "D5 gõ =$C5*(1+$B5)^D$3 (dùng F4 để đặt $), kéo sang I5 rồi kéo cả hàng xuống dòng 7.",
         "18 ô đều có số; mỗi miền tăng dần theo tháng.", "C11 và C12 hiện ✔."),
        ("Soi tham chiếu", "Bấm I7, nhấn F2: $C7 và $B7 giữ cột, I$3 giữ dòng.", f"I7 = {vn(meta['bn3_i7'])}.", "Ba vùng màu đúng cột C, cột B, dòng 3."),
    ]),
    ("BN4 · Sửa báo cáo hỏng (sau slide Auditing Tools) · sheet BN4_SuaLoi", [
        ("Tìm lỗi", "Formulas → Error Checking; dùng Trace Precedents và Evaluate Formula ở từng ô lỗi trong B13:B18.",
         "Gặp #REF!, #VALUE!, #NAME?, #DIV/0! và cột E hiện ######.", "Ghi ra giấy từng lỗi và nguyên nhân."),
        ("Sửa", "B13 thành =B4*B5; B7 gõ lại số 4000000; B15 thay tên DienNuoc (chưa được đặt) bằng ô B8; B18 thành =B11/B17; nới rộng cột E.",
         f"Lợi nhuận ròng/tháng {vn(meta['bn4_ln_rong'])}; hoàn vốn {str(payback).replace('.', ',')} tháng.", "H4, H6 hiện ✔."),
        ("Lỗi không báo", "Bấm E6, Trace Precedents: công thức đang cộng ô nào? Sửa E5 thành =E4+$B$17, kéo xuống E15.",
         "E15 = 12 × lợi nhuận ròng.", "H5 hiện ✔."),
    ]),
    ("BN5 · Hồ sơ chất lượng cột (trước slide Tidy data) · sheet BN5_HoSoCot", [
        ("Đếm", f"E5 gõ =ROWS(A5:A{last}); E6 =COUNTA(A5:A{last}); E7 =COUNT(A5:A{last}); E8 =COUNTBLANK(A5:A{last}). Làm tương tự cột F cho cột B.",
         f"Mỗi cột {vn(len(raw))} ô.", "H5 hiện ✔."),
        ("Ô không phải số", "E9 gõ =E6-E7; F9 gõ =F6-F7.",
         f"Order_Date: {meta['bn5_date_text']} ô chữ; Quantity: {meta['bn5_qty_text']} ô chữ.", "H9 hiện ✔."),
    ]),
    ("BN6–BN8 · Làm trên file Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx", [
        ("BN6 Làm phẳng báo cáo", "Xóa tiêu đề, bỏ gộp ô cột Region; xóa dòng trống, rồi xóa 4 dòng tổng bằng nút lọc cột Order_ID → Text Filters → Contains \"Tổng\" → Delete Row; chuyển 15 ô Quantity (Convert to Number) và 20 ô Order_Date (Text to Columns, DMY) thành số và ngày; Ctrl + T, đặt tên tblSales.",
         "Table 6.187 dòng.", f"Chọn B2 → Ctrl + Shift + ↓: Count = 6.187. Sum Quantity = {vn(meta['bn6_qty_truoc_bn8'])} (2 ô âm sửa ở BN8)."),
        ("BN7 Revenue và Pct_Share", "Thêm cột Revenue; thêm sheet Kiem_tra, ô C5 =SUM(tblSales[Revenue]); thêm cột Pct_Share =[@Revenue]/Kiem_tra!$C$5; đặt ô Kiem_tra!C5 vào Watch Window.",
         f"Tổng Revenue {vn(meta['bn7_rev_truoc_bn8'])} (còn 2 ô âm); sau BN8 thành 941.454.000.", "Tổng Pct_Share = 100%."),
        ("BN8 Tìm và chặn lỗi nhập liệu", "Filter tìm Store_Code lạ và Quantity ≤ 0, sửa; rồi đặt Data Validation cho Store_Code và Quantity.",
         "Sửa 3 ô ST3 thành ST03 và 2 ô số lượng âm thành dương.", 'COUNTIF(tblSales[Store_Code],"ST3") = 0 và COUNTIF(tblSales[Quantity],"<=0") = 0.'),
    ]),
    ("Mở rộng (làm xong sớm) · sheet BN_MoRong", [
        ("Flash Fill", "C5 gõ Cầu Giấy, bấm C6 → Ctrl + E. D5 gõ ST01 – Hà Nội, bấm D6 → Ctrl + E.", "Đủ 12 dòng cho mỗi cột.", "C18 hiện ✔."),
    ]),
])


def save(path, student):
    if student:
        for sh, rng in blank:
            for row in wb[sh][rng]:
                for c in row:
                    assert isinstance(c.value, str) and c.value.startswith("="), (sh, c.coordinate, c.value)
                    c.value = None; c.fill = TODO_FILL
        for sh, a in typed:
            wb[sh][a].value = None; wb[sh][a].fill = TODO_FILL
        for (sh, a), v in student_fix.items():
            wb[sh][a].value = v
        g["A2"] = "Các ô nền xanh nhạt đang để trống: bạn tự gõ công thức hoặc số vào đó theo các bước bên dưới. Ô nền vàng là ô tự kiểm."
        wb.move_sheet(g, offset=-wb.sheetnames.index("Huong_dan")); wb.active = 0
    else:
        g["A2"] = "Bản đáp án: công thức và số đã có sẵn. Khi làm mẫu, xóa vùng ô cần viết rồi gõ lại theo cột Yêu cầu."
        wb.move_sheet(g, offset=len(wb.sheetnames) - 1 - wb.sheetnames.index("Huong_dan")); wb.active = 0
    g["A2"].font = NOTE
    for ws in wb.worksheets: ws.sheet_view.tabSelected = ws.title == wb.active.title
    wb.save(path)


save(f"{OUT}/B1_Bai_Nhanh_Answer.xlsx", student=False)
save(f"{OUT}/B1_Bai_Nhanh.xlsx", student=True)
with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "build_b1_bai_nhanh_meta.json"), "w", encoding="utf-8") as fh:
    json.dump(meta, fh, ensure_ascii=False, indent=1, default=str)
print(json.dumps(meta, ensure_ascii=False, indent=1, default=str))
