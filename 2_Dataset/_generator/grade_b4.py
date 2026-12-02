#!/usr/bin/env python3
"""Chấm bài tập về nhà B4 (Power Query). Chỉ ĐỌC file học viên.
Dùng:
  python grade_b4.py <file_nop.xlsx> <B4_BTVN_..._Answer.xlsx>
  python grade_b4.py --folder <thu_muc_Bai_nop> <..._Answer.xlsx>
Mã M đọc từ customXml/item*.xml (DataMashup). File Answer không có Power Query thật:
dùng chữ trong sheet Dap_an_M thay thế (chỉ để thử script).
Không quy điểm ở đây: thang điểm do người chấm chốt (xem Bao_cao_lop_B4.md).
Insight đọc từ ô của sheet Insight; nếu học viên viết trong text box thì script không thấy
(cờ text_box_insight=True khi file có xl/drawings): cần chấm bằng Cowork.
"""
import sys, json, re, zipfile, glob, os, io, base64, struct
import openpyxl

STORE_RE = re.compile(r"^ST\d{2}$")
PROD_RE = re.compile(r"^P\d{3}$")


def m_code(path, wb_formulas):
    """Trả (mã M, nguồn). nguồn: 'DataMashup' | 'Dap_an_M' | None."""
    z = zipfile.ZipFile(path)
    for n in z.namelist():
        if re.match(r"customXml/item\d+\.xml$", n):
            raw = z.read(n)
            t = raw.decode("utf-16") if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else raw.decode("utf-8-sig")
            m = re.search(r"<DataMashup[^>]*>([^<]*)</DataMashup>", t)
            if not m:
                continue
            b = base64.b64decode(m.group(1))
            (n_len,) = struct.unpack("<I", b[4:8])
            inner = zipfile.ZipFile(io.BytesIO(b[8:8 + n_len]))
            return inner.read("Formulas/Section1.m").decode("utf-8-sig"), "DataMashup"
    if "Dap_an_M" in wb_formulas.sheetnames:
        ws = wb_formulas["Dap_an_M"]
        return "\n".join(str(c.value) for c in ws["A"] if c.value is not None), "Dap_an_M"
    return None, None


def query_text(m, name):
    """Phần mã của một query `shared <name> = ...;` (DataMashup). Không có thì trả toàn bộ."""
    mm = re.search(r"shared\s+#?\"?%s\"?\s*=(.*?)(?=\nshared |\n\[ |\Z)" % re.escape(name), m, re.S)
    return mm.group(1) if mm else m


def find_table(wb, need):
    """Sheet có đủ các tiêu đề `need` ở một dòng trong 6 dòng đầu. Trả (ws, dòng tiêu đề, {tên: cột})."""
    best = None
    for ws in wb:
        for r in range(1, min(6, ws.max_row) + 1):
            h = [c.value for c in ws[r]]
            if all(n in h for n in need):
                cand = (ws, r, {n: i for i, n in enumerate(h) if n})
                if best is None or ws.max_row > best[0].max_row:
                    best = cand
                break
    return best


def rows_of(ws, hdr, key_col):
    return [r for r in ws.iter_rows(min_row=hdr + 1, values_only=True) if r[key_col] is not None]


def grade(nop, ans):
    res = {"file": nop, "kiem_tra": {}, "viec": {}, "ghi_chu": []}
    try:
        if os.path.splitext(nop)[1].lower() != ".xlsx":
            raise ValueError("không phải .xlsx")
        nf = openpyxl.load_workbook(nop)
        nv = openpyxl.load_workbook(nop, data_only=True)
        af = openpyxl.load_workbook(ans)
        av = openpyxl.load_workbook(ans, data_only=True)
        if "Kiem_tra" not in av:
            raise ValueError("Answer thiếu Kiem_tra")
    except Exception as e:
        res["loi_mo_file"] = str(e)
        return res

    z = zipfile.ZipFile(nop)
    names = z.namelist()
    res["sheets"] = nf.sheetnames
    res["text_box_insight"] = any(n.startswith("xl/drawings/") for n in names)
    try:
        res["core"] = dict(re.findall(r"<(?:dc|cp):(\w+)>([^<]*)<", z.read("docProps/core.xml").decode("utf-8")))
    except KeyError:
        res["core"] = {}
    res["sheet_dap_an_trong_bai"] = [s for s in nf.sheetnames if s in ("Dap_an_loi", "Insight_mau", "Dap_an_M", "Kiem_tra")]

    # --- đáp án tham chiếu
    a_sales, a_hdr, a_idx = find_table(av, ["Order_ID", "Line_No", "Store_Code"])
    a_key = {}
    for r in rows_of(a_sales, a_hdr, a_idx["Order_ID"]):
        a_key[(r[a_idx["Order_ID"]], r[a_idx["Line_No"]])] = tuple(r[a_idx[c]] for c in
            ("Store_Code", "Order_Date", "Customer_ID", "Product_Code", "Quantity", "Unit_Price", "Revenue"))
    prod_codes = {r[0] for r in av["Product"].iter_rows(min_row=2, values_only=True) if r[0]}
    sys_ws = av["So_lieu_he_thong"]
    he_thong = {r[0]: r[1:4] for r in sys_ws.iter_rows(min_row=5, values_only=True) if r[0] and STORE_RE.match(str(r[0]))}
    loi_text = {av["Dap_an_loi"].cell(r, 1).value: " ".join(str(av["Dap_an_loi"].cell(r, c).value or "") for c in (2, 3))
                for r in range(4, av["Dap_an_loi"].max_row + 1)}
    def num_after(i, pat):
        m = re.search(pat, loi_text.get(i, ""))
        return int(m.group(1)) if m else None
    expect = {  # lấy từ Dap_an_loi của file Answer
        "ma": num_after(3, r"Left Anti ra (\d+) dòng"),
        "tong": num_after(2, r"\((\d+) dòng"),
        "st07": num_after(1, r"thiếu (\d+) dòng"),
        "trung": num_after(4, r"^\s*(\d+) dòng trùng"),
    }
    res["dap_an_so_dong_loi"] = expect

    # --- bảng của học viên
    sf = find_table(nv, ["Order_ID", "Line_No", "Product_Code", "Unit_Price"])
    kq = find_table(nv, ["Store_Code", "Doanh_thu", "Pct_Dat"])
    res["sales_sheet"] = sf[0].title if sf else None
    res["ketqua_sheet"] = kq[0].title if kq else None
    mcode, msrc = m_code(nop, nf)
    res["m_nguon"] = msrc
    M = mcode or ""
    sales_m = query_text(M, "Sales_T4") if msrc == "DataMashup" else M
    res["m_sales_T4_dong"] = len(sales_m.splitlines())

    rows, idx, so_dong = [], {}, 0
    if sf:
        ws, hdr, idx = sf
        rows = rows_of(ws, hdr, idx["Order_ID"])
        so_dong = len(rows)
    res["so_dong_sales"] = so_dong

    def g(r, c):
        return r[idx[c]] if c in idx else None

    # Kiem_tra tính từ bảng
    tong_rev = sum((g(r, "Revenue") or 0) for r in rows if isinstance(g(r, "Revenue"), (int, float)))
    tong_qty = sum((g(r, "Quantity") or 0) for r in rows if isinstance(g(r, "Quantity"), (int, float)))
    n_tc = sum(1 for r in rows if g(r, "Order_ID") == "Tổng cộng")
    n_anti = sum(1 for r in rows if g(r, "Product_Code") not in prod_codes)
    kq_rows, kidx, tcol = [], {}, None
    if kq:
        kws, khdr, kidx = kq
        kq_rows = rows_of(kws, khdr, kidx["Store_Code"])
        tcol = next((h for h in kidx if "target" in str(h).lower() and "store" not in str(h).lower()
                     and "pct" not in str(h).lower()), None)
    sum_target = sum(r[kidx[tcol]] or 0 for r in kq_rows) if tcol else None
    sum_dt = sum(r[kidx["Doanh_thu"]] or 0 for r in kq_rows) if kq else None
    st07 = next((r for r in kq_rows if r[kidx["Store_Code"]] == "ST07"), None)
    pct = [r[kidx["Pct_Dat"]] for r in kq_rows if isinstance(r[kidx["Pct_Dat"]], (int, float))] if kq else []
    computed = [
        so_dong if sf else None,
        tong_rev if sf else None,
        tong_qty if sf else None,
        n_tc if sf else None,
        n_anti if sf else None,
        len(kq_rows) if kq else None,
        sum_target,
        st07[kidx["Doanh_thu"]] if st07 else None,
        st07[kidx["Pct_Dat"]] if st07 else None,
        (sum_dt / sum_target) if sum_target else None,
        sum(1 for p in pct if p < 0.9) if kq else None,
    ]
    kt = av["Kiem_tra"]
    krows = [r for r in range(5, kt.max_row + 1) if kt.cell(r, 1).value]
    for r, val in zip(krows, computed):
        ex = kt.cell(r, 4).value
        ok = isinstance(val, (int, float)) and isinstance(ex, (int, float)) and round(val, 6) == round(ex, 6)
        res["kiem_tra"][kt.cell(r, 1).value] = {"hoc_vien": val, "dap_an": ex, "khop": ok}
    if len(krows) != len(computed):
        res["ghi_chu"].append("Số dòng Kiem_tra khác 11: kiểm lại thứ tự computed trong grade_b4.py")

    # --- so dòng với Answer theo khóa
    diff = {"thieu": 0, "thua": 0, "khac": 0, "vi_du_khac": []}
    if sf:
        seen = {}
        for r in rows:
            k = (g(r, "Order_ID"), g(r, "Line_No"))
            seen[k] = tuple(g(r, c) for c in ("Store_Code", "Order_Date", "Customer_ID", "Product_Code",
                                              "Quantity", "Unit_Price", "Revenue"))
        diff["thieu"] = sum(1 for k in a_key if k not in seen)
        diff["thua"] = sum(1 for k in seen if k not in a_key)
        for k, v in seen.items():
            if k in a_key and a_key[k] != v:
                diff["khac"] += 1
                if len(diff["vi_du_khac"]) < 3:
                    diff["vi_du_khac"].append([k, v, a_key[k]])
        diff["trung_khoa"] = len(rows) - len(seen)
    res["so_voi_answer"] = diff

    # --- Group By so với hệ thống (tính lại từ Sales_T4)
    gb = {}
    for r in rows:
        s = g(r, "Store_Code")
        a = gb.setdefault(s, [0, 0, 0])
        a[0] += 1
        a[1] += g(r, "Quantity") or 0
        a[2] += g(r, "Revenue") or 0
    lech = {s: {"hoc_vien": gb.get(s), "he_thong": list(v)} for s, v in he_thong.items() if gb.get(s) != list(v)}
    res["group_by_lech"] = lech
    res["group_by_khop"] = f"{len(he_thong) - len(lech)}/{len(he_thong)}"

    # --- M: bước
    def has(pat, text=None):
        return bool(re.search(pat, text if text is not None else M))
    m_ok = {
        "Folder.Files": has(r"Folder\.Files"),
        "Hardcode_dữ_liệu": has(r"#table\(|Table\.FromRows|Table\.FromColumns|Table\.FromList"),
        "Text.BeforeDelimiter": has(r"Text\.BeforeDelimiter", sales_m),
        "Locale_vi-VN": has(r'"vi-VN"', sales_m),
        "Lọc_Tổng_cộng": has(r"Tổng cộng", sales_m) or has(r"Order_Date.*<>\s*null", sales_m),
        "Trim": has(r"Text\.Trim", sales_m),
        "Upper": has(r"Text\.Upper", sales_m),
        "Table.Distinct": has(r"Table\.Distinct", sales_m),
        "Revenue_Quantity*Unit_Price": has(r"\[Quantity\]\s*\*\s*\[Unit_Price\]", sales_m),
        "LeftAnti": has(r"JoinKind\.LeftAnti"),
        "Table.Group": has(r"Table\.Group"),
        "Unpivot": has(r"Table\.UnpivotOtherColumns"),
        "NestedJoin_Target": has(r"Table\.NestedJoin\([^)]*Target"),
        "Pct_Dat=Doanh_thu/Target": has(r"Pct_Dat.*\[Doanh_thu\]\s*/\s*\[[^\]]*Target\]"),
        "Table.Combine/Append": has(r"Table\.Combine"),
    }
    res["m_buoc"] = m_ok if mcode else "Không kiểm được, cần GV mở file"
    # vết chữa giá bằng nhân 1000
    res["m_nhan_1000"] = has(r"\*\s*1000\b|\*\s*1\.000\b", sales_m)

    # --- Load / Connection only
    loaded = sorted(t.displayName for ws in nf for t in ws.tables.values())
    qtables = sorted(t.displayName for ws in nf for t in ws.tables.values() if t.tableType == "queryTable")
    conns = []
    if "xl/connections.xml" in names:
        conns = re.findall(r'name="Query - ([^"]+)"', z.read("xl/connections.xml").decode("utf-8"))
    res["load"] = {"bang_load": qtables, "tat_ca_table": loaded, "query_connection": sorted(conns)}
    only_conn = sorted(set(conns) - set(qtables))
    res["load"]["chi_connection"] = only_conn

    # --- Insight sheet
    ins = next((nv[s] for s in nv.sheetnames if s.lower() == "insight"), None)
    bang_loi, ins_text = [], None
    if ins:
        long_txt = ""
        for row in ins.iter_rows():
            for c in row:
                if isinstance(c.value, str) and len(c.value) > len(long_txt) and len(c.value) > 150 and c.column == 1:
                    long_txt = c.value
        ins_text = long_txt or None
        for r in range(1, ins.max_row + 1):
            b = ins.cell(r, 2).value
            if isinstance(b, (int, float)) and ins.cell(r, 1).value:
                bang_loi.append({"dong": r, "loai": ins.cell(r, 1).value, "so_dong": b, "cach_xu_ly": ins.cell(r, 3).value})
    res["insight_bang_loi"] = bang_loi
    res["insight_text"] = ins_text
    got = {}
    for e in bang_loi:
        a = re.sub(r"\s+", " ", str(e["loai"]).lower())
        k = ("ma" if re.search(r"mã|product", a) else "tong" if "tổng cộng" in a or "tong cong" in a
             else "st07" if "st07" in a or "bổ sung" in a else "trung" if "trùng" in a else
             "locale" if re.search(r"locale|ngày|giá|định dạng ngày", a) else None)
        if k and k not in got:
            got[k] = e["so_dong"]
    res["insight_so_dong"] = {k: {"hoc_vien": got.get(k), "dap_an": v, "khop": got.get(k) == v} for k, v in expect.items()}

    # --- Việc 1..7
    V = res["viec"]
    stores = {g(r, "Store_Code") for r in rows}
    has_src = "Source.Name" in idx
    if not sf:
        for i in range(1, 8):
            V[str(i)] = ["Chưa đạt", "Không có bảng Sales_T4 (Order_ID, Line_No, Product_Code, Unit_Price)"]
        res["insight_chua_cham"] = bool(ins_text)
        return res

    # 1
    if mcode:
        ok1 = m_ok["Folder.Files"] and not m_ok["Hardcode_dữ_liệu"] and len(stores) == 12
        V["1"] = ["Đạt" if ok1 else "Một phần", f"Folder.Files={m_ok['Folder.Files']}; hardcode={m_ok['Hardcode_dữ_liệu']}; Store_Code distinct={len(stores)}"]
    else:
        V["1"] = ["Không kiểm được", "Không đọc được mã M, cần GV mở file"]
    # 2
    ok2 = len(stores) == 12 and all(STORE_RE.match(str(s)) for s in stores) and not has_src
    if mcode:
        ok2 = ok2 and m_ok["Text.BeforeDelimiter"]
    V["2"] = ["Đạt" if ok2 else "Một phần" if len(stores) == 12 else "Chưa đạt",
              f"12 mã ST01..ST12: {len(stores) == 12}; còn Source.Name: {has_src}; Text.BeforeDelimiter: {m_ok['Text.BeforeDelimiter']}"]
    # 3
    dates = [g(r, "Order_Date") for r in rows]
    prices = [g(r, "Unit_Price") for r in rows if isinstance(g(r, "Unit_Price"), (int, float))]
    d_ok = all(hasattr(d, "year") and d.year == 2025 and d.month == 4 for d in dates)
    p_ok = bool(prices) and min(prices) >= 10000 and max(prices) <= 650000
    code_ok = all(PROD_RE.match(str(g(r, "Product_Code"))) for r in rows)
    rev_ok = all(g(r, "Revenue") == (g(r, "Quantity") or 0) * (g(r, "Unit_Price") or 0) for r in rows)
    data_ok = d_ok and p_ok and code_ok and rev_ok and n_tc == 0 and diff["thieu"] == 0 and diff["thua"] == 0 and diff["khac"] == 0
    steps_ok = (not mcode) or all(m_ok[k] for k in ("Locale_vi-VN", "Lọc_Tổng_cộng", "Trim", "Upper", "Table.Distinct", "Revenue_Quantity*Unit_Price")) and not res["m_nhan_1000"]
    V["3"] = ["Đạt" if data_ok and steps_ok else "Một phần" if data_ok or steps_ok else "Chưa đạt",
              f"ngày tháng 4/2025={d_ok}; giá 10k-650k={p_ok}; mã P001-P040={code_ok}; Revenue đúng={rev_ok}; Tổng cộng còn={n_tc}; so Answer thiếu/thừa/khác={diff['thieu']}/{diff['thua']}/{diff['khac']}; bước M đủ={steps_ok}"]
    # 4
    ins_ma = res["insight_so_dong"]["ma"]
    base4 = (m_ok["LeftAnti"] if mcode else True) and n_anti == 0
    if not ins:
        V["4"] = ["Đạt" if base4 else "Một phần", f"Left Anti={m_ok['LeftAnti']}; dòng không khớp Product={n_anti}; không có sheet Insight để đối chiếu số dòng trước khi sửa"]
    else:
        V["4"] = ["Đạt" if base4 and ins_ma["khop"] else "Một phần" if base4 else "Chưa đạt",
                  f"Left Anti={m_ok['LeftAnti']}; dòng không khớp Product={n_anti}; Insight ghi {ins_ma['hoc_vien']} dòng mã lỗi, đáp án {ins_ma['dap_an']}"]
    # 5
    ok5 = not res["group_by_lech"] and (m_ok["Table.Group"] if mcode else True)
    V["5"] = ["Đạt" if ok5 else "Một phần" if len(res["group_by_lech"]) < 12 else "Chưa đạt",
              f"Group By tính lại từ Sales_T4 khớp hệ thống {res['group_by_khop']}; Table.Group={m_ok['Table.Group']}; ST07 trong Insight={'st07' in got}"]
    # 6
    if kq:
        cols = list(kidx)
        exact = cols == ["Store_Code", "So_dong", "Tong_SL", "Doanh_thu", "Target", "Pct_Dat"]
        pct_fmt = "%" in kws[khdr + 1][kidx["Pct_Dat"]].number_format
        vals_ok = len(kq_rows) == 12 and sum_target == 288000000 and all(r[kidx[tcol]] for r in kq_rows)
        merge_ok = (m_ok["Unpivot"] and m_ok["NestedJoin_Target"] and m_ok["Pct_Dat=Doanh_thu/Target"]) if mcode else True
        V["6"] = ["Đạt" if exact and vals_ok and pct_fmt and merge_ok else "Một phần" if vals_ok else "Chưa đạt",
                  f"cột: {cols}; đủ tên/thứ tự đề: {exact}; 12 dòng, Target 288.000.000: {vals_ok}; Pct_Dat định dạng %: {pct_fmt}; Unpivot/Merge/Pct_Dat từ query: {merge_ok}"]
    else:
        V["6"] = ["Chưa đạt", "Không có bảng KetQua_T4 (Store_Code, Doanh_thu, Pct_Dat)"]
    # 7
    load_ok = (set(qtables) == {"Sales_T4", "KetQua_T4"} and bool(only_conn)) if conns else (msrc == "Dap_an_M")
    loi_ok = len(bang_loi) >= 3 and "st07" in got
    if not ins:
        V["7"] = ["Chưa đạt", f"Không có sheet Insight; Load đúng: {load_ok}"]
    else:
        V["7"] = ["Đạt" if load_ok and loi_ok else "Một phần" if (load_ok or loi_ok) else "Chưa đạt",
                  f"Load: {qtables}; chỉ connection: {only_conn}; bảng lỗi {len(bang_loi)} dòng, có ST07: {'st07' in got}; có câu insight: {bool(ins_text)}"]
    return res


def main(argv):
    sys.stdout.reconfigure(encoding="utf-8")
    if len(argv) >= 4 and argv[1] == "--folder":
        files = sorted(f for f in glob.glob(os.path.join(argv[2], "**", "*.xlsx"), recursive=True)
                       if not os.path.basename(f).startswith("~$"))
        out = {"bai": [dict(grade(f, argv[3]), file=os.path.basename(f)) for f in files]}
    elif len(argv) >= 3:
        out = grade(argv[1], argv[2])
    else:
        print(__doc__)
        return 2
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
