#!/usr/bin/env python3
"""Chấm bài tập về nhà B3 (PivotTable). Chỉ ĐỌC file học viên.
Dùng:
  python3 grade_b3.py <file_nop.xlsx> <B3_BTVN_..._Answer.xlsx>
  python3 grade_b3.py --folder <thu_muc_Bai_nop> <..._Answer.xlsx>
Không quy điểm khi chưa có thang và trọng số do người dùng đưa.
"""
import sys, json, re, zipfile, glob, os, difflib
import xml.etree.ElementTree as ET
import openpyxl

NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REGS = {"Bắc", "Trung", "Nam"}
CATS = {"Bánh kẹo", "Thực phẩm khô", "Chăm sóc cá nhân", "Gia dụng", "Sữa", "Đồ uống"}
STORE_RE = re.compile(r"^ST\d{2}$")


def children(e, tag):
    found = e.find(tag)
    return list(found) if found is not None else []


def val(c):
    v = c.value
    return v.text if hasattr(v, "text") else v


def is_formula(v):
    return isinstance(v, str) and v.startswith("=")


def load(path):
    return openpyxl.load_workbook(path), openpyxl.load_workbook(path, data_only=True)


def find_sales(wb):
    """Bảng dữ liệu chính (nhiều dòng nhất có Order_ID + Line_No) — tránh nhầm với các
    sheet chi tiết CT_ST07_T3/T4 (câu 4) cũng có hai cột này nhưng ít dòng hơn."""
    best = None
    for ws in wb:
        for row in range(1, min(10, ws.max_row) + 1):
            h = [c.value for c in ws[row]]
            if "Order_ID" in h and "Line_No" in h:
                if best is None or ws.max_row > best[0].max_row:
                    ws._hdr = row
                    best = (ws, {n: i for i, n in enumerate(h) if n})
                break
    return best if best else (None, {})


def sales_rows(ws, idx):
    out = []
    for r in ws.iter_rows(min_row=getattr(ws, "_hdr", 1) + 1, values_only=True):
        if r[idx["Order_ID"]] is None:
            continue
        out.append(r)
    return out


def q_as_num(v):
    if isinstance(v, (int, float)):
        return v
    if isinstance(v, str):
        try:
            return float(v.replace(",", "."))
        except ValueError:
            return None
    return None


def cache_field_names(z):
    """Trả về {cacheId(workbook pivotCaches index) : [tên field theo thứ tự]}."""
    out = {}
    try:
        wbxml = z.read("xl/workbook.xml").decode("utf-8")
        rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    except KeyError:
        return out
    rid_target = dict(re.findall(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels))
    for cache_id, rid in re.findall(r'<pivotCache cacheId="(\d+)" r:id="(rId\d+)"', wbxml):
        target = rid_target.get(rid)
        if not target:
            continue
        path = "xl/" + target.lstrip("/").replace("xl/", "", 1) if not target.startswith("xl/") else target
        if not path.startswith("xl/"):
            path = "xl/" + target
        try:
            data = z.read(path).decode("utf-8")
        except KeyError:
            continue
        e = ET.fromstring(data)
        names = [f.get("name") for f in children(e, NS + "cacheFields")]
        out[cache_id] = names
    if not out:
        # chỉ một cache trong file: dùng cho mọi pivotTable
        for n in z.namelist():
            if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", n):
                e = ET.fromstring(z.read(n).decode("utf-8"))
                names = [f.get("name") for f in children(e, NS + "cacheFields")]
                out["*"] = names
                break
    return out


def sheet_for_part(z, part_path):
    """Tìm sheetN.xml có rels trỏ tới part_path (pivotTableN.xml)."""
    base = part_path.rsplit("/", 1)[1]
    for n in z.namelist():
        m = re.match(r"xl/worksheets/_rels/(sheet\d+)\.xml\.rels$", n)
        if not m:
            continue
        rels = z.read(n).decode("utf-8")
        if base in rels:
            return "xl/worksheets/" + m.group(1) + ".xml"
    return None


def sheet_name_from_part(z, sheet_xml_path):
    wbxml = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    target = sheet_xml_path.replace("xl/", "")
    rid = None
    for m in re.finditer(r'Id="(rId\d+)"[^>]*Target="([^"]+)"', rels):
        if m.group(2).replace("worksheets/", "") == target.replace("worksheets/", ""):
            rid = m.group(1)
            break
    if not rid:
        return None
    m = re.search(r'<sheet name="([^"]+)"[^>]*r:id="%s"' % rid, wbxml)
    return m.group(1) if m else None


def parse_pivots(z):
    """Mỗi pivotTableN.xml -> dict name, rowf, colf, datafields(theo tên field), sheet."""
    cmap = cache_field_names(z)
    out = []
    for n in sorted(x for x in z.namelist() if re.match(r"xl/pivotTables/pivotTable\d+\.xml$", x)):
        xml = z.read(n).decode("utf-8")
        e = ET.fromstring(xml)
        names = cmap.get(e.get("cacheId"), cmap.get("*", []))

        def fname(x):
            try:
                i = int(x)
            except (TypeError, ValueError):
                return None
            return names[i] if 0 <= i < len(names) else None

        rowf = [fname(f.get("x")) for f in children(e, NS + "rowFields")]
        colf = [fname(f.get("x")) for f in children(e, NS + "colFields")]
        dfs = []
        for df in children(e, NS + "dataFields"):
            dfs.append({
                "name": df.get("name"), "fld": fname(df.get("fld")),
                "showDataAs": df.get("showDataAs"), "baseField": fname(df.get("baseField")),
            })
        sheet_xml = sheet_for_part(z, n)
        sheet = sheet_name_from_part(z, sheet_xml) if sheet_xml else None
        out.append({"xml": n, "name": e.get("name"), "rowf": rowf, "colf": colf,
                     "dataFields": dfs, "sheet": sheet})
    return out


def classify(p):
    rowf, colf = p["rowf"], p["colf"]
    dnames = {d["fld"] for d in p["dataFields"]}
    das = {d["showDataAs"] for d in p["dataFields"] if d["showDataAs"]}
    if rowf == ["Thang"] and dnames >= {"Revenue", "So_don", "Quantity"}:
        return "doisoat"
    if rowf == ["Thang"] and "AOV" in dnames:
        return "aov"
    if rowf == ["Region"] and colf == ["Thang"]:
        return "mien_pct" if "percentDiff" in das else "mien_dt"
    if rowf == ["Category"] and colf == ["Thang"]:
        return "nganh"
    if rowf == ["Store_Code"] and colf == ["Thang"]:
        return "cuahang_pct" if "percentDiff" in das else "cuahang_dt"
    return None


def read_grids(ws):
    """Tìm lưới Pivot theo mẫu số 1,2,3,4 (Thang) chứ không theo chữ "Row Labels",
    để đọc được cả layout Excel mặc định (học viên) và layout tuỳ biến (file _Answer)."""
    cells = {(c.row, c.column): c.value for row in ws.iter_rows() for c in row if c.value is not None}
    grids = []
    for (r, c) in list(cells):
        # Trục hàng: Thang xếp dọc theo cột c, bắt đầu từ dòng r
        if all(cells.get((r + i, c)) == i + 1 for i in range(4)):
            header_row = r - 1
            headers, cc = [], c + 1
            while (header_row, cc) in cells:
                headers.append(cells[(header_row, cc)])
                cc += 1
            if headers:
                rows, rr = [], r
                while (rr, c) in cells and cells[(rr, c)] in (1, 2, 3, 4):
                    rows.append((rr, cells[(rr, c)]))
                    rr += 1
                if isinstance(cells.get((rr, c)), str) and cells[(rr, c)].strip().lower() in ("grand total", "tổng", "total"):
                    rows.append((rr, "Grand Total"))
                grids.append({"r": header_row, "c": c, "headers": headers, "rows": rows, "cells": cells, "axis": "row"})
        # Trục cột: Thang xếp ngang theo dòng r, bắt đầu từ cột c
        if all(cells.get((r, c + i)) == i + 1 for i in range(4)):
            label_col = c - 1
            headers, cc = [cells[(r, c)], cells[(r, c + 1)], cells[(r, c + 2)], cells[(r, c + 3)]], c + 4
            while (r, cc) in cells:
                headers.append(cells[(r, cc)])
                cc += 1
            rows, rr = [], r + 1
            while (rr, label_col) in cells:
                rows.append((rr, cells[(rr, label_col)]))
                rr += 1
            grids.append({"r": r, "c": label_col, "headers": headers, "rows": rows, "cells": cells, "axis": "col"})
    return grids


def grid_value(g, row_label, header_value):
    for rr, lbl in g["rows"]:
        if lbl == row_label:
            for i, h in enumerate(g["headers"]):
                if h == header_value:
                    return g["cells"].get((rr, g["c"] + 1 + i))
    return None


def grid_is_percent(g, nf_ws):
    """True nếu vùng dữ liệu của grid có number_format dạng %."""
    for rr, lbl in g["rows"]:
        if lbl in (1, 2, 3, 4):
            fmt = nf_ws.cell(rr, g["c"] + 1).number_format
            return "%" in fmt
    for i, h in enumerate(g["headers"]):
        if h in (1, 2, 3, 4):
            for rr, lbl in g["rows"]:
                fmt = nf_ws.cell(rr, g["c"] + 1 + i).number_format
                return "%" in fmt
    return False


def grade(nop, ans):
    res = {"file": nop, "kiem_tra": {}, "viec": {}, "ghi_chu": []}
    try:
        if os.path.splitext(nop)[1].lower() != ".xlsx":
            raise ValueError("không phải .xlsx")
        nf, nv = load(nop)
        af, av = load(ans)
        if "Kiem_tra" not in av:
            raise ValueError("Answer thiếu Kiem_tra")
    except Exception as e:
        res["loi_mo_file"] = str(e)
        return res

    sf, idx = find_sales(nf)
    sv, _ = find_sales(nv)
    if sf is None:
        res["viec"] = {str(i): ["Chưa đạt", "Không tìm thấy bảng dữ liệu (Order_ID + Line_No)"] for i in range(1, 8)}
        return res
    rows = sales_rows(sv, idx)
    res["so_dong_du_lieu"] = len(rows)

    qcol = idx.get("Quantity")
    text_q = []
    for r in nf[sf.title].iter_rows(min_row=getattr(sf, "_hdr", 1) + 1):
        c = r[qcol]
        if isinstance(c.value, str):
            text_q.append(c.coordinate)
    res["quantity_dang_chu"] = text_q

    def thang_of(r):
        return r[idx["Thang"]] if "Thang" in idx else (r[idx["Order_Date"]].month if r[idx["Order_Date"]] else None)

    agg = {m: {"rev": 0, "don": 0, "qty": 0} for m in (1, 2, 3, 4)}
    for r in rows:
        m = thang_of(r)
        if m not in agg:
            continue
        agg[m]["rev"] += r[idx["Revenue"]] or 0
        agg[m]["don"] += 1 if r[idx.get("So_don", idx["Line_No"])] == 1 else 0
        q = q_as_num(r[idx["Quantity"]])
        if q is not None:
            agg[m]["qty"] += q

    with zipfile.ZipFile(nop) as z:
        pivots = parse_pivots(z)
        for p in pivots:
            p["kind"] = classify(p)
        by_kind = {p["kind"]: p for p in pivots if p["kind"]}
        res["pivot_tim_duoc"] = sorted(k for k in by_kind)
        res["pivot_thieu"] = sorted({"doisoat", "aov", "mien_dt", "mien_pct", "nganh", "cuahang_dt", "cuahang_pct"} - set(by_kind))

        def grid_of(kind):
            p = by_kind.get(kind)
            if not p or not p["sheet"] or p["sheet"] not in nv.sheetnames:
                return None, p
            gs = [g for g in read_grids(nv[p["sheet"]]) if g["axis"] == ("row" if kind in ("doisoat", "aov") else "col")]
            if not gs:
                return None, p
            if len(gs) == 1 or p["sheet"] not in nf.sheetnames:
                return gs[0], p
            want_pct = kind.endswith("_pct")
            for g in gs:
                if grid_is_percent(g, nf[p["sheet"]]) == want_pct:
                    return g, p
            return gs[0], p

        # Câu 1: đối soát
        g, _ = grid_of("doisoat")
        doisoat = {}
        if g:
            rev_h = next((h for h in g["headers"] if isinstance(h, str) and ("revenue" in h.lower() or "doanh thu" in h.lower())), None)
            don_h = next((h for h in g["headers"] if isinstance(h, str) and ("so_don" in h.lower() or "đơn" in h.lower())), None)
            qty_h = next((h for h in g["headers"] if isinstance(h, str) and "quantity" in h.lower()), None)
            for m in (1, 2, 3, 4):
                doisoat[m] = {
                    "revenue": grid_value(g, m, rev_h), "so_don": grid_value(g, m, don_h),
                    "quantity": grid_value(g, m, qty_h),
                    "revenue_ok": grid_value(g, m, rev_h) == agg[m]["rev"],
                    "so_don_ok": grid_value(g, m, don_h) == agg[m]["don"],
                    "quantity_ok": grid_value(g, m, qty_h) == agg[m]["qty"],
                }
        res["doisoat"] = doisoat
        bad1 = not g or bool(text_q) or any(not v["revenue_ok"] or not v["so_don_ok"] or not v["quantity_ok"] for v in doisoat.values())
        insight_a1a2 = nv["Insight"]["A2"].value if "Insight" in nv.sheetnames else None
        has_loi_note = bool(insight_a1a2) and len(str(insight_a1a2)) > 15
        res["viec"]["1"] = ["Chưa đạt" if bad1 else ("Một phần" if not has_loi_note else "Đạt"),
                             f"Pivot đối soát: {'không tìm thấy' if not g else 'đủ'}; ô Quantity còn dạng chữ: {len(text_q)}; A2 ghi lỗi: {bool(has_loi_note)}"]

        # Câu 2: miền
        g_dt, p_dt = grid_of("mien_dt")
        g_pct, p_pct = grid_of("mien_pct")
        mien = {}
        best = None
        if g_pct:
            for reg in REGS:
                v = grid_value(g_pct, reg, 4)
                mien[reg] = v
                if isinstance(v, (int, float)) and (best is None or v > best[1]):
                    best = (reg, v)
        res["mien_pct_t4"] = mien
        res["mien_mang_nhat"] = best
        ok2 = bool(g_dt) and bool(g_pct) and best is not None
        res["viec"]["2"] = ["Đạt" if ok2 else "Chưa đạt",
                             f"Pivot doanh thu: {bool(g_dt)}; Pivot %Diff: {bool(g_pct)}; miền tăng mạnh nhất T4: {best}"]

        # Câu 3: ngành hàng
        g_ng, p_ng = grid_of("nganh")
        nganh = {}
        if g_ng:
            for m in (1, 4):
                nganh[m] = grid_value(g_ng, "Bánh kẹo", m)
        res["nganh_banh_keo"] = nganh
        ok3 = bool(g_ng) and nganh.get(1) is not None and nganh.get(4) is not None
        res["viec"]["3"] = ["Đạt" if ok3 else "Chưa đạt",
                             f"Pivot %ofCol: {bool(g_ng)}; Bánh kẹo T1={nganh.get(1)}, T4={nganh.get(4)}"]

        # Câu 4: cửa hàng ST07
        g_ch, p_ch = grid_of("cuahang_dt")
        g_chp, p_chp = grid_of("cuahang_pct")
        st07 = {"rev_t3": grid_value(g_ch, "ST07", 3) if g_ch else None,
                "rev_t4": grid_value(g_ch, "ST07", 4) if g_ch else None,
                "pct_t4": grid_value(g_chp, "ST07", 4) if g_chp else None}

        def ct_detail(sheet_name):
            if sheet_name not in nv.sheetnames:
                return None, None
            ws = nv[sheet_name]
            hdr_row = next((r for r in range(1, min(6, ws.max_row) + 1)
                            if any(c.value == "So_don" for c in ws[r])), None)
            if not hdr_row:
                return None, None
            hdr = {c.value: c.column for c in ws[hdr_row] if c.value}
            don_col, date_col = hdr.get("So_don"), hdr.get("Order_Date")
            so_don, days = 0, set()
            for r in range(hdr_row + 1, ws.max_row + 1):
                v = ws.cell(r, don_col).value if don_col else None
                if v is None:
                    continue
                so_don += v
                d = ws.cell(r, date_col).value if date_col else None
                if d is not None:
                    days.add(d.date() if hasattr(d, "date") else d)
            return so_don, len(days)

        st07_t3_don, st07_t3_ngay = ct_detail("CT_ST07_T3")
        st07_t4_don, st07_t4_ngay = ct_detail("CT_ST07_T4")
        st07.update({"t3_so_don": st07_t3_don, "t3_so_ngay": st07_t3_ngay,
                     "t4_so_don": st07_t4_don, "t4_so_ngay": st07_t4_ngay})
        res["st07"] = st07
        res["ct_st07_sheets"] = {"CT_ST07_T3": "CT_ST07_T3" in nv.sheetnames, "CT_ST07_T4": "CT_ST07_T4" in nv.sheetnames}
        ok4 = bool(g_ch) and bool(g_chp) and all(res["ct_st07_sheets"].values())
        res["viec"]["4"] = ["Đạt" if ok4 else "Chưa đạt" if not (g_ch or g_chp) else "Một phần",
                             f"Pivot cửa hàng DT/%Diff: {bool(g_ch)}/{bool(g_chp)}; sheet chi tiết: {res['ct_st07_sheets']}; ST07={st07}"]

        # Câu 5: AOV
        g_aov, p_aov = grid_of("aov")
        aov = {}
        cache_formula_ok = False
        for n in z.namelist():
            if re.match(r"xl/pivotCache/pivotCacheDefinition\d+\.xml$", n):
                xmltxt = z.read(n).decode("utf-8")
                m = re.search(r'<cacheField name="AOV"[^>]*formula="([^"]*)"', xmltxt)
                if m and re.sub(r"\s+", "", m.group(1)).upper() == "REVENUE/SO_DON":
                    cache_formula_ok = True
        if g_aov:
            aov_h = next((h for h in g_aov["headers"] if isinstance(h, str) and "aov" in h.lower()), None)
            for m in (4, "Grand Total"):
                aov[str(m)] = grid_value(g_aov, m, aov_h)
        res["aov"] = aov
        res["aov_calculated_field_ok"] = cache_formula_ok
        total_rev = sum(a["rev"] for a in agg.values())
        total_don = sum(a["don"] for a in agg.values())
        aov_quy1 = (agg[1]["rev"] + agg[2]["rev"] + agg[3]["rev"]) / (agg[1]["don"] + agg[2]["don"] + agg[3]["don"]) if (agg[1]["don"] + agg[2]["don"] + agg[3]["don"]) else None
        res["aov_quy1_tinh_lai"] = aov_quy1
        ok5 = bool(g_aov) and cache_formula_ok
        res["viec"]["5"] = ["Đạt" if ok5 else "Chưa đạt" if not g_aov else "Một phần",
                             f"Pivot AOV: {bool(g_aov)}; Calculated Field Revenue/So_don: {cache_formula_ok}; AOV T4={aov.get('4')}"]

        # Câu 6: PivotChart + Slicer
        charts = []
        for n in z.namelist():
            if re.match(r"xl/charts/chart\d+\.xml$", n):
                data = z.read(n).decode("utf-8")
                titles = re.findall(r"<a:t>([^<]*)</a:t>", data)
                charts.append({"xml": n, "pivotSource": "pivotSource" in data, "title": "".join(titles).strip()})
        res["charts"] = charts
        slicer_pivots = []
        for n in z.namelist():
            if re.match(r"xl/slicerCaches/.*\.xml$", n):
                data = z.read(n).decode("utf-8")
                slicer_pivots += re.findall(r'<pivotTable[^>]*name="([^"]+)"', data)
        res["slicer_connected"] = sorted(set(slicer_pivots))
        expect_connected = {p["name"] for p in pivots if p["kind"] and p["kind"] != "doisoat" and p["kind"] != "aov"}
        slicer_ok = expect_connected and expect_connected.issubset(set(slicer_pivots))
        chart_ok = len(charts) >= 3 and all(c["pivotSource"] for c in charts) and all(len(c["title"]) > 10 for c in charts)
        res["viec"]["6"] = ["Đạt" if (slicer_ok and chart_ok) else "Một phần" if (slicer_ok or chart_ok) else "Chưa đạt",
                             f"{len(charts)} PivotChart, pivotSource đủ: {all(c['pivotSource'] for c in charts) if charts else False}; Slicer nối: {res['slicer_connected']} (cần có: {sorted(expect_connected)})"]

        # Insight (câu 7)
        insight_text = nv["Insight"]["A5"].value if "Insight" in nv.sheetnames else None
        res["insight_text"] = insight_text
        res["viec"]["7"] = ["Không kiểm được", "Cần đọc và đối chiếu số dẫn trong insight"] if insight_text else ["Không làm (không trừ điểm)", "Không có Insight!A5 (kiểm thêm text box)"]

        # Dấu hiệu bất thường
        try:
            core = z.read("docProps/core.xml").decode("utf-8")
            e = ET.fromstring(core)
            res["core"] = {c.tag.split("}")[-1]: c.text for c in e}
        except KeyError:
            res["core"] = {}

    # Kiem_tra: dò động các dòng chỉ tiêu (từ dòng có "Chỉ tiêu" ở cột A tới hết các dòng có nhãn ở cột A, cột D là Đáp án)
    kt = av["Kiem_tra"]
    hdr_row = next((r for r in range(1, min(10, kt.max_row) + 1) if str(kt.cell(r, 1).value).strip().lower() == "chỉ tiêu"), None)
    label_rows = []
    if hdr_row:
        r = hdr_row + 1
        while r <= kt.max_row and kt.cell(r, 1).value:
            label_rows.append(r)
            r += 1
    labels = [kt.cell(r, 1).value for r in label_rows]
    answers = {kt.cell(r, 1).value: kt.cell(r, 4).value for r in label_rows}
    computed = {
        "Số dòng dữ liệu": len(rows),
        "Số ô Quantity còn dạng chữ": len(text_q),
        "Tổng Quantity tháng 4 (Pivot)": doisoat.get(4, {}).get("quantity"),
        "Tổng doanh thu 4 tháng (VNĐ)": sum(agg[m]["rev"] for m in agg),
        "Doanh thu tháng 4 (VNĐ)": agg[4]["rev"],
        "Miền tăng mạnh nhất T4 so với T3: Trung": mien.get("Trung"),
        "Tỷ trọng Bánh kẹo tháng 4": nganh.get(4),
        "ST07 tháng 4 so với tháng 3": st07.get("pct_t4"),
        "AOV tháng 4 (Calculated Field)": aov.get("4"),
        "ST07 tháng 3: Số đơn": st07.get("t3_so_don"),
        "ST07 tháng 3: Số ngày có bán": st07.get("t3_so_ngay"),
        "ST07 tháng 4: Số đơn": st07.get("t4_so_don"),
        "ST07 tháng 4: Số ngày có bán": st07.get("t4_so_ngay"),
        "AOV quý 1 (tổng / tổng)": aov_quy1,
        "AOV tháng 4 trừ AOV quý 1 (VNĐ/đơn)": (aov.get("4") - aov_quy1) if isinstance(aov.get("4"), (int, float)) and aov_quy1 else None,
        "Tỷ trọng Bánh kẹo tháng 1": nganh.get(1),
        "Bánh kẹo: T4 trừ T1 (điểm phần trăm)": (nganh.get(4) - nganh.get(1)) * 100 if nganh.get(1) is not None and nganh.get(4) is not None else None,
    }
    for lbl in labels:
        g_ = computed.get(lbl)
        ex = answers.get(lbl)
        khop = isinstance(g_, (int, float)) and isinstance(ex, (int, float)) and round(g_, 6) == round(ex, 6)
        res["kiem_tra"][lbl] = {"hoc_vien": g_, "dap_an": ex, "khop": khop}

    return res


def main(argv):
    sys.stdout.reconfigure(encoding="utf-8")
    if len(argv) >= 3 and argv[1] == "--folder":
        files = sorted(f for f in glob.glob(os.path.join(argv[2], "**", "*.xlsx"), recursive=True) if not os.path.basename(f).startswith("~$"))
        results = [grade(f, argv[3]) for f in files]
        for r in results:
            r["file"] = os.path.basename(r["file"])
        out = {"bai": results}
    elif len(argv) >= 3:
        out = grade(argv[1], argv[2])
    else:
        print(__doc__)
        return 2
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv))
