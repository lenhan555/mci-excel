#!/usr/bin/env python3
"""Chấm bài tập về nhà B2 (Luyện hàm, đề mới 6 việc). Chỉ ĐỌC file học viên.
Dùng:
  python3 grade_b2.py <file_nop.xlsx> <B2_BTVN_..._Answer.xlsx>                      -> JSON một bài
  python3 grade_b2.py --folder <thu_muc_Bai_nop> <..._Answer.xlsx> [--cham-tay f.json] -> JSON cả lớp
f.json (chấm tay việc 6): {"ten_file.xlsx": {"insight": 0-3}}   (số thành phần đạt: số có so sánh · nguyên nhân · hàm ý)
Không quy điểm khi chưa có thang và trọng số do người dùng đưa.

Việc 1 tra cứu · 2 text/date · 3 logic · 4 CuaHang + KPI (đối soát) · 5 thống kê + RANK · 6 insight (chấm tay).
Đối chiếu: cột thêm vào tblSales_T4 so từng dòng với _Answer; sheet CuaHang, KPI so từng ô; 22 chỉ tiêu Kiem_tra.
Lưu ý: đọc giá trị đã lưu (cache) của file nộp; file chưa mở bằng Excel thì ô công thức rỗng.
"""
import sys, json, re, zipfile, glob, os, difflib, collections, unicodedata
import xml.etree.ElementTree as ET
import openpyxl
from openpyxl.formula.translate import Translator

ADDED = ['Region', 'Store_Name', 'Category', 'Unit_Cost', 'Nhan_CH', 'Thang_nam', 'Thu', 'Loai_ngay',
         'COGS', 'Gross_Margin', 'Phan_khuc', 'Dong_lon', 'Can_xac_nhan']
ALIAS = {'UnitCost': 'Unit_Cost', 'Gross Margin': 'Gross_Margin', 'COG': 'COGS'}


def fold(s):
    """Bỏ dấu tiếng Việt, hoa/thường, gạch dài thành gạch thường: so nhãn theo nghĩa."""
    s = unicodedata.normalize('NFD', str(s).strip().casefold().replace('đ', 'd'))
    s = ''.join(ch for ch in s if unicodedata.category(ch) != 'Mn')
    return re.sub(r'\s*-\s*', '-', re.sub(r'\s+', ' ', s.replace('–', '-').replace('—', '-')))


CANON = {re.sub(r'[\s_]+', '', n).lower(): n for n in ADDED}
CANON['cog'] = 'COGS'
CANON['unitcost'] = 'Unit_Cost'


def hname(n):
    """Tên cột chuẩn hóa: bỏ khoảng trắng thừa, không phân biệt hoa/thường, space thay cho gạch dưới, COG thành COGS."""
    n = str(n).strip()
    return CANON.get(re.sub(r'[\s_]+', '', n).lower(), ALIAS.get(n, n))


def val(c):
    v = c.value
    return v.text if hasattr(v, 'text') else v


def is_formula(v):
    return isinstance(v, str) and v.startswith('=')


def same(a, b):
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool):
        return round(a, 6) == round(b, 6)
    if a in (None, '') and b in (None, ''):
        return True
    return fold(a) == fold(b)


def exact(a, b):
    """Khớp từng chữ (kể cả dấu, hoa/thường, gạch) giữa hai chuỗi."""
    d = lambda x: str(x).strip().replace('–', '-').replace('—', '-')
    return d(a) == d(b)


def find_sales(ws_book):
    for ws in ws_book:
        for row in range(1, min(10, ws.max_row) + 1):
            h = [c.value for c in ws[row]]
            if 'Order_ID' in h and 'Line_No' in h:
                return ws, row, {hname(n): i for i, n in enumerate(h) if n}
    return None, 0, {}


def sheet(book, name):
    for s in book.sheetnames:
        if s.strip().lower().replace(' ', '_') == name.lower():
            return book[s]
    return None


def cmp_cells(sv, av, coords):
    """So giá trị từng ô với đáp án; trả danh sách ô lệch."""
    bad = []
    for co in coords:
        a, v = av[co].value, (sv[co].value if sv is not None else None)
        if not same(v, a):
            bad.append({'o': co, 'hoc_vien': v, 'dap_an': a})
    return bad


def grade(nop, ans):
    res = {'file': nop, 'kiem_tra': {}, 'viec': {}, 'ghi_chu': []}
    try:
        if os.path.splitext(nop)[1].lower() != '.xlsx':
            raise ValueError('không phải .xlsx')
        nf, nv = openpyxl.load_workbook(nop), openpyxl.load_workbook(nop, data_only=True)
        af, av = openpyxl.load_workbook(ans), openpyxl.load_workbook(ans, data_only=True)
        if 'Kiem_tra' not in av:
            raise ValueError('Answer thiếu Kiem_tra')
    except Exception as e:
        res['loi_mo_file'] = str(e)
        return res

    sf, hr, idx = find_sales(nf)
    sv, _, _ = find_sales(nv)
    sa, ahr, ai = find_sales(av)
    if sf is None:
        res['viec'] = {str(i): ['Chưa đạt', 'Không tìm thấy bảng có Order_ID + Line_No'] for i in range(1, 7)}
        return res

    def rows_of(ws, h, ix):
        d = {}
        for r in range(h + 1, ws.max_row + 1):
            k = (ws.cell(r, ix['Order_ID'] + 1).value, ws.cell(r, ix['Line_No'] + 1).value)
            if k[0] is not None:
                d[k] = r
        return d

    nrow, arow = rows_of(sv, hr, idx), rows_of(sa, ahr, ai)
    # cột phụ đã làm sạch (vd. "Quantity (final)", "Product_Code (final)"): học viên sửa lỗi bằng cột phụ thì kiểm trên cột đó
    def helper(base):
        for n in idx:
            if n != base and n.lower().startswith(base.lower()) and re.search(r'final|clean|fix|new|moi', n, re.I):
                return n
        return base
    qn, pn = helper('Quantity'), helper('Product_Code')
    raw_h = [c.value for c in sf[hr] if c.value]
    ten_sai = [str(n) for n in raw_h if hname(n) in ADDED + ['Unit_Cost'] and str(n) != hname(n) or (str(n) != str(n).strip())]
    res['bang'] = {'ten_cot_sai': ten_sai, 'sheet': sf.title, 'so_dong': len(nrow), 'thieu_khoa': len(arow.keys() - nrow.keys()),
                   'thua_khoa': len(nrow.keys() - arow.keys()),
                   'ten_bang': [t.name for t in sf.tables.values()],
                   'cot_thieu': [c for c in ADDED if c not in idx]}

    # ---- cột thêm: so từng dòng với đáp án -------------------------------------------------
    cot = {}
    for col in ADDED:
        if col not in idx:
            cot[col] = {'thieu_cot': True}
            continue
        err, diff, hand, wrap, funcs, nhan = 0, [], 0, 0, collections.Counter(), []
        for k, r in nrow.items():
            v = sv.cell(r, idx[col] + 1).value
            f = val(sf.cell(r, idx[col] + 1))
            if isinstance(v, str) and v.startswith('#'):
                err += 1
            if not is_formula(f):
                hand += 1
            else:
                funcs.update(re.findall(r'XLOOKUP|VLOOKUP|INDEX|MATCH|IFS|IF|AND|OR|WEEKDAY|TEXT|TRIM|VALUE', f.upper()))
                if re.search(r'IFERROR|IFNA', f, re.I):
                    wrap += 1
            if k in arow and col in ai:
                ex = av[sa.title].cell(arow[k], ai[col] + 1).value
                if not same(v, ex) and not (col == 'Phan_khuc' and str(v).split(' ')[0].casefold() == str(ex).split(' ')[0].casefold()):
                    diff.append({'o': sf.cell(r, idx[col] + 1).coordinate, 'key': k, 'hoc_vien': v, 'dap_an': ex})
                elif isinstance(ex, str) and isinstance(v, str) and col != 'Phan_khuc' and not exact(v, ex) and fold(v) == fold(ex):
                    nhan.append({'o': sf.cell(r, idx[col] + 1).coordinate, 'hoc_vien': v, 'dap_an': ex})
                elif col == 'Phan_khuc' and isinstance(v, str) and not exact(v, ex):
                    nhan.append({'o': sf.cell(r, idx[col] + 1).coordinate, 'hoc_vien': v, 'dap_an': ex})
        cot[col] = {'loi': err, 'lech': len(diff), 'lech_nhan': len(nhan), 'mau_nhan': nhan[:2], 'go_tay': hand, 'boc_loi': wrap, 'ham': dict(funcs), 'mau_lech': diff[:6]}
    res['cot'] = cot

    def f_any(col, pat):
        """Công thức của dòng đầu tiên có khớp pat không (tên hàm)."""
        if col not in idx:
            return False
        for r in nrow.values():
            f = val(sf.cell(r, idx[col] + 1))
            return bool(is_formula(f) and re.search(pat, f, re.I))
        return False

    # ---- hai lỗi cài sẵn ---------------------------------------------------------------------
    pc = idx[pn]
    con = [sf.cell(r, pc + 1).coordinate for r in nrow.values()
           if isinstance(sv.cell(r, pc + 1).value, str) and sv.cell(r, pc + 1).value != sv.cell(r, pc + 1).value.strip()]
    q = idx[qn]
    text_q = [sf.cell(r, q + 1).coordinate for r in nrow.values() if isinstance(sv.cell(r, q + 1).value, str)]
    q_goc = []
    for ar_ in (362, 588, 707):  # số dòng trong đáp án; đổi sang khóa dòng để khỏi lệ thuộc thứ tự
        k_ = (sa.cell(ar_, ai['Order_ID'] + 1).value, sa.cell(ar_, ai['Line_No'] + 1).value)
        r = nrow.get(k_)
        if r is None:
            continue
        c = sf.cell(r, q + 1)
        q_goc.append({'o': c.coordinate, 'value': sv.cell(r, q + 1).value, 'formula': val(c) if is_formula(val(c)) else None})
    res['loi_cai_san'] = {'cot_phu': {'Product_Code': pn, 'Quantity': qn}, 'ma_con_dau_cach': con, 'quantity_con_chu': text_q, 'quantity_3_o': q_goc,
                          'quantity_go_de': [x['o'] for x in q_goc if isinstance(x['value'], (int, float)) and not x['formula']]}

    # ---- sheet CuaHang / KPI -----------------------------------------------------------------
    ch_v, ch_f, ch_a = sheet(nv, 'CuaHang'), sheet(nf, 'CuaHang'), av['CuaHang']
    kp_v, kp_f, kp_a = sheet(nv, 'KPI'), sheet(nf, 'KPI'), av['KPI']
    ch_coords = [f'{c}{r}' for r in range(5, 18) for c in 'BCDEFGHIJ'] + [f'B{r}' for r in (21, 22, 23, 24, 25, 28, 29)]
    ch_coords = [c for c in ch_coords if ch_a[c].value is not None]
    kp_coords = [c.coordinate for row in kp_a['A4:H23'] for c in row if c.value is not None]
    res['cuahang'] = {'co_sheet': ch_v is not None, 'lech': cmp_cells(ch_v, ch_a, ch_coords) if ch_v is not None else 'thiếu sheet CuaHang'}
    res['kpi'] = {'co_sheet': kp_v is not None, 'lech': cmp_cells(kp_v, kp_a, kp_coords) if kp_v is not None else 'thiếu sheet KPI'}

    def fs(ws, coords):
        return {c: val(ws[c]) for c in coords} if ws is not None else {}

    if ch_f is not None:
        rk = fs(ch_f, [f'I{r}' for r in range(5, 17)])
        cb = fs(ch_f, [f'J{r}' for r in range(5, 17)])
        res['cuahang']['rank'] = {'cong_thuc': all(is_formula(v) and re.search(r'RANK', str(v), re.I) for v in rk.values()),
                                  'khoa_vung': all(is_formula(v) and re.search(r'\$[A-Z]+\$\d+:\$[A-Z]+\$\d+', str(v)) for v in rk.values())}
        res['cuahang']['canh_bao'] = {'cong_thuc_IF': all(is_formula(v) and 'IF' in str(v).upper() for v in cb.values()),
                                      'khoa_o_thong_ke': all(is_formula(v) and re.search(r'\$B\$\d+', str(v)) for v in cb.values())}
        gh = fs(ch_f, [f'{c}{r}' for r in range(5, 17) for c in 'GH'])
        res['cuahang']['doi_soat_cong_thuc'] = all(is_formula(v) for v in gh.values())
        st = fs(ch_f, [f'B{r}' for r in range(21, 26)])
        res['cuahang']['thong_ke_cong_thuc'] = {c: is_formula(v) for c, v in st.items()}
    # Bảng 1: một công thức, $ hỗn hợp, tên cột Table không trượt
    if kp_f is not None:
        cells = [kp_f.cell(r, c) for r in (5, 6, 7) for c in range(2, 8)]
        base = kp_f['B5']
        bf = val(base)
        uni = is_formula(bf) and all(is_formula(val(c)) and
                                     Translator(bf, origin='B5').translate_formula(c.coordinate).replace(' ', '') == val(c).replace(' ', '')
                                     for c in cells)
        mixed = bool(re.search(r'\$[A-Z]+\d+', str(bf))) and bool(re.search(r'(?<!\$)[A-Z]+\$\d+', str(bf)))
        drift = [c.coordinate for c in cells if is_formula(val(c)) and
                 set(re.findall(r'tblSales_T4\[(\w+)\]', val(c))) != {'Revenue', 'Region', 'Category'}]
        res['kpi']['bang1'] = {'cong_thuc_B5': bf, 'dong_nhat': uni, 'hon_hop': mixed, 'sumifs': 'SUMIFS' in str(bf).upper(),
                               'ten_cot_truot': drift,
                               'tong_cong_thuc': all(is_formula(val(kp_f[c])) for c in ['H5', 'H6', 'H7', 'B8', 'C8', 'D8', 'E8', 'F8', 'G8', 'H8'])}
        so_don = [val(kp_f[f'C{r}']) for r in (13, 14, 15)]
        res['kpi']['bang2'] = {'so_don_countifs_line1': all(is_formula(v) and 'COUNTIFS' in v.upper() and re.search(r'Line_No\]\s*,\s*1\b', v) for v in so_don),
                               'tong_chia_tong': is_formula(val(kp_f['D16'])) and '/' in str(val(kp_f['D16'])) and 'AVERAGE' not in str(val(kp_f['D16'])).upper()
                               and is_formula(val(kp_f['E16'])) and '/' in str(val(kp_f['E16'])) and 'AVERAGE' not in str(val(kp_f['E16'])).upper()}
        res['kpi']['bang3'] = {'averageifs': all(is_formula(val(kp_f[c])) and 'AVERAGEIFS' in str(val(kp_f[c])).upper() for c in ('C21', 'C22'))}

    # ---- 22 chỉ tiêu Kiem_tra -----------------------------------------------------------------
    def col_vals(col):
        return [sv.cell(r, idx[col] + 1).value for r in nrow.values()] if col in idx else []

    def fcount(col, label):
        return sum(1 for v in col_vals(col) if isinstance(v, str) and fold(v) == fold(label))

    def num(col):
        return sum(v for v in col_vals(col) if isinstance(v, (int, float)))

    def cv(ws, co):
        return ws[co].value if ws is not None else None

    na = sum(1 for col in ('Region', 'Store_Name', 'Category', 'Unit_Cost') for v in col_vals(col) if isinstance(v, str) and v.startswith('#N/A'))
    hang_st08 = None
    if ch_v is not None:
        for r in range(5, 17):
            if ch_v.cell(r, 1).value == 'ST08':
                hang_st08 = ch_v.cell(r, 9).value
    absgh = None
    if ch_v is not None:
        absgh = sum(abs(ch_v.cell(r, c).value) for r in range(5, 17) for c in (7, 8) if isinstance(ch_v.cell(r, c).value, (int, float)))
    got = [len(nrow), sum(isinstance(v, (int, float)) for v in col_vals(qn)), na, num(qn), num('Revenue'), num('COGS'),
           fcount('Loai_ngay', 'Cuối tuần'), fcount('Phan_khuc', 'Cao'), fcount('Dong_lon', 'Có'),
           fcount('Can_xac_nhan', 'Có'), absgh, cv(ch_v, 'F17'), cv(ch_v, 'B22'), cv(ch_v, 'B25'), hang_st08,
           sum(1 for r in range(5, 17) if ch_v is not None and fold(ch_v.cell(r, 10).value or '') == fold('Cần chú ý')), cv(ch_v, 'B29'),
           cv(kp_v, 'H8'), cv(kp_v, 'C16'), cv(kp_v, 'D16'), cv(kp_v, 'E16'), cv(kp_v, 'C22')]
    kt = av['Kiem_tra']
    for i, r in enumerate(range(5, 27)):
        ex, g = kt.cell(r, 4).value, got[i]
        res['kiem_tra'][kt.cell(r, 1).value] = {'hoc_vien': g, 'dap_an': ex, 'answer_cell': f'Kiem_tra!D{r}',
                                                'khop': isinstance(g, (int, float)) and round(g, 6) == round(ex, 6)}
    res['kiem_tra_tong'] = f"{sum(x['khop'] for x in res['kiem_tra'].values())}/{len(res['kiem_tra'])}"

    # ---- xếp loại từng việc ---------------------------------------------------------------------
    def lech(cols):
        return sum(cot[c].get('lech', 0) + cot[c].get('loi', 0) for c in cols if 'thieu_cot' not in cot[c]) + sum(1 for c in cols if 'thieu_cot' in cot[c])

    def nhan(cols):
        # Chỉ tính nhãn giá trị lệch (Có/Không, Cuối tuần…) vì COUNTIFS và đối chiếu dựa vào chữ đó.
        # Tên cột khác đề (ten_sai: "Gross margin", " Can_xac_nhan"…) KHÔNG trừ điểm (GV chốt 19/11/2026):
        # chấm theo lỗi đã sửa và hàm dùng đúng; tên cột chỉ ghi nhận trong res['bang']['ten_cot_sai'].
        # GV chốt 20/11/2026: nhãn giá trị khác đề chỉ ở dấu tiếng Việt, hoa/thường, kiểu gạch ("Cuoi tuan",
        # "có", "ST01_…") vẫn hiểu được -> KHÔNG trừ điểm; chỉ ghi nhận số ô trong cot[c]['lech_nhan'].
        # Nhãn sai nghĩa (không khớp cả sau khi chuẩn hóa) đã nằm trong 'lech' nên vẫn bị bắt.
        return 0

    def hand(cols):
        return sum(cot[c].get('go_tay', 0) for c in cols if 'thieu_cot' not in cot[c])

    def wrap(cols):
        return sum(cot[c].get('boc_loi', 0) for c in cols if 'thieu_cot' not in cot[c])

    def rate(bad, partial, msg):
        return ['Chưa đạt' if bad else 'Một phần' if partial else 'Đạt', msg]

    c1 = ['Region', 'Store_Name', 'Category', 'Unit_Cost']
    sn_ok = f_any('Store_Name', r'INDEX') and f_any('Store_Name', r'MATCH')
    res['viec']['1'] = rate(lech(c1) or wrap(c1) or (con and na) or res['bang']['thieu_khoa'] or res['bang']['thua_khoa'],
                            hand(c1) or nhan(c1) or not sn_ok or con,
                            f'lệch/lỗi={lech(c1)}; bọc IFERROR={wrap(c1)}; mã còn dấu cách={len(con)} (cột {pn}; còn dấu cách mà không còn #N/A là xử lý bằng TRIM trong công thức); gõ tay={hand(c1)}; nhãn/tên cột sai dạng={nhan(c1)}; Store_Name INDEX+MATCH={sn_ok}')
    c2 = ['Nhan_CH', 'Thang_nam', 'Thu', 'Loai_ngay']
    thu2 = f_any('Thu', r'WEEKDAY\([^)]*,\s*2\s*\)')
    res['viec']['2'] = rate(lech(c2), hand(c2) or nhan(c2) or not thu2,
                            f'lệch={lech(c2)}; Loai_ngay Cuối tuần={fcount("Loai_ngay", "Cuối tuần")} (đáp án 561); WEEKDAY kiểu 2={thu2}; gõ tay={hand(c2)}; nhãn/tên cột sai dạng={nhan(c2)}')
    c3 = ['COGS', 'Gross_Margin', 'Phan_khuc', 'Dong_lon', 'Can_xac_nhan']
    and_ok, or_ok = f_any('Dong_lon', r'\bAND\('), f_any('Can_xac_nhan', r'\bOR\(')
    res['viec']['3'] = rate(lech(c3), hand(c3) or nhan(c3) or not and_ok or not or_ok,
                            f'lệch={lech(c3)}; gõ tay={hand(c3)}; nhãn/tên cột sai dạng={nhan(c3)}; Dong_lon dùng AND={and_ok}; Can_xac_nhan dùng OR={or_ok}')
    k = res['kpi']
    b1 = k.get('bang1', {})
    q_msg = f'Quantity còn chữ={len(text_q)} (cột {qn}); đã sửa 3 ô Quantity={len(res["loi_cai_san"]["quantity_go_de"])} (gõ đè giá trị là chấp nhận được)'
    ch_lech = res['cuahang']['lech'] if isinstance(res['cuahang']['lech'], list) else None
    kp_lech = k['lech'] if isinstance(k['lech'], list) else None
    # CuaHang!G17:H17 (dòng Tổng chênh lệch) thiếu/lệch: chỉ ghi nhận trong res['lech_nho'], KHÔNG trừ điểm khi G5:H16 đều khớp
    # (GV chốt 19/11/2026: chấm theo lỗi đã sửa và đối soát từng cửa hàng; dòng Tổng chỉ là gợi ý). KPI!C23 (dòng Tổng Bảng 3): chỉ ghi nhận giá trị để báo cáo, KHÔNG tính vào kết quả
    # (GV quyết định không trừ điểm vì De_bai 4.7 ghi chưa rõ; đáp án = AVERAGE(tblSales_T4[Revenue]) = 154.750)
    MINOR_CH, MINOR_KP = {'G17', 'H17'}, {'C23'}
    big_ch = [x for x in (ch_lech or []) if x['o'] not in MINOR_CH]
    big_kp = [x for x in (kp_lech or []) if x['o'] not in MINOR_KP]
    res['lech_nho'] = {'cuahang': [x for x in (ch_lech or []) if x['o'] in MINOR_CH], 'kpi': [x for x in (kp_lech or []) if x['o'] in MINOR_KP]}
    bad4 = ch_lech is None or kp_lech is None or bool(big_ch) or bool(big_kp) or bool(text_q)
    part4 = bool(b1.get('ten_cot_truot')) or not all(
        [b1.get('dong_nhat'), b1.get('hon_hop'), b1.get('sumifs'), k.get('bang2', {}).get('so_don_countifs_line1'),
         k.get('bang2', {}).get('tong_chia_tong'), k.get('bang3', {}).get('averageifs'), res['cuahang'].get('doi_soat_cong_thuc')])
    res['viec']['4'] = rate(bad4, part4,
                            f'CuaHang lệch={len(ch_lech) if ch_lech is not None else "thiếu"}; KPI lệch={len(kp_lech) if kp_lech is not None else "thiếu"}; {q_msg}; '
                            f'Bảng 1 một công thức={b1.get("dong_nhat")}, $ hỗn hợp={b1.get("hon_hop")}, tên cột trượt={len(b1.get("ten_cot_truot", []))} ô')
    st_bad = ch_v is None or any(x['o'] in ('B21', 'B22', 'B23', 'B24', 'B25', 'B28', 'B29') or x['o'][0] in 'IJ' for x in (ch_lech or []))
    rk, cbw = res['cuahang'].get('rank', {}), res['cuahang'].get('canh_bao', {})
    # nhãn Canh_bao khác chữ đề ("Cần chú ý") nhưng cùng nghĩa (không dấu, hoa/thường): chỉ ghi nhận, không trừ điểm (GV chốt 20/11/2026)
    canh_nhan = [ch_v.cell(r, 10).value for r in range(5, 17)
                 if ch_v is not None and isinstance(ch_v.cell(r, 10).value, str) and ch_v.cell(r, 10).value.strip()
                 and not exact(ch_v.cell(r, 10).value, 'Cần chú ý')]
    res['cuahang']['canh_bao_nhan_sai'] = canh_nhan
    res['viec']['5'] = rate(st_bad, not (rk.get('cong_thuc') and rk.get('khoa_vung') and cbw.get('cong_thuc_IF') and cbw.get('khoa_o_thong_ke')
                                         and all(res['cuahang'].get('thong_ke_cong_thuc', {}).values())),
                            f'thống kê/Hang/Canh_bao lệch={sum(1 for x in (ch_lech or []) if x["o"][0] in "IJ" or x["o"] in ("B21","B22","B23","B24","B25","B28","B29"))}; '
                            f'RANK khóa $={rk.get("khoa_vung")}; Canh_bao khóa $={cbw.get("khoa_o_thong_ke")}')

    # ---- insight (việc 6): ô và text box ---------------------------------------------------------
    res['insight'], res['textbox'] = [], []
    ins = sheet(nv, 'Insight')
    if ins is not None:
        for row in ins.iter_rows():
            for c in row:
                if isinstance(c.value, str) and len(c.value) > 25:
                    res['insight'].append({'sheet': ins.title, 'o': c.coordinate, 'text': c.value})
    with zipfile.ZipFile(nop) as z:
        for n in z.namelist():
            if n.startswith('xl/drawings/') and (n.endswith('.xml') or n.endswith('.vml')):
                try:
                    e = ET.fromstring(z.read(n))
                    ts = [a.text for a in e.iter() if a.tag.split('}')[-1] == 't' and a.text] or \
                         [' '.join(a.itertext()) for a in e.iter() if a.tag.split('}')[-1] == 'textbox']
                    if ts:
                        res['textbox'].append({'xml': n, 'text': ' '.join(ts)})
                except ET.ParseError:
                    pass
        try:
            res['core'] = {e.tag.split('}')[-1]: e.text for e in ET.fromstring(z.read('docProps/core.xml'))}
        except Exception:
            res['core'] = {}
    res['viec']['6'] = ['Không kiểm được', 'Cần đọc: 2 lỗi đã sửa (mã dấu cách, Quantity chữ) và 1 câu insight đủ ba phần'] \
        if res['insight'] or res['textbox'] else ['Không làm (không trừ điểm)', 'Không có nội dung ở sheet Insight']
    res['sheet_dap_an'] = sorted(set(nv.sheetnames) & {'Dap_an_loi', 'Insight_mau'})
    res['answer_mau'] = [[c.coordinate, c.value] for row in av['Insight_mau'].iter_rows() for c in row if c.value is not None] if 'Insight_mau' in av.sheetnames else []
    return res


def ap_cham_tay(res, tp):
    """tp: số thành phần insight đạt 0-3 (việc 6)."""
    if 'loi_mo_file' in res:
        return res
    res['insight_thanh_phan_dat'] = tp
    res['viec']['6'][0] = 'Đạt' if tp == 3 else 'Một phần' if res.get('insight') or res.get('textbox') else 'Không làm (không trừ điểm)'
    chinh = [x[0] for k, x in res['viec'].items() if k != '6']  # việc 6 (insight) optional
    bad = any(not x['khop'] for x in res['kiem_tra'].values()) or 'Chưa đạt' in chinh
    partial = any(x in ('Một phần', 'Không kiểm được') for x in chinh)
    res['ket_qua'] = 'Chưa đạt - nộp lại' if bad else 'Đạt - cần sửa nhỏ' if partial else 'Đạt'
    return res


def similarity(results):
    items = [(r['file'], ' '.join(x['text'] for x in r.get('insight', []))) for r in results if 'loi_mo_file' not in r]
    out = []
    for i in range(len(items)):
        for j in range(i + 1, len(items)):
            a, b = items[i][1], items[j][1]
            if a and b:
                ratio = difflib.SequenceMatcher(None, a.lower(), b.lower()).ratio()
                if ratio >= 0.6:
                    out.append({'a': items[i][0], 'b': items[j][0], 'ti_le_giong': round(ratio, 2)})
    return out


def main(argv):
    sys.stdout.reconfigure(encoding='utf-8')
    if len(argv) >= 4 and argv[1] == '--folder':
        files = sorted(f for f in glob.glob(os.path.join(argv[2], '**', '*.xlsx'), recursive=True) if not os.path.basename(f).startswith('~$'))
        results = [grade(f, argv[3]) for f in files]
        tay = json.load(open(argv[5], encoding='utf8')) if len(argv) >= 6 and argv[4] == '--cham-tay' else {}
        for r in results:
            t = tay.get(os.path.basename(r['file']))
            if t:
                ap_cham_tay(r, t['insight'])
        for r in results:
            r['file'] = os.path.basename(r['file'])
        out = {'bai': results, 'giong_nhau_insight': similarity(results)}
    elif len(argv) >= 3:
        out = grade(argv[1], argv[2])
    else:
        print(__doc__)
        return 2
    print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
    return 0


if __name__ == '__main__':
    sys.exit(main(sys.argv))
