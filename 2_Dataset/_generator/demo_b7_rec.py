"""Quay demo Excel thật cho video B7, từng chặng một (CHỈ WINDOWS, cần mở khóa màn hình, không động chuột/bàn phím khi quay).

Chạy: python demo_b7_rec.py am_mot      (quay chặng âm một)
Ra: Video/Raw/<chặng>.mp4 và <chặng>_marks.json. Làm trên bản sao ở D:\\B7_Demo, không đụng file gốc.
Đẩy chuột vào góc trên trái màn hình để dừng khẩn cấp (pyautogui FAILSAFE).
"""
import os, shutil, subprocess, sys, time
sys.path.insert(0, os.path.dirname(__file__))
from demo_b7_lib import *
from PIL import ImageGrab

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
B7 = os.path.join(ROOT, "1_Sessions", "B7_Capstone")
RAW = os.path.join(B7, "Video", "Raw")
WORKDIR = r"D:\B7_Demo"
os.makedirs(RAW, exist_ok=True)

# Tọa độ field trong Diagram View sau khi kéo cao hộp Sales và bấm Fit (1920x1080, đã đo trên ảnh chụp)
SALES = dict(Branch_Code=(91, 264), Channel_Code=(95, 282), Customer_ID=(91, 300), SKU=(82, 319), Order_Date=(95, 392))
DIM = dict(SKU=(344, 207), Branch_Code=(631, 207), Channel_Code=(898, 207), Customer_ID=(1146, 207), Date=(1664, 207))
TARGET = dict(Branch_Code=(1422, 207), Ngay_Dau_Thang=(1436, 262))
# (từ, tới, tên quan hệ) theo thứ tự dạy: 5 quan hệ của Sales rồi 2 quan hệ của Target_2025
DRAGS = [
    (SALES["SKU"], DIM["SKU"], "Sales[SKU] -> tblProduct[SKU]"),
    (SALES["Branch_Code"], DIM["Branch_Code"], "Sales[Branch_Code] -> tblBranch[Branch_Code]"),
    (SALES["Channel_Code"], DIM["Channel_Code"], "Sales[Channel_Code] -> tblChannel[Channel_Code]"),
    (SALES["Customer_ID"], DIM["Customer_ID"], "Sales[Customer_ID] -> tblCustomer[Customer_ID]"),
    (SALES["Order_Date"], DIM["Date"], "Sales[Order_Date] -> Calendar[Date]"),
    (TARGET["Branch_Code"], DIM["Branch_Code"], "Target_2025[Branch_Code] -> tblBranch[Branch_Code]"),
    (TARGET["Ngay_Dau_Thang"], DIM["Date"], "Target_2025[Ngay_Dau_Thang] -> Calendar[Date]"),
]


def fresh_copy(src, name):
    dst = os.path.join(WORKDIR, name)
    os.makedirs(WORKDIR, exist_ok=True)
    shutil.copy(src, dst)
    return dst


def find_window(part, tries=40):
    for _ in range(tries):
        hs = []
        win32gui.EnumWindows(lambda h, _: hs.append(h) if part in win32gui.GetWindowText(h) else None, None)
        if hs:
            return hs[0]
        time.sleep(1)
    raise RuntimeError(part)


def open_power_pivot(d):
    """Phải đợi Excel rảnh rồi mới mở, nếu không báo 'PowerPivot cannot connect to Excel'."""
    for _ in range(30):
        if d.xl.Ready:
            break
        time.sleep(1)
    time.sleep(8)
    retry(lambda: d.xl.CommandBars.ExecuteMso("DataModelManage"), n=8, wait=6)
    pp = find_window("Power Pivot")
    place(pp)
    time.sleep(2)
    return pp


def rel_count(d):
    return retry(lambda: d.wb.Model.ModelRelationships.Count)


def am_mot(d):
    d.open_excel(fresh_copy(os.path.join(B7, "B7_KhoiDau_HatViet.xlsx"), "B7_HoTen.xlsx"))
    time.sleep(5)
    pp = open_power_pivot(d)
    pyautogui.click(1083, 90)  # Diagram View
    time.sleep(7)
    pyautogui.moveTo(140, 326, duration=0.4)  # kéo cao hộp Sales để thấy đủ cột, chưa quay
    pyautogui.dragTo(140, 640, duration=0.8, button="left")
    pyautogui.click(1551, 1059)  # Fit to window
    time.sleep(3)
    assert rel_count(d) == 0, "file khởi đầu không được có quan hệ"
    d.rec_start(); time.sleep(1.5)
    d.begin("am_mot_quan_he")
    d.cap("Diagram View: kéo cột khóa từ bảng nhiều (Sales) sang bảng một (lookup)", 4)
    time.sleep(3)
    for i, (a, b, name) in enumerate(DRAGS, 1):
        d.cap(f"Quan hệ {i}/7: {name}", 3)
        pyautogui.moveTo(*a, duration=1.0, tween=pyautogui.easeInOutQuad)
        time.sleep(0.4)
        pyautogui.mouseDown()
        time.sleep(0.3)
        pyautogui.moveTo(a[0] + 30, a[1] + 6, duration=0.3)  # nhấc ra khỏi ô để Power Pivot nhận là kéo
        pyautogui.moveTo(*b, duration=1.6, tween=pyautogui.easeInOutQuad)
        time.sleep(0.7)  # dừng trên đích cho thấy rõ cột sẽ nối
        pyautogui.mouseUp()
        time.sleep(1.2)
        n = rel_count(d)
        if n != i:
            d.cap(f"(kéo chưa nhận, thử lại: {n}/{i})", 2)
            raise RuntimeError(f"sau lần kéo {i} có {n} quan hệ: {name}")
    time.sleep(3)
    d.cap("Đủ 7 quan hệ một-nhiều", 3)
    time.sleep(4)
    d.end()
    d.rec_stop()
    d.save_marks(os.path.join(RAW, "am_mot_marks.json"))


# ---- Chặng 0 đến 4: đi qua bản mẫu giảng viên (B7_Mau_GiangVien.xlsx) bằng thao tác thật ----
TABS = dict(Dashboard=(166, 1032), Brief=(241, 1032), KPI_Cards=(311, 1032), Insight=(494, 1032), Doi_soat=(569, 1032),
            Ghi_chu_DAX=(645, 1032), Kiem_tra_KhoiDau=(889, 1032))  # tab sheet của file bản mẫu, đã đo trên ảnh chụp


def click_tab(name, wait=1.5):
    pyautogui.moveTo(*TABS[name], duration=0.8, tween=pyautogui.easeInOutQuad)
    pyautogui.click()
    time.sleep(wait)


def open_mau(d, name="B7_Mau.xlsx"):
    d.open_excel(fresh_copy(os.path.join(B7, "GiangVien", "B7_Mau_GiangVien.xlsx"), name))
    time.sleep(8)
    for _ in range(30):
        if d.xl.Ready:
            break
        time.sleep(1)
    d.sheet("Dashboard")
    d.xl.ActiveWindow.ScrollRow = 1
    d.xl.ActiveWindow.ScrollColumn = 1
    time.sleep(1)


def glide(d, cells, dur=1.0, pause=0.6):
    for c in cells:
        d.move(c, dur)
        time.sleep(pause)


def chang0(d):
    d.open_excel(fresh_copy(os.path.join(B7, "GiangVien", "B7_KhoiDau_DaCoMoHinh.xlsx"), "B7_DaCoMoHinh.xlsx"))
    time.sleep(8)
    d.sheet("Kiem_tra_KhoiDau")
    d.xl.Calculate()
    time.sleep(3)
    d.rec_start(); time.sleep(1.5)
    d.begin("chang0")
    d.cap("Sheet Kiem_tra_KhoiDau: cột Khớp? phải ✔ ở cả 15 dòng", 4)
    glide(d, ["C5", "D5", "E5", "C6", "D6", "E6"], dur=1.1, pause=0.8)
    d.cap("110.028 dòng · 5.733.508.000 VNĐ", 4)
    time.sleep(2)
    glide(d, ["E10", "E14", "E19"], dur=1.4, pause=1.0)
    d.cap("15/15 ✔", 3)
    time.sleep(3)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang0_marks.json"))


def chang1(d):
    open_mau(d)
    d.rec_start(); time.sleep(1.5)
    d.begin("chang1")
    click_tab("Brief"); d.sheet("Brief")
    d.cap("Sheet Brief: người xem · tần suất refresh · quyết định hỗ trợ", 4)
    glide(d, ["B4", "B5", "B6"], dur=1.0, pause=1.0)
    d.cap("4-5 câu hỏi, mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh", 5)
    glide(d, ["B10", "C10", "D10", "E10", "F10"], dur=1.0, pause=1.0)
    d.cap("Mục \"Dữ liệu chưa trả lời được\"", 4)
    glide(d, ["B16", "B17", "B18"], dur=1.0, pause=1.0)
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang1_marks.json"))


def chang2(d):
    open_mau(d)
    d.rec_start(); time.sleep(1.5)
    d.begin("chang2")
    click_tab("Ghi_chu_DAX"); d.sheet("Ghi_chu_DAX")
    d.cap("Sáu measure dẫn xuất viết từ năm measure cơ sở", 4)
    glide(d, ["A3", "A8", "A12", "A16", "A20", "A24"], dur=1.0, pause=1.2)
    click_tab("KPI_Cards"); d.sheet("KPI_Cards")
    d.cap("Sheet KPI_Cards: mỗi KPI một thẻ, tính tay so với measure", 4)
    glide(d, ["A5", "A8", "A11", "A14"], dur=1.0, pause=1.0)
    d.cap("Tháng 1/2025: 236.751.800 · 2.772 đơn · AOV 85.408 · GM 66,9%", 5)
    glide(d, ["H5", "H8", "I9", "H11"], dur=1.0, pause=1.0)
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang2_marks.json"))


def chang3(d):
    open_mau(d)
    d.rec_start(); time.sleep(1.5)
    d.begin("chang3")
    d.cap("Bố cục KPI → Trend → Detail", 4)
    pyautogui.moveTo(600, 300, duration=1.2); time.sleep(1.5)
    pyautogui.moveTo(600, 600, duration=1.2); time.sleep(1.5)
    d.cap("Slicer Chi nhánh: bấm biểu tượng xóa bộ lọc để xem toàn chuỗi", 4)
    pyautogui.moveTo(1641, 720, duration=1.2, tween=pyautogui.easeInOutQuad); time.sleep(0.5)
    pyautogui.click(); time.sleep(7)
    pyautogui.moveTo(180, 270, duration=1.0); time.sleep(0.5)
    d.cap("Tháng 1: Doanh thu 236.751.800 · 86,6% target ✘", 4)
    time.sleep(3)
    for label, x, txt in (("2", 1478, "Tháng 2: 105,4% ✔"), ("3", 1570, "Tháng 3: 97,9% ▲"), ("1", 1386, "Về tháng 1")):
        pyautogui.moveTo(x, 270, duration=1.0, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(7)
        d.cap(txt, 4)  # chú thích sau khi số đã cập nhật xong
        time.sleep(3.5)
    d.cap("Slicer lọc mọi visual: thẻ KPI và biểu đồ cùng đổi", 4)
    time.sleep(3)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang3_marks.json"))


def chang4(d):
    open_mau(d)
    d.rec_start(); time.sleep(1.5)
    d.begin("chang4")
    click_tab("Insight"); d.sheet("Insight")
    d.cap("Sheet Insight: mỗi câu chuyện đủ Situation · Complication · Resolution", 5)
    glide(d, ["C5", "D5", "E5", "G5"], dur=1.2, pause=1.4)
    d.cap("Con số có mốc so sánh, nguyên nhân đã kiểm chứng, đề xuất gửi đúng người", 5)
    glide(d, ["C6", "D6", "E6"], dur=1.2, pause=1.4)
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang4_marks.json"))


def prepare_data_folder():
    """Thư mục dữ liệu riêng cho demo: 12 file gốc, chưa có tháng 12."""
    dst = os.path.join(WORKDIR, "Du_lieu_Capstone")
    if os.path.exists(dst):
        try:
            shutil.rmtree(dst)
        except PermissionError:  # thư mục đang bị cửa sổ Explorer khóa: dùng tên khác
            dst = os.path.join(WORKDIR, "Du_lieu_Capstone_" + time.strftime("%H%M%S"))
    shutil.copytree(os.path.join(B7, "Du_lieu_Capstone"), dst)
    assert len(os.listdir(os.path.join(dst, "Sales"))) == 12
    return dst


def wait_rows(d, want, maxs=240):
    """Chờ Refresh xong: ô C5 của Doi_soat (CUBEVALUE) đổi sang số mong đợi."""
    ws = d.wb.Worksheets("Doi_soat")
    for _ in range(maxs // 3):
        time.sleep(3)
        try:
            d.xl.Calculate()
            if ws.Range("C5").Text == want:
                return True
        except Exception:
            pass
    return False


def chang5(d):
    folder = prepare_data_folder()
    d.open_excel(fresh_copy(os.path.join(B7, "GiangVien", "B7_KhoiDau_DaCoMoHinh.xlsx"), "B7_c5.xlsx"))
    time.sleep(8)
    d.wb.Queries("DataFolder").Formula = ('"' + folder + '\\" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]')
    d.wb.RefreshAll()
    assert wait_rows(d, "110,028"), "refresh nền chưa ra 110.028"
    ws = d.sheet("Doi_soat")
    d.xl.ActiveWindow.ScrollRow = 1
    d.rec_start(); time.sleep(1.5)
    d.begin("chang5_truoc")
    d.cap("Sheet Doi_soat: cột C đọc thẳng Data Model, sẽ đổi sau Refresh", 4)
    glide(d, ["C5", "C6"], dur=1.0, pause=0.8)
    d.cap("Bước 1: ghi số TRƯỚC Refresh vào cột D", 4)
    d.type_cell("D5", "110028")
    d.type_cell("D6", "5733508000")
    time.sleep(2)
    d.end()
    d.begin("chang5_file")
    d.cap("Bước 2-3: thả Sales_2025-12.csv vào Du_lieu_Capstone/Sales (12 file thành 13)", 5)
    subprocess.Popen(["explorer.exe", os.path.join(folder, "Sales")])
    ex = find_window("Sales", 20)
    place(ex)
    time.sleep(3)
    shutil.copy(os.path.join(B7, "GiangVien", "New_Month", "Sales_2025-12.csv"), os.path.join(folder, "Sales"))
    time.sleep(4)
    d.cap("Thư mục giờ có 13 file", 3)
    time.sleep(3)
    win32gui.PostMessage(ex, win32con.WM_CLOSE, 0, 0)
    time.sleep(1.5)
    to_front(d.xl.Hwnd)
    d.end()
    d.begin("chang5_refresh")
    d.cap("Bước 4: Data → Refresh All. Không mở Power Query Editor, không sửa bước nào", 5)
    pyautogui.moveTo(393, 64, duration=0.9, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(1.5)
    pyautogui.moveTo(459, 100, duration=0.9, tween=pyautogui.easeInOutQuad); time.sleep(0.6); pyautogui.click()
    d.fast(True)
    ok = wait_rows(d, "116,127")
    d.fast(False)
    assert ok, "Refresh chưa ra 116.127"
    time.sleep(2)
    pyautogui.moveTo(300, 600, duration=0.5)
    ws = d.sheet("Doi_soat")
    d.end()
    d.begin("chang5_sau")
    d.cap("Sau Refresh: 116.127 dòng · 6.071.589.500 VNĐ", 5)
    glide(d, ["C5", "C6"], dur=1.0, pause=1.0)
    d.cap("Bước 5: ghi số SAU Refresh vào cột E", 4)
    d.type_cell("E5", "116127")
    d.type_cell("E6", "6071589500")
    time.sleep(2)
    d.cap("Kiem_tra_KhoiDau: các dòng tổng không lọc tháng chuyển ✘, đúng như vậy vì đáp án là số trước tháng 12", 6)
    pyautogui.moveTo(367, 1032, duration=0.9); pyautogui.click(); time.sleep(5)
    pyautogui.moveTo(500, 400, duration=1.0); time.sleep(3)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "chang5_marks.json"))


# ---- Dựng B7_Mau_GiangVien từ B7_KhoiDau_DaCoMoHinh, từng pha (q1, q2...) trên file D:\B7_Demo\B7_Quay.xlsx ----
QUAY = os.path.join(WORKDIR, "B7_Quay.xlsx")
CALC_X = [265, 378, 497, 617, 735, 845, 953, 1063]  # tâm các cột lưới Calculation Area
CALC_Y = 925
TAB_X = dict(Sales=30, Target_2025=376)
MEASURES = [  # (tên, bảng, kiểu: n số nguyên · p phần trăm 1 chữ số, công thức DAX) theo thứ tự dạy; công thức lấy từ bản mẫu
    ('AOV', 'Sales', 'n', 'DIVIDE([Total Revenue], [Orders])'),
    ('GM %', 'Sales', 'p', 'DIVIDE([Total Revenue] - [Total COGS], [Total Revenue])'),
    ('Net GM %', 'Sales', 'p', 'DIVIDE([Total Revenue] - [Total COGS] - [Total Commission], [Total Revenue])'),
    ('Revenue PY', 'Sales', 'n', 'CALCULATE([Total Revenue], SAMEPERIODLASTYEAR(Calendar[Date]))'),
    ('Revenue YoY %', 'Sales', 'p', 'DIVIDE([Total Revenue] - [Revenue PY], [Revenue PY])'),
    ('Revenue LFL', 'Sales', 'n', 'CALCULATE([Total Revenue], tblBranch[Open_Date] < DATE(2025, 1, 1))'),
    ('Revenue LFL PY', 'Sales', 'n', 'CALCULATE([Revenue PY], tblBranch[Open_Date] < DATE(2025, 1, 1))'),
    ('Revenue LFL YoY %', 'Sales', 'p', 'DIVIDE([Revenue LFL] - [Revenue LFL PY], [Revenue LFL PY])'),
    ('Target Guard', 'Target_2025', 'n', 'IF(ISCROSSFILTERED(tblChannel[Channel_Code]) || ISCROSSFILTERED(tblProduct[SKU]) || ISCROSSFILTERED(tblCustomer[Customer_ID]), BLANK(), [Total Target])'),
    ('Revenue vs Target %', 'Sales', 'p', 'DIVIDE([Total Revenue], [Target Guard])'),
]


def q1_measures(d):
    d.open_excel(fresh_copy(os.path.join(B7, "GiangVien", "B7_KhoiDau_DaCoMoHinh.xlsx"), "B7_Quay.xlsx"))
    time.sleep(8)
    open_power_pivot(d)
    pyautogui.click(1037, 90); time.sleep(3)          # Data View
    pyautogui.click(1295, 90); time.sleep(2)          # bật Calculation Area
    d.rec_start(); time.sleep(1.5)
    d.begin("q1_measures")
    d.cap("Power Pivot → Calculation Area: gõ tên measure, dấu :=, rồi công thức DAX", 5)
    time.sleep(4)
    cur, used = "Sales", {"Sales": 0, "Target_2025": 0}
    for i, (name, table, kind, f) in enumerate(MEASURES):
        if table != cur:
            pyautogui.moveTo(TAB_X[table], 1035, duration=0.8); pyautogui.click(); time.sleep(2.5)
            if table == "Target_2025":
                pyautogui.click(1295, 90); time.sleep(1.5) if False else None
            cur = table
        x, y = CALC_X[used[table] % 8], CALC_Y + 21 * (used[table] // 8)
        used[table] += 1
        d.cap(f"Measure {i + 1}/10: {name}", 3)
        pyautogui.moveTo(x, y, duration=0.8, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(0.6)
        pyautogui.write(f"{name}:={f}", interval=0.05); time.sleep(1.0)
        pyautogui.press("enter"); time.sleep(2.0)
        for k in range(12):
            n = retry(lambda: d.wb.Model.ModelMeasures.Count)
            if n == 7 + i:
                break
            if k in (4, 8):
                pyautogui.press("enter")  # Enter đầu có thể bị gợi ý IntelliSense nuốt
            time.sleep(1)
        if n != 7 + i:
            ImageGrab.grab().save(os.path.join(RAW, "q1_loi.png"))
        assert n == 7 + i, f"sau {name} có {n} measure"
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q1_marks.json"))
    retry(lambda: d.wb.Save())  # file B7_Quay.xlsx là đầu vào của pha sau
    time.sleep(3)


FMT_CELLS = [("AOV", "Sales", 265, 925, "n"), ("GM %", "Sales", 378, 925, "p"), ("Net GM %", "Sales", 497, 925, "p"),
             ("Revenue PY", "Sales", 617, 925, "n"), ("Revenue YoY %", "Sales", 735, 925, "p"), ("Revenue LFL", "Sales", 845, 925, "n"),
             ("Revenue LFL PY", "Sales", 953, 925, "n"), ("Revenue LFL YoY %", "Sales", 1063, 925, "p"),
             ("Revenue vs Target %", "Sales", 265, 946, "p"), ("Target Guard", "Target_2025", 265, 925, "n")]
BTN = dict(pct=(591, 114), comma=(611, 114), dec_down=(657, 114))


def fmt_of(d, name):
    fi = retry(lambda: [x for x in d.wb.Model.ModelMeasures if x.Name == name][0].FormatInformation)
    return getattr(fi, "DecimalPlaces", None)


def q2_format(d):
    """Định dạng 10 measure và đánh dấu Calendar là Date Table, thao tác thật trong Power Pivot."""
    d.open_excel(QUAY); time.sleep(8)
    open_power_pivot(d)
    pyautogui.click(1037, 90); time.sleep(3)
    pyautogui.click(1295, 90); time.sleep(2)
    d.rec_start(); time.sleep(1.5)
    d.begin("q2_format")
    d.cap("Định dạng measure: chọn ô measure rồi dùng nhóm Formatting trên tab Home", 5)
    time.sleep(3)
    cur = "Sales"
    for name, table, x, y, kind in FMT_CELLS:
        if table != cur:
            pyautogui.moveTo(TAB_X[table], 1035, duration=0.8); pyautogui.click(); time.sleep(2.5)
            cur = table
        d.cap(f"{name}: " + ("phần trăm, 1 chữ số thập phân" if kind == "p" else "số, có dấu phân cách nghìn"), 3)
        pyautogui.moveTo(x, y, duration=0.8, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(1.0)
        if kind == "p":
            pyautogui.moveTo(*BTN["pct"], duration=0.6); pyautogui.click(); time.sleep(0.8)
            pyautogui.moveTo(*BTN["dec_down"], duration=0.5); pyautogui.click(); time.sleep(0.8)
        else:
            pyautogui.moveTo(*BTN["comma"], duration=0.6); pyautogui.click(); time.sleep(0.8)
            for _ in range(2):
                pyautogui.moveTo(*BTN["dec_down"], duration=0.4); pyautogui.click(); time.sleep(0.6)
        time.sleep(1.0)
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q2_marks.json"))
    for name, table, x, y, kind in FMT_CELLS:
        got = fmt_of(d, name)
        print("fmt", name, got, flush=True)
    retry(lambda: d.wb.Save()); time.sleep(3)


def q2b_datetable(d):
    d.open_excel(QUAY); time.sleep(8)
    open_power_pivot(d)
    pyautogui.click(1037, 90); time.sleep(3)
    d.rec_start(); time.sleep(1.5)
    d.begin("q2b_datetable")
    d.cap("Chọn bảng Calendar, rồi một ô trong cột Date", 4)
    pyautogui.moveTo(444, 1035, duration=0.9); pyautogui.click(); time.sleep(2.5)
    pyautogui.moveTo(80, 205, duration=0.8); pyautogui.click(); time.sleep(1.5)
    d.cap("Design → Mark as Date Table → Mark as Date Table", 5)
    pyautogui.moveTo(155, 43, duration=0.7); pyautogui.click(); time.sleep(2)
    pyautogui.moveTo(517, 100, duration=0.8); pyautogui.click(); time.sleep(1.5)
    pyautogui.moveTo(568, 138, duration=0.6); pyautogui.click(); time.sleep(2.5)
    d.cap("Chọn cột Date làm khóa của bảng ngày, bấm OK", 4)
    time.sleep(2)
    pyautogui.moveTo(1015, 690, duration=0.8); pyautogui.click(); time.sleep(3)
    d.cap("Calendar đã là Date Table: hàm thời gian như SAMEPERIODLASTYEAR chạy đúng", 5)
    time.sleep(4)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q2b_marks.json"))
    retry(lambda: d.wb.Save()); time.sleep(3)


def clip(text):
    """Đặt chữ (có dấu tiếng Việt) vào Clipboard để Ctrl+V như người thật dán."""
    import base64
    enc = base64.b64encode(("Set-Clipboard -Value @'\n" + text + "\n'@").encode("utf-16-le")).decode()
    subprocess.run(["powershell", "-NoProfile", "-EncodedCommand", enc], check=True, capture_output=True)


def paste_at(d, addr, text, dur=0.8):
    clip(text)
    d.move(addr, dur, click=True)
    time.sleep(0.4)
    pyautogui.hotkey("ctrl", "v")
    time.sleep(1.2)


def new_sheet(d, name):
    """Chèn sheet mới bằng Shift+F11, rồi Home → Format → Rename Sheet (Alt H O R)."""
    pyautogui.hotkey("shift", "f11"); time.sleep(2)  # chèn sheet mới (cũng là dấu + cạnh các tab)
    pyautogui.press("alt"); pyautogui.press("h"); pyautogui.press("o"); pyautogui.press("r"); time.sleep(0.8)
    pyautogui.write(name, interval=0.06); pyautogui.press("enter"); time.sleep(1.2)
    d.sheet(name)


def dismiss_security(wait=2.0):
    """Hộp Security Notice (dán nội dung có công thức, hoặc kết nối dữ liệu bị chặn): bấm Paste everything / Enable.
    File demo là file của chính mình nên chọn cho phép; học viên cũng gặp hai hộp này."""
    time.sleep(wait)
    for _ in range(4):
        if "Security Notice" not in win32gui.GetWindowText(win32gui.GetForegroundWindow()):
            break
        for pos in ((1015, 620), (910, 610)):  # Enable (kết nối dữ liệu) rồi Paste everything (dán)
            pyautogui.moveTo(*pos, duration=0.6); pyautogui.click(); time.sleep(2.0)
            if "Security Notice" not in win32gui.GetWindowText(win32gui.GetForegroundWindow()):
                break


def wait_ready(d):
    for _ in range(30):
        if d.xl.Ready:
            break
        time.sleep(1)


BRIEF_INFO = "BRIEF DASHBOARD HẠT VIỆT COFFEE\t\nNgười xem\tLan Phương, Giám đốc Vận hành, và Ban điều hành\nTần suất refresh\tHằng tháng, khi có file POS mới: thả file vào thư mục Sales rồi bấm Refresh All\nQuyết định hỗ trợ\tChi nhánh và kênh nào cần can thiệp; điều chỉnh target 2026"
BRIEF_Q = "#\tCâu hỏi\tChỉ số\tChiều\tThời gian\tMốc so sánh\n1\tDoanh thu tháng 11/2025 đạt bao nhiêu % target, so với tháng trước và cùng kỳ?\tTotal Revenue, Revenue vs Target %, Revenue YoY %\tToàn chuỗi\tTháng 11/2025\tTarget tháng, tháng 10/2025, tháng 11/2024"
BRIEF_GAP = "DỮ LIỆU CHƯA TRẢ LỜI ĐƯỢC\nGần hai phần ba dòng bán không có Customer_ID: chưa phân tích được khách quen và khách mới"


def q3_brief(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Huong_dan")
    d.rec_start(); time.sleep(1.5)
    d.begin("q3_brief")
    d.cap("Tạo sheet mới: Shift+F11 (hoặc dấu +), rồi Home → Format → Rename Sheet", 5)
    new_sheet(d, "Brief")
    d.cap("Brief gồm người xem, tần suất refresh, quyết định dashboard hỗ trợ", 5)
    paste_at(d, "A1", BRIEF_INFO)
    d.cap("Mỗi câu hỏi đủ chỉ số · chiều · thời gian · mốc so sánh", 5)
    paste_at(d, "A7", BRIEF_Q)
    d.cap("Thêm mục \"Dữ liệu chưa trả lời được\" (C1 Level 4)", 4)
    paste_at(d, "A11", BRIEF_GAP)
    time.sleep(2)
    d.xl.Columns("A:A").ColumnWidth = 22; d.xl.Columns("B:B").ColumnWidth = 60
    d.xl.Columns("C:F").ColumnWidth = 28; d.xl.Range("A1:F12").WrapText = True; d.xl.Rows("1:12").AutoFit()
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q3_marks.json"))
    retry(lambda: d.wb.Save()); time.sleep(3)


def q4_kpi(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Kiem_tra_KhoiDau")
    d.rec_start(); time.sleep(1.5)
    d.begin("q4_kpi")
    d.cap("Tạo sheet KPI_Cards, gõ tên measure ở cột A", 5)
    new_sheet(d, "KPI_Cards")
    measures = ["Total Revenue", "Orders", "AOV", "GM %", "Net GM %", "Revenue vs Target %"]
    d.move("A1", 0.6, click=True)
    pyautogui.write("KPI thang 1/2025", interval=0.05); pyautogui.press("enter")
    for m in measures:
        pyautogui.write(m, interval=0.05); pyautogui.press("enter"); time.sleep(0.3)
    d.cap("Công thức CUBEVALUE có sẵn ở Kiem_tra_KhoiDau: chọn ô C9, Ctrl+C", 5)
    pyautogui.hotkey("ctrl", "pagedown"); time.sleep(2); d._grid = {}  # sang sheet kế bên (Kiem_tra_KhoiDau)
    d.move("C9", 1.0, click=True); time.sleep(1.5)
    pyautogui.hotkey("ctrl", "c"); time.sleep(1.5)
    pyautogui.hotkey("ctrl", "pageup"); time.sleep(2); d._grid = {}  # quay lại KPI_Cards
    d.cap("Chọn B2:B7 rồi Ctrl+V: dán công thức vào cả sáu ô", 5)
    d.move("B2", 0.8, click=True); time.sleep(0.5)
    pyautogui.keyDown("shift")
    for _ in range(5):
        pyautogui.press("down"); time.sleep(0.15)
    pyautogui.keyUp("shift"); time.sleep(0.8)
    pyautogui.hotkey("ctrl", "v"); dismiss_security(3.0); time.sleep(3)
    d.cap("Đổi tên measure: bấm F2 trong ô, bôi đen Total Revenue, dán tên measure mới (Ctrl+V)", 6)
    for i, m in enumerate(measures[1:], start=3):
        clip(m)
        d.move(f"B{i}", 0.6, click=True); time.sleep(0.6)
        pyautogui.press("f2"); time.sleep(0.8)
        pyautogui.press("home"); time.sleep(0.3)
        for _ in range(48):
            pyautogui.press("right")
        pyautogui.keyDown("shift")
        for _ in range(len("Total Revenue")):
            pyautogui.press("right")
        pyautogui.keyUp("shift"); time.sleep(0.8)
        pyautogui.hotkey("ctrl", "v"); dismiss_security(1.5); time.sleep(1.0)
        pyautogui.moveTo(175, 99, duration=0.7); pyautogui.click(); dismiss_security(2.0); time.sleep(2.5)  # dấu ✔ trên thanh công thức: chốt công thức dù danh sách gợi ý đang mở
    retry(lambda: setattr(d.xl.Columns("A:A"), "ColumnWidth", 26)); retry(lambda: setattr(d.xl.Columns("B:B"), "ColumnWidth", 18))
    d.cap("Ba thẻ tỷ lệ: chọn B5:B7, Ctrl+Shift+5 (định dạng %), rồi Increase Decimal", 5)
    d._grid = {}; d.move("B5", 0.8, click=True); time.sleep(0.5)
    pyautogui.keyDown("shift"); pyautogui.press("down"); time.sleep(0.2); pyautogui.press("down"); pyautogui.keyUp("shift"); time.sleep(0.6)
    pyautogui.hotkey("ctrl", "shift", "5"); time.sleep(1.5)
    pyautogui.press("alt"); pyautogui.press("h"); pyautogui.press("0"); time.sleep(2)
    d.move("A9", 0.8, click=True); time.sleep(1.0)
    d.cap("So với số khóa tháng 1: 236.751.800 · 2.772 đơn · AOV 85.408 · GM 66,9% · 86,6% target", 6)
    time.sleep(5)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q4_marks.json"))
    for i in range(2, 8):
        print("B%d" % i, retry(lambda: d.wb.Worksheets("KPI_Cards").Range(f"B{i}").Text), flush=True)
    retry(lambda: d.wb.Save()); time.sleep(3)


def tick_field(query, d, cube, y_row=303):
    """Tìm field trong ô Search của PivotTable Fields rồi tick ô chọn đầu tiên; kiểm lại bằng COM, chưa nhận thì làm lại."""
    for attempt in range(3):
        pyautogui.click(1730, 246); time.sleep(0.8)
        pyautogui.hotkey("ctrl", "a"); pyautogui.write(query, interval=0.08); time.sleep(3.0)
        pyautogui.moveTo(1620, y_row, duration=0.7); pyautogui.click(); time.sleep(3.0)
        ok = retry(lambda: d.wb.ActiveSheet.PivotTables(1).CubeFields(cube).Orientation) != 0
        pyautogui.click(1730, 246); pyautogui.hotkey("ctrl", "a"); pyautogui.press("delete"); time.sleep(1.2)
        if ok:
            return
    raise RuntimeError("không tick được " + cube)


def q5_pivot(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Brief")
    d.rec_start(); time.sleep(1.5)
    d.begin("q5_pivot")
    d.cap("Sheet mới Pivot_Nguon: nơi đặt PivotTable làm nguồn cho biểu đồ", 5)
    new_sheet(d, "Pivot_Nguon"); wait_ready(d)
    d.cap("Insert → PivotTable → From Data Model (Alt N V D)", 5)
    pyautogui.moveTo(145, 64, duration=0.8); pyautogui.click(); time.sleep(1.5)
    pyautogui.moveTo(57, 100, duration=0.8); time.sleep(0.5)
    pyautogui.press("escape"); time.sleep(0.5)
    pyautogui.press("alt"); pyautogui.press("n"); pyautogui.press("v"); time.sleep(1.5); pyautogui.press("d"); time.sleep(3)
    d.cap("Chọn Existing Worksheet, ô A1, bấm OK", 4)
    time.sleep(2); pyautogui.press("enter"); time.sleep(8)
    d.cap("PivotTable Fields: gõ tên field vào ô Search rồi tick", 5)
    d.cap("Tick Thang (field số nên Excel đặt vào Columns)", 4); tick_field("Thang", d, "[Calendar].[Thang]")
    d.cap("Thang đang ở Columns: bấm mũi tên cạnh Thang → Move to Row Labels", 5)
    pyautogui.moveTo(1886, 666, duration=0.9); pyautogui.click(); time.sleep(1.5)
    ImageGrab.grab().save(os.path.join(RAW, "q5_menu.png"))
    pyautogui.moveTo(1823, 806, duration=0.8); pyautogui.click(); time.sleep(3)
    pt = retry(lambda: d.wb.ActiveSheet.PivotTables(1))
    if retry(lambda: pt.RowFields.Count) == 0:
        raise RuntimeError("Move to Row Labels chưa nhận")
    d.cap("Values: Total Revenue (measure đã gõ ở Power Pivot)", 4); tick_field("Total Rev", d, "[Measures].[Total Revenue]")
    d.cap("Values: Total Target", 4); tick_field("Total Targ", d, "[Measures].[Total Target]")
    time.sleep(2)
    d.cap("Tháng 1: 236.751.800 doanh thu, target 273.400.000", 5)
    time.sleep(4)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q5_marks.json"))
    print("A3:C5", [retry(lambda: d.wb.ActiveSheet.Range(a).Text) for a in ("A3", "B3", "C3", "A4", "B4", "C4")], flush=True)
    retry(lambda: d.wb.Save()); time.sleep(3)


def insert_slicer_dialog(d, all_tab=False, tick=None):
    """PivotTable Analyze → Insert Slicer; tick = (x, y) của ô cần tick trong hộp thoại."""
    pyautogui.moveTo(953, 64, duration=0.7); pyautogui.click(); time.sleep(2)
    pyautogui.moveTo(564, 100, duration=0.8); pyautogui.click(); time.sleep(4)
    if all_tab:
        pyautogui.moveTo(650, 328, duration=0.6); pyautogui.click(); time.sleep(2)
        for y in (371, 402, 433):  # gập Calendar, Sales, Target_2025 để thấy bảng tblBranch
            pyautogui.moveTo(620, y, duration=0.5); pyautogui.click(); time.sleep(1.2)
    pyautogui.moveTo(*tick, duration=0.8); pyautogui.click(); time.sleep(1.2)
    pyautogui.moveTo(693, 695, duration=0.7); pyautogui.click(); time.sleep(4)   # OK


def q6_chart_slicer(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Pivot_Nguon"); wait_ready(d); d._grid = {}
    d.rec_start(); time.sleep(1.5)
    d.begin("q6_chart_slicer")
    d.cap("Chọn một ô trong PivotTable, Insert → PivotChart → OK", 5)
    d.move("B4", 0.8, click=True); time.sleep(1.5)
    pyautogui.moveTo(145, 64, duration=0.7); pyautogui.click(); time.sleep(1.5)
    pyautogui.moveTo(901, 100, duration=0.9); pyautogui.click(); time.sleep(3)
    pyautogui.press("enter"); time.sleep(5)
    d.cap("PivotChart doanh thu và target theo tháng", 4); time.sleep(3)
    d.cap("Click vào PivotTable, PivotTable Analyze → Insert Slicer → tick Thang", 5)
    d._grid = {}; d.move("B4", 0.8, click=True); time.sleep(1.2)
    insert_slicer_dialog(d, tick=(655, 461))
    d.cap("Slicer thứ hai: Insert Slicer → tab All → tblBranch → Branch_Name", 6)
    d._grid = {}; d.move("A1", 0.8, click=True); time.sleep(1.2)
    d.move("B4", 0.6, click=True); time.sleep(1.2)
    insert_slicer_dialog(d, all_tab=True, tick=(654, 529))
    time.sleep(3)
    n = retry(lambda: d.wb.SlicerCaches.Count)
    d.cap(f"Có {n} Slicer: bấm chọn tháng hoặc chi nhánh thì PivotTable và biểu đồ cùng đổi", 6)
    time.sleep(4)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q6_marks.json"))
    print("slicer caches", n, "charts", retry(lambda: d.wb.ActiveSheet.ChartObjects().Count), flush=True)
    retry(lambda: d.wb.Save()); time.sleep(3)


def slicer_boxes(d):
    """Vị trí pixel (trái, trên, phải, dưới) của từng Slicer trên màn hình, đọc từ COM."""
    aw = d.xl.ActiveWindow
    out = {}
    for sc in d.wb.SlicerCaches:
        for sl in sc.Slicers:
            sh = sl.Shape
            l, t, w, h = sh.Left, sh.Top, sh.Width, sh.Height
            out[sl.Name] = (aw.PointsToScreenPixelsX(l), aw.PointsToScreenPixelsY(t), aw.PointsToScreenPixelsX(l + w), aw.PointsToScreenPixelsY(t + h))
    return out


def q7_layout(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Pivot_Nguon"); wait_ready(d)
    d.xl.ActiveWindow.ScrollRow = 1; d.xl.ActiveWindow.ScrollColumn = 1
    d.rec_start(); time.sleep(1.5)
    d.begin("q7_layout")
    d.cap("Hai Slicer đang chồng lên biểu đồ: bấm chọn Slicer, giữ phím mũi tên để dời", 6)
    pyautogui.moveTo(760, 464, duration=0.9); pyautogui.click(); time.sleep(1.5)        # chọn Slicer Branch_Name (nằm trên)
    for _ in range(100):
        pyautogui.press("right")
    time.sleep(1.5)
    d.cap("Dời tiếp Slicer Thang ra khỏi biểu đồ", 4)
    pyautogui.moveTo(760, 464, duration=0.9); pyautogui.click(); time.sleep(1.5)        # Slicer Thang lộ ra ở chỗ cũ
    for _ in range(55):
        pyautogui.press("right")
    time.sleep(2)
    d.cap("Bấm tháng 3 trong Slicer Thang: PivotTable và biểu đồ chỉ còn tháng 3", 5)
    pyautogui.moveTo(1214, 550, duration=1.0, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(6)
    d.cap("Bấm thêm một chi nhánh trong Slicer Branch_Name", 5)
    pyautogui.moveTo(1563, 494, duration=1.0, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(6)
    d.cap("Biểu tượng bộ lọc có dấu x ở góc Slicer: bấm để xóa bộ lọc", 5)
    pyautogui.moveTo(1650, 464, duration=1.0); pyautogui.click(); time.sleep(4)
    pyautogui.moveTo(1301, 464, duration=1.0); pyautogui.click(); time.sleep(5)
    ImageGrab.grab().save(os.path.join(RAW, "q7_layout.png"))
    time.sleep(2)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q7_marks.json"))
    retry(lambda: d.wb.Save()); time.sleep(3)


INSIGHT_HEAD = "Câu chuyện\tSituation (con số có mốc so sánh)\tComplication (nguyên nhân đã kiểm chứng)\tResolution (đề xuất, gửi ai)"
INSIGHT_1 = ("#1 Kênh giao hàng tăng nhanh, hoa hồng kéo biên xuống\t"
             "Tỷ trọng doanh thu kênh giao hàng (GrabFood, ShopeeFood) tăng từ 11,8% (tháng 1/2025) lên 34,0% (tháng 11/2025).\t"
             "GM % trước hoa hồng tăng từ 66,9% lên 69,0%, nhưng Net GM % giảm từ 64,0% xuống 60,8%, vì hoa hồng 22% đến 25% chỉ đánh vào kênh giao hàng.\t"
             "Gửi Giám đốc Vận hành và Ban điều hành: đàm phán hoa hồng, giá menu riêng cho app, giới hạn voucher; theo dõi biên sau hoa hồng chứ không chỉ doanh thu.")
OUT_FINAL = os.path.join(B7, "GiangVien", "B7_Mau_GiangVien_Quay.xlsx")


def q8_insight(d):
    d.open_excel(QUAY); time.sleep(8); wait_ready(d)
    d.sheet("Pivot_Nguon"); wait_ready(d)
    d.rec_start(); time.sleep(1.5)
    d.begin("q8_insight")
    d.cap("Sheet Insight: mỗi câu chuyện đủ Situation · Complication · Resolution", 5)
    new_sheet(d, "Insight"); wait_ready(d)
    d.cap("Hàng tiêu đề: S (con số có mốc so sánh), C (nguyên nhân đã kiểm chứng), R (đề xuất gửi đúng người)", 6)
    paste_at(d, "A1", INSIGHT_HEAD)
    d.cap("Một câu chuyện mẫu: kênh giao hàng tăng nhanh, hoa hồng kéo biên xuống", 6)
    paste_at(d, "A2", INSIGHT_1)
    retry(lambda: setattr(d.xl.Columns("A:D"), "ColumnWidth", 48)); retry(lambda: setattr(d.xl.Range("A1:D2"), "WrapText", True)); retry(lambda: d.xl.Rows("1:2").AutoFit())
    d._grid = {}
    d.cap("Phép thử: đọc xong, hỏi \"vậy thì sao?\" — nếu chỉ lặp lại con số thì chưa phải insight", 6)
    time.sleep(6)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q8_marks.json"))
    retry(lambda: d.xl.Range("A1").Select())
    retry(lambda: d.wb.Save()); time.sleep(3)


def q9_refresh(d):
    """Bài kiểm tra Refresh trên bản đã dựng: lưu bản đầu ra TRƯỚC khi thả file tháng 12, rồi thử trên bản sao."""
    folder = prepare_data_folder()
    src = fresh_copy(QUAY, "B7_Quay_refresh.xlsx")
    shutil.copy(QUAY, OUT_FINAL)  # bản đầu ra: trạng thái sau q8, chưa Refresh tháng 12
    d.open_excel(src); time.sleep(8)
    d.wb.Queries("DataFolder").Formula = ('"' + folder + '\\\\" meta [IsParameterQuery = true, Type = "Text", IsParameterQueryRequired = true]')
    d.wb.RefreshAll()
    assert wait_rows(d, "110,028"), "refresh nền chưa ra 110.028"
    d.sheet("Doi_soat")
    d.xl.ActiveWindow.ScrollRow = 1
    d.rec_start(); time.sleep(1.5)
    d.begin("q9_truoc")
    d.cap("Sheet Doi_soat: cột C đọc thẳng Data Model, sẽ đổi sau Refresh", 4)
    glide(d, ["C5", "C6"], dur=1.0, pause=0.8)
    d.cap("Bước 1: ghi số TRƯỚC Refresh vào cột D", 4)
    d.type_cell("D5", "110028")
    d.type_cell("D6", "5733508000")
    time.sleep(2)
    d.end()
    d.begin("q9_file")
    d.cap("Bước 2-3: thả Sales_2025-12.csv vào Du_lieu_Capstone/Sales (12 file thành 13)", 5)
    subprocess.Popen(["explorer.exe", os.path.join(folder, "Sales")])
    ex = find_window("Sales", 20)
    place(ex)
    time.sleep(3)
    shutil.copy(os.path.join(B7, "GiangVien", "New_Month", "Sales_2025-12.csv"), os.path.join(folder, "Sales"))
    time.sleep(4)
    d.cap("Thư mục giờ có 13 file", 3)
    time.sleep(3)
    win32gui.PostMessage(ex, win32con.WM_CLOSE, 0, 0)
    time.sleep(1.5)
    to_front(d.hwnd)
    d.end()
    d.begin("q9_refresh")
    d.cap("Bước 4: Data → Refresh All. Không mở Power Query Editor, không sửa bước nào", 5)
    pyautogui.moveTo(393, 64, duration=0.9, tween=pyautogui.easeInOutQuad); pyautogui.click(); time.sleep(1.5)
    pyautogui.moveTo(459, 100, duration=0.9, tween=pyautogui.easeInOutQuad); time.sleep(0.6); pyautogui.click()
    d.fast(True)
    ok = wait_rows(d, "116,127")
    d.fast(False)
    assert ok, "Refresh chưa ra 116.127"
    time.sleep(2)
    d._grid = {}
    d.sheet("Doi_soat")
    d.end()
    d.begin("q9_sau")
    d.cap("Sau Refresh: 116.127 dòng · 6.071.589.500 VNĐ", 5)
    glide(d, ["C5", "C6"], dur=1.0, pause=1.0)
    d.cap("Bước 5: ghi số SAU Refresh vào cột E", 4)
    d.type_cell("E5", "116127")
    d.type_cell("E6", "6071589500")
    time.sleep(3)
    d.end(); d.rec_stop(); d.save_marks(os.path.join(RAW, "q9_marks.json"))
    print("C5", retry(lambda: d.wb.Worksheets("Doi_soat").Range("C5").Text), "C6", retry(lambda: d.wb.Worksheets("Doi_soat").Range("C6").Text), flush=True)


if __name__ == "__main__":
    chang = sys.argv[1]
    d = Demo(os.path.join(RAW, chang + ".mp4"))
    try:
        globals()[chang](d)
    finally:
        try:
            if d.ffmpeg and d.ffmpeg.poll() is None:
                d.rec_stop()
        except Exception:
            pass
        d.quit()
