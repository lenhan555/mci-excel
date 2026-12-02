"""Hạ tầng quay demo Excel thật cho video B7 (CHỈ WINDOWS, cần Excel 365 + ffmpeg + pywin32 + pyautogui).

Quay một lượt cả buổi bằng ffmpeg gdigrab; mỗi beat ghi mốc thời gian để build_video_b7.py cắt ra
và ghép giọng đọc. Excel chạy bằng DispatchEx (instance riêng, không đụng Excel đang mở của người dùng).
"""
import glob, json, os, subprocess, sys, time
import win32api, win32clipboard, win32com.client as w, win32con, win32gui
import pyautogui

pyautogui.FAILSAFE = True  # đẩy chuột vào góc trên trái để dừng khẩn cấp
pyautogui.PAUSE = 0.02

FF = glob.glob(os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WinGet\Packages\Gyan.FFmpeg*\ffmpeg-*\bin\ffmpeg.exe"))[0]
SCREEN_W, SCREEN_H = 1920, 1080


def retry(f, n=15, wait=2):
    """Data Model hay trả 'Call was rejected' hoặc 0x800AC472 khi đang bận: thử lại."""
    for i in range(n):
        try:
            return f()
        except Exception:
            if i == n - 1:
                raise
            time.sleep(wait)


def to_front(hwnd):
    win32api.keybd_event(0x12, 0, 0, 0)  # Alt: để Windows cho phép đổi cửa sổ nền
    try:
        win32gui.SetForegroundWindow(hwnd)
    finally:
        win32api.keybd_event(0x12, 0, 2, 0)
    time.sleep(0.4)


def place(hwnd):
    win32gui.ShowWindow(hwnd, win32con.SW_RESTORE)
    win32gui.SetWindowPos(hwnd, win32con.HWND_TOP, 0, 0, SCREEN_W, SCREEN_H, 0)
    to_front(hwnd)


def put_clipboard(text):
    win32clipboard.OpenClipboard()
    try:
        win32clipboard.EmptyClipboard()
        win32clipboard.SetClipboardData(win32con.CF_UNICODETEXT, text)
    finally:
        win32clipboard.CloseClipboard()


class Demo:
    def __init__(self, raw_path):
        self.raw, self.marks, self.beat, self.t0, self.ffmpeg = raw_path, [], None, None, None
        self.xl = self.wb = None
        self._grid = {}

    # ---- quay ----
    def rec_start(self):
        self.ffmpeg = subprocess.Popen(
            [FF, "-y", "-loglevel", "error", "-f", "gdigrab", "-framerate", "30", "-draw_mouse", "1",
             "-offset_x", "0", "-offset_y", "0", "-video_size", f"{SCREEN_W}x{SCREEN_H}", "-i", "desktop",
             "-c:v", "libx264", "-preset", "veryfast", "-crf", "20", "-pix_fmt", "yuv420p", self.raw],
            stdin=subprocess.PIPE)
        self.t0 = time.time() + 0.5  # ffmpeg cần ~0,5 s để ra khung đầu

    def rec_stop(self):
        self.ffmpeg.stdin.write(b"q"); self.ffmpeg.stdin.flush(); self.ffmpeg.wait(timeout=60)

    def now(self):
        return time.time() - self.t0

    def begin(self, beat_id):
        self.beat = dict(id=beat_id, start=self.now(), caps=[], fast=[])
        self.marks.append(self.beat)
        print("beat", beat_id, flush=True)

    def end(self):
        self.beat["end"] = self.now()

    def cap(self, text, dur=3.0):
        """Chú thích hiện ở chân khung từ lúc này, dur giây (build_video_b7 vẽ lên)."""
        self.beat["caps"].append(dict(t=self.now(), dur=dur, text=text))

    def fast(self, start):
        """Đánh dấu đoạn chờ (Refresh...) để dựng tua nhanh."""
        if start:
            self._fs = self.now()
        else:
            self.beat["fast"].append([self._fs, self.now()])

    def save_marks(self, path):
        json.dump(dict(marks=self.marks, total=self.now()), open(path, "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    # ---- Excel ----
    def open_excel(self, path):
        self.xl = w.DispatchEx("Excel.Application")
        self.xl.Visible = True
        self.xl.DisplayAlerts = False
        self.wb = self.xl.Workbooks.Open(path)
        time.sleep(3)
        self.hwnd = self.xl.Hwnd
        place(self.hwnd)
        self.xl.ActiveWindow.Zoom = 100
        self.xl.FormulaBarHeight = 1

    def sheet(self, name):
        ws = self.wb.Worksheets(name)
        ws.Activate()
        self._grid = {}
        time.sleep(0.6)
        return ws

    def _scan(self):
        """RangeFromPoint là hàm ngược đáng tin: quét một lần để biết cột/dòng nằm ở pixel nào."""
        aw, cols, rows = self.xl.ActiveWindow, {}, {}
        for x in range(20, SCREEN_W - 40, 3):
            try:
                c = aw.RangeFromPoint(x, 300).Column
                cols.setdefault(c, [x, x])[1] = x
            except Exception:
                pass
        for y in range(140, SCREEN_H - 90, 3):
            try:
                r = aw.RangeFromPoint(200, y).Row
                rows.setdefault(r, [y, y])[1] = y
            except Exception:
                pass
        self._grid = dict(cols=cols, rows=rows)

    def px(self, addr):
        if not self._grid:
            retry(lambda: self.xl.ActiveWindow.Zoom, n=60, wait=1)  # đợi Excel hết bận tính CUBEVALUE
            time.sleep(1.0)
            self._scan()
        r = retry(lambda: self.wb.ActiveSheet.Range(addr), n=60, wait=1)
        c, rw = self._grid["cols"].get(r.Column), self._grid["rows"].get(r.Row)
        if not c or not rw:
            raise ValueError(f"{addr} không nằm trong khung nhìn")
        return (c[0] + c[1]) // 2, (rw[0] + rw[1]) // 2

    def move(self, addr, dur=0.9, click=False):
        assert win32gui.GetForegroundWindow() == self.hwnd, "Excel không còn ở trên cùng, dừng để không bấm nhầm"
        x, y = self.px(addr)
        pyautogui.moveTo(x, y, duration=dur, tween=pyautogui.easeInOutQuad)
        if click:
            pyautogui.click()

    def type_cell(self, addr, text, dur=0.7):
        """Bấm vào ô rồi dán chữ (gõ tiếng Việt qua clipboard) và Enter."""
        self.move(addr, dur, click=True)
        if text.isascii():
            pyautogui.write(text, interval=0.06)
        else:
            put_clipboard(text)
            pyautogui.hotkey("ctrl", "v")
        time.sleep(0.2)
        pyautogui.press("enter")
        time.sleep(0.3)

    def quit(self):
        try:
            self.wb.Saved = True
        except Exception:
            pass
        retry(lambda: self.xl.Quit())
