"""Tiện ích dùng chung cho hook team video. Hook luôn 'fail open': lỗi bất ngờ thì cho qua, không làm kẹt phiên."""
import json, sys, pathlib

for _s in (sys.stdout, sys.stderr):                          # Windows mặc định cp1252, tiếng Việt sẽ lỗi mã hóa
    try:
        _s.reconfigure(encoding="utf-8")
    except Exception:
        pass

ROOT = pathlib.Path(__file__).resolve().parents[2]          # thư mục gốc dự án (có .claude/)

def load():
    try:
        return json.loads(sys.stdin.read() or "{}")
    except Exception:
        return {}

def video_dirs():
    return sorted(ROOT.glob("1_Sessions/*/Homework/Video_mau"))

def block(msg):
    print(msg, file=sys.stderr)
    sys.exit(2)
