"""Kiểm giọng đọc: mỗi id trong loi_doc.txt phải có Audio/<id>.wav, không rỗng.

Hai cách dùng:
  python kiem_audio.py <thư_mục_Video_mau>   # chạy tay, in kết quả, thoát 1 nếu thiếu
  hook PostToolUse (Bash/PowerShell, stdin JSON): tự chạy sau lệnh tao_giong chạy xong (bỏ qua lệnh chạy nền,
  vì lúc đó giọng chưa tạo xong; với lệnh nền, chạy tay khi có thông báo hoàn tất).
Không đo âm lượng ở đây (tao_giong.py đã chuẩn hóa --lufs); muốn đo thì ffmpeg ebur128.
"""
import pathlib, re, sys
from _common import load, video_dirs, block

def check(vm):
    ids = [l.split("|", 1)[0].strip() for l in (vm / "Script/loi_doc.txt").read_text(encoding="utf-8").splitlines() if "|" in l]
    miss = [i for i in ids if not (vm / "Audio" / f"{i}.wav").exists() or (vm / "Audio" / f"{i}.wav").stat().st_size < 1000]
    return len(ids), miss

if len(sys.argv) > 1:
    n, miss = check(pathlib.Path(sys.argv[1]))
    print(f"{n} id, thiếu/rỗng {len(miss)}: {' '.join(miss) or '-'}")
    sys.exit(1 if miss else 0)

try:
    ti = load().get("tool_input") or {}
    cmd = ti.get("command") or ""
    if "tao_giong" in cmd and not ti.get("run_in_background") and re.search(r"(?i)\bpython\b|\.ps1", cmd):
        for d in video_dirs():
            n, miss = check(d)
            if miss:
                block(f"Giọng chưa đủ ({d.parent.parent.name}): thiếu/rỗng {len(miss)}/{n} đoạn: {' '.join(miss)}")
except SystemExit:
    raise
except Exception as e:
    print(f"[kiem_audio] bỏ qua: {e}", file=sys.stderr)
