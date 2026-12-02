"""PreToolUse (Bash/PowerShell): chặn chạy quay clip khi Excel đang mở hoặc Raw/ còn clip cũ chưa lưu vào Raw_cu/."""
import re, subprocess, sys
from _common import load, video_dirs, block

RUN = re.compile(r"(?i)(-File\W.*chay_quay|Start-Process.*chay_quay|&\s*[\"'].*chay_quay\.ps1|\.[\\/]chay_quay|nhap_tat_ca\.ps1)")

def main():
    cmd = (load().get("tool_input") or {}).get("command", "")
    if not RUN.search(cmd):
        return                                              # chỉ đọc/nhắc tới file, không chạy: cho qua
    out = subprocess.run(["tasklist", "/FI", "IMAGENAME eq EXCEL.EXE", "/NH"], capture_output=True, text=True).stdout
    if "EXCEL.EXE" in out.upper():
        block("CHẶN quay: Excel đang mở. Nhờ người dùng lưu và đóng Excel hẳn rồi chạy lại.")
    norm = cmd.replace("\\", "/")
    dirs = [d for d in video_dirs() if d.parent.parent.name in norm] or video_dirs()
    for d in dirs:
        old = sorted(p.name for p in (d / "Raw").glob("n[0-9]*_*"))
        if old:
            block(f"CHẶN quay: {d.parent.parent.name}/Homework/Video_mau/Raw còn {len(old)} file clip cũ ({old[0]}…). "
                  "Chuyển vào Raw_cu/v<k> trước (không xóa), rồi chạy lại.")

try:
    main()
except SystemExit:
    raise
except Exception as e:
    print(f"[pre_quay] bỏ qua: {e}", file=sys.stderr)
