"""PostToolUse (Edit/Write/Bash): loi_doc.txt phải giữ dòng kết thúc LF (CRLF làm hỏng việc tách id|lời đọc|phụ đề)."""
import sys
from _common import load, video_dirs, block

def main():
    ti = load().get("tool_input") or {}
    fp = (ti.get("file_path") or "").replace("\\", "/")
    cmd = ti.get("command") or ""
    if not (fp.endswith("loi_doc.txt") or "loi_doc.txt" in cmd):
        return
    bad = [str(d / "Script/loi_doc.txt") for d in video_dirs()
           if (d / "Script/loi_doc.txt").exists() and b"\r\n" in (d / "Script/loi_doc.txt").read_bytes()]
    if bad:
        block("loi_doc.txt đang có CRLF: " + "; ".join(bad) + "\nĐổi lại LF: sed -i 's/\r$//' <file> (ghi bằng Python thì mở với newline='').")

try:
    main()
except SystemExit:
    raise
except Exception as e:
    print(f"[post_loi_doc] bỏ qua: {e}", file=sys.stderr)
