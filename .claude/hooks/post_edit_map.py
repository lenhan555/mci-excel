"""PostToolUse (Edit/Write/Bash): sau khi sửa edit_map.json chạy lint_edit_map.py; có lỗi thì báo lại cho agent sửa."""
import subprocess, sys
from _common import load, video_dirs, block

def main():
    ti = load().get("tool_input") or {}
    fp = (ti.get("file_path") or "").replace("\\", "/")
    cmd = ti.get("command") or ""
    touched = fp.endswith("edit_map.json") or ("edit_map.json" in cmd and any(k in cmd for k in ("sed -i", "ghi_dialog", "json.dump", "write_text")))
    if not touched:
        return
    for d in video_dirs():
        lint, em = d / "Script/lint_edit_map.py", d / "Script/edit_map.json"
        if not (lint.exists() and em.exists()):
            continue
        r = subprocess.run([sys.executable, str(lint), str(em)], capture_output=True, text=True, encoding="utf-8")
        if r.returncode:
            block(f"edit_map.json ({d.parent.parent.name}) không qua lint:\n{r.stdout}{r.stderr}Sửa rồi chạy lại.")

try:
    main()
except SystemExit:
    raise
except Exception as e:
    print(f"[post_edit_map] bỏ qua: {e}", file=sys.stderr)
