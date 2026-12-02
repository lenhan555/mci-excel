"""SubagentStop: script-reviewer và frame-qa phải trả báo cáo có dòng 'KẾT QUẢ:' trước khi kết thúc.
Fail open: thiếu trường hoặc không đọc được thì cho qua; không chặn lại lần thứ hai (stop_hook_active)."""
import json, sys
from _common import load, block

def last_text(d):
    t = d.get("last_assistant_message")
    if isinstance(t, str) and t:
        return t
    p = d.get("agent_transcript_path") or d.get("transcript_path")
    if not p:
        return None
    last = None
    for line in open(p, encoding="utf-8"):
        try:
            m = json.loads(line)
        except Exception:
            continue
        if (m.get("message") or m).get("role") == "assistant":
            c = (m.get("message") or m).get("content")
            last = c if isinstance(c, str) else " ".join(b.get("text", "") for b in c or [] if isinstance(b, dict))
    return last

try:
    d = load()
    if d.get("stop_hook_active"):
        sys.exit(0)
    if d.get("agent_type") in ("script-reviewer", "frame-qa"):
        t = last_text(d)
        if t is not None and "KẾT QUẢ:" not in t:
            block("Báo cáo thiếu dòng 'KẾT QUẢ: …' theo đúng định dạng trong file agent. Trả lại đúng định dạng.")
except SystemExit:
    raise
except Exception as e:
    print(f"[subagent_stop_qa] bỏ qua: {e}", file=sys.stderr)
