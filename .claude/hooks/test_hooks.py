"""Tự kiểm các hook team video: python .claude/hooks/test_hooks.py  (thoát 1 nếu có ca sai).
Chạy hook như harness: JSON qua stdin, so mã thoát (2 = chặn). Ca 'chạy quay' phụ thuộc trạng thái thật:
Excel đang mở hoặc Raw/ còn clip → 2, ngược lại 0; ca đó chỉ in ra, không tính đạt/trượt."""
import json, os, pathlib, subprocess, sys

sys.stdout.reconfigure(encoding="utf-8")
H = pathlib.Path(__file__).parent
BS = chr(92)

def run(script, payload):
    r = subprocess.run([sys.executable, str(H / script)], input=json.dumps(payload), capture_output=True, text=True, encoding="utf-8",
                       env={k: v for k, v in os.environ.items() if k not in ("PYTHONIOENCODING", "PYTHONUTF8")})
    return r.returncode, r.stderr.strip()

vm = "L:" + BS + "OneDrive" + BS + "MCI Excel" + BS + "1_Sessions" + BS + "B1_Nen_tang_Excel_Du_lieu" + BS + "Homework" + BS + "Video_mau"
cases = [
    ("pre_quay.py", {"tool_input": {"command": "cat Script/chay_quay.ps1"}}, 0, "chỉ đọc file"),
    ("pre_quay.py", {"tool_input": {"command": "grep Say nhap_tat_ca.log"}}, 0, "grep log"),
    ("post_edit_map.py", {"tool_input": {"file_path": vm + BS + "Script" + BS + "edit_map.json"}}, 0, "edit_map sạch"),
    ("post_edit_map.py", {"tool_input": {"file_path": "readme.md"}}, 0, "file khác"),
    ("post_loi_doc.py", {"tool_input": {"file_path": vm + BS + "Script" + BS + "loi_doc.txt"}}, 0, "loi_doc LF"),
    ("kiem_audio.py", {"tool_input": {"command": "python Script/tao_giong_v6.py --root ."}}, 0, "tạo giọng xong, đủ wav"),
    ("kiem_audio.py", {"tool_input": {"command": "python Script/tao_giong_v6.py", "run_in_background": True}}, 0, "chạy nền: bỏ qua"),
    ("subagent_stop_qa.py", {"agent_type": "frame-qa", "last_assistant_message": "Xong rồi"}, 2, "thiếu KẾT QUẢ"),
    ("subagent_stop_qa.py", {"agent_type": "frame-qa", "last_assistant_message": "CLIP: n3  KẾT QUẢ: SẠCH"}, 0, "đủ KẾT QUẢ"),
    ("subagent_stop_qa.py", {"agent_type": "frame-qa", "stop_hook_active": True, "last_assistant_message": "x"}, 0, "đã chặn một lần"),
    ("subagent_stop_qa.py", {"agent_type": "Explore", "last_assistant_message": "x"}, 0, "agent khác"),
]
bad = 0
for script, payload, want, name in cases:
    got, err = run(script, payload)
    ok = got == want
    bad += not ok
    print(("ĐẠT " if ok else "TRƯỢT"), f"{script}: {name} (mong {want}, được {got})", "" if ok else err[:120])

# ca phụ thuộc trạng thái: chạy quay
cmd = "Start-Process powershell -ArgumentList '-File','" + vm + BS + "Script" + BS + "chay_quay.ps1'"
got, err = run("pre_quay.py", {"tool_input": {"command": cmd}})
print(f"INFO pre_quay.py: chạy quay → {got} {err[:140]}")
sys.exit(1 if bad else 0)
