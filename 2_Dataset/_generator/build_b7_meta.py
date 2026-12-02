"""Gộp số liệu B7 cho infographic/handout: build_capstone_meta.json (gen_capstone.py) + build_b7_khoidau_meta.json → build_b7_meta.json.
    python build_b7_meta.py
Thêm các tỷ lệ tháng 1/2025 tính từ meta (không gõ tay): khóa t1.aov, t1.gm, t1.net, t1.vs_target.
"""
import json, os
G = os.path.dirname(os.path.abspath(__file__))
M = json.load(open(f"{G}/build_capstone_meta.json", encoding="utf-8"))
K = json.load(open(f"{G}/build_b7_khoidau_meta.json", encoding="utf-8"))
t = K["t1"]
K["t1"] = {**t, "aov": t["rev"] / t["orders"], "gm": (t["rev"] - t["cogs"]) / t["rev"],
           "net": (t["rev"] - t["cogs"] - t["com"]) / t["rev"], "vs_target": t["rev"] / K["target_t1"]}
M["kd"] = K
M["storm"] = {k.replace("-", "_").lower(): v for k, v in M["story2_storm"].items() if isinstance(v, dict)}   # khóa không có dấu "-" để HTML dùng được
M["after_dec_rows"] = M["checks"]["total_rows_after_dec"]
M["after_dec_rev"] = M["checks"]["total_rev_students"] + M["checks"]["dec_rev"]
json.dump(M, open(f"{G}/build_b7_meta.json", "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("ok", round(K["t1"]["aov"]), round(K["t1"]["gm"], 4), round(K["t1"]["net"], 4), round(K["t1"]["vs_target"], 4), M["after_dec_rev"])
