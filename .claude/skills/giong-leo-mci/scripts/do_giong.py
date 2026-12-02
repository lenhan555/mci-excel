# Đo giọng AI so với giọng thật của Leo: tốc độ (âm tiết/giây), cao độ, độ lên xuống, nhịp nghỉ.
#   python do_giong.py --loi <Video_mau>/Script/loi_doc.txt <thư mục 1> [<thư mục 2> ...] --ids s0,s2b,s8d
# Mỗi thư mục chứa <id>.wav. Hàng "THẬT" lấy từ mẫu ghi âm trong ../mau/.
# Không dùng whisper để đo độ rõ: whisper hay bịa câu ("Hãy subscribe…") với đoạn ngắn và đổi số thành chữ số.
import argparse, json, re, subprocess, sys
from pathlib import Path
import numpy as np
sys.stdout.reconfigure(encoding="utf-8")
MAU = Path(__file__).resolve().parent.parent / "mau"

def load(p):
    raw = subprocess.run(["ffmpeg", "-loglevel", "error", "-i", str(p), "-ac", "1", "-ar", "16000", "-f", "s16le", "-"],
                         capture_output=True).stdout
    return np.frombuffer(raw, np.int16).astype(float) / 32768, 16000

def f0_track(x, sr, hop=160, win=640):
    f0 = []
    for i in range(0, len(x) - win, hop):
        fr = x[i:i + win] * np.hanning(win)
        if np.sqrt(np.mean(fr ** 2)) < 0.01: f0.append(0); continue
        ac = np.correlate(fr, fr, "full")[win - 1:]
        lo, hi = sr // 300, sr // 70
        k = lo + np.argmax(ac[lo:hi])
        f0.append(sr / k if ac[k] > 0.35 * ac[0] else 0)
    return np.array(f0)

def pauses(x, sr, hop=160):
    e = np.array([np.sqrt(np.mean(x[i:i + hop] ** 2)) for i in range(0, len(x) - hop, hop)])
    sil = e < max(0.006, np.percentile(e, 90) * 0.08)
    idx = np.where(~sil)[0]; sil = sil[idx[0]:idx[-1] + 1]
    runs, n = [], 0
    for s in sil:
        if s: n += 1
        else:
            if n: runs.append(n * hop / sr)
            n = 0
    return (~sil).sum() * hop / sr, [r for r in runs if r >= 0.15]

def db(a): return 20 * np.log10(np.sqrt(np.mean(a ** 2)) + 1e-9)
def words(t): return re.sub(r"[^\w\s]", " ", t.lower()).split()

ap = argparse.ArgumentParser()
ap.add_argument("--loi", required=True); ap.add_argument("--ids", required=True); ap.add_argument("dirs", nargs="+")
a = ap.parse_args()
loi = {l.split("|")[0]: l.split("|")[1] for l in open(a.loi, encoding="utf-8") if l.strip()}
ref = json.load(open(MAU / "ref_text_3_mau.json", encoding="utf-8"))
items = [(f"THẬT {k}", MAU / f"{k}.m4a", t, False) for k, t in ref.items()]
for sid in a.ids.split(","):
    for d in a.dirs:
        items.append((f"{Path(d).name} {sid}", Path(d) / f"{sid}.wav", loi[sid], True))

print(f"{'file':18} {'âm tiết/s':>9} {'F0':>5} {'lên xuống':>9} {'nghỉ/10s':>8} {'nghỉ tb':>7} {'dài':>6} {'50ms cuối':>9}")
for name, p, text, gen in items:
    if not p.exists(): print(f"{name:18} (không có file)"); continue
    x, sr = load(p)
    f = f0_track(x, sr); f = f[f > 0]
    st = 12 * np.log2(f / np.median(f))
    speech, ps = pauses(x, sr)
    tot = len(x) / sr
    tail = db(x[:len(x) - int(0.15 * sr)][-int(0.05 * sr):]) if gen else float("nan")
    print(f"{name:18} {len(words(text)) / speech:9.1f} {np.median(f):5.0f} {np.percentile(st, 95) - np.percentile(st, 5):7.1f}st "
          f"{len(ps) / tot * 10:8.1f} {np.mean(ps) if ps else 0:6.2f}s {tot:5.1f}s {tail:7.1f}dB")
