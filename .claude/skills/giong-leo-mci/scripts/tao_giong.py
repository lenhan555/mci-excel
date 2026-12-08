# Tạo giọng Leo cho từng đoạn trong <root>/Script/loi_doc.txt (id|lời đọc|phụ đề) bằng VoiceStudio cục bộ.
# Mỗi đoạn dùng một trong 3 profile Leo theo <root>/Script/kieu_doc.json (am / giang / nhan).
# Đọc từng câu, nghỉ giữa câu, đệm lặng ở cuối. Bỏ qua đoạn đã có file. <root> = thư mục Video_mau của buổi.
#
#   python tao_giong.py --root <Video_mau> --only s0,s2b,s8d --out Audio_thu/Leo/thu   # nghe thử
#   python tao_giong.py --root <Video_mau> --out Audio                                 # tạo đủ
# Chạy với PYTHONIOENCODING=utf-8 và run_in_background (mỗi đoạn 2–8 phút).
import argparse, io, json, re, sys, time, urllib.request, wave
from pathlib import Path

API = "http://127.0.0.1:3900"
ap0 = argparse.ArgumentParser(add_help=False); ap0.add_argument("--root", default=".")
ROOT = Path(ap0.parse_known_args()[0].root).resolve()
PROFILE = {"am": "Leo_am", "giang": "Leo_giang", "nhan": "Leo_nhan"}

ap = argparse.ArgumentParser(parents=[ap0])
ap.add_argument("--only", default="", help="danh sách id, cách bằng dấu phẩy")
ap.add_argument("--out", default="Audio_thu/Leo/v6", help="thư mục ra, tính từ Video_mau/")
ap.add_argument("--steps", type=int, default=32)
ap.add_argument("--seed", type=int, default=42)
ap.add_argument("--pause", type=float, default=0.45, help="giây tiếng nền giữ trước mỗi câu (cộng 0,12 s đuôi câu trước = khoảng nghỉ)")
# tốc độ theo sắc thái; nhịp Tuyết (vibi, video B7), người dùng chốt 08/12/2026: cũ am=1.2,giang=1.2,nhan=1.05
ap.add_argument("--speed", default="am=1.0,giang=1.0,nhan=0.9", help="vd 1.1 hoặc am=1.0,giang=1.0,nhan=0.9")
ap.add_argument("--pad", type=float, default=0.15, help="giây lặng đệm cuối đoạn")
ap.add_argument("--lufs", type=float, default=-15.0, help="chuẩn âm lượng mỗi đoạn (LUFS); giọng v5 và video mẫu đã duyệt ở khoảng -15")
ap.add_argument("--lang", default="auto", help="vi = ép tiếng Việt; auto = engine tự nhận (đọc từ tiếng Anh chuẩn hơn, người dùng chọn 15/11/2026)")
ap.add_argument("--gap-max", type=float, default=0.6, help="chỗ ngừng giữa câu dài hơn mức này thì rút lại (trước 08/12: 0.45)")
ap.add_argument("--gap-to", type=float, default=0.5, help="rút xuống còn bao nhiêu giây (trước 08/12: 0.35)")
ap.add_argument("--no-split",action="store_true", help="đọc cả đoạn một lần, không tách câu")
a = ap.parse_args()

out_dir = ROOT / a.out
out_dir.mkdir(parents=True, exist_ok=True)
log = open(out_dir / "tao_giong_v6.log", "a", encoding="utf-8")
def say(s):
    print(s, flush=True); log.write(s + "\n"); log.flush()

voices = json.load(urllib.request.urlopen(f"{API}/profiles"))
voices = voices if isinstance(voices, list) else voices.get("profiles", voices.get("voices", []))
pid = {v["name"]: v["id"] for v in voices}
for n in PROFILE.values():
    if n not in pid: sys.exit(f"Thiếu profile '{n}' trong VoiceStudio")
speed = ({k: float(a.speed) for k in PROFILE} if "=" not in a.speed
         else {k: float(v) for k, v in (p.split("=") for p in a.speed.split(","))})
kieu = json.load(open(ROOT / "Script/kieu_doc.json", encoding="utf-8"))["kieu"]

def tts(text, voice, spd=1.0):
    body = {"model": "omnivoice", "input": text, "voice": voice, "speed": spd,
            "seed": a.seed, "num_step": a.steps, "response_format": "wav"}
    if a.lang != "auto": body["language"] = a.lang
    req = urllib.request.Request(f"{API}/v1/audio/speech", data=json.dumps(body).encode("utf-8"),
                                 headers={"Content-Type": "application/json; charset=utf-8"})
    with wave.open(io.BytesIO(urllib.request.urlopen(req, timeout=1800).read())) as w:
        return w.getparams(), w.readframes(w.getnframes())

def trim(params, frames, lead, tail=0.12, on_db=-35, off_db=-40, gap_db=-36, max_gap=0.45, gap_to=0.35):
    # 1) Bỏ âm lạ đầu câu ("i i"): cụm âm <= 0,2 s nằm trong 0,5 s đầu, sau nó lặng >= 0,25 s.
    # 2) Rút khoảng lặng giữa câu dài hơn max_gap xuống gap_to (engine hay ngừng 0,8-1,2 s ở dấu phẩy).
    # 3) Giữ `lead` giây tiếng nền trước lời, `tail` giây sau lời cuối. Không chèn số 0 giữa câu:
    #    lặng tuyệt đối làm tiếng nền tắt phụt, nghe như "đang nói thì đứt".
    import numpy as np
    x = np.frombuffer(frames, np.int16).astype(float)
    sr = params.framerate; n = int(sr * 0.02)
    def env(v): return np.array([20 * np.log10(np.sqrt(np.mean((v[i:i + n] / 32768) ** 2)) + 1e-9) for i in range(0, len(v) - n, n)])
    e = env(x); loud = e > off_db
    idx = np.where(e > on_db)[0]
    on = idx[0] if len(idx) else 0
    j = on
    while j < len(loud) and loud[j]: j += 1
    k = j
    while k < len(loud) and not loud[k]: k += 1
    if on * 0.02 <= 0.5 and (j - on) * 0.02 <= 0.2 and (k - j) * 0.02 >= 0.25 and k < len(loud):
        on = k                                   # bỏ cụm âm lạ, lời thật bắt đầu ở k
    off = next((i for i in range(len(e) - 1, -1, -1) if e[i] > off_db), len(e) - 1)
    # rút khoảng lặng dài giữa on..off (ngưỡng gap_db cao hơn off_db: chỗ ngừng ở dấu phẩy còn hơi thở/nền ~-39 dB)
    quiet = e <= gap_db
    keep = []; i = on; seg_start = on
    while i <= off:
        if quiet[i]:
            g = i
            while g <= off and quiet[g]: g += 1
            if (g - i) * 0.02 > max_gap:
                half = int(gap_to / 0.02 / 2)
                keep.append((seg_start * n, (i + half) * n)); seg_start = g - half
            i = g
        else: i += 1
    keep.append((seg_start * n, min(len(x), (off + 1) * n + int(tail * sr))))
    fade = int(0.01 * sr)
    parts = []
    for s0, s1 in keep:
        y = x[s0:s1].copy()
        if len(y) > 2 * fade: y[:fade] *= np.linspace(0, 1, fade); y[-fade:] *= np.linspace(1, 0, fade)
        parts.append(y)
    body = np.concatenate(parts)
    floor = j if on == k else 0                 # nếu đã bỏ âm lạ, tiếng nền chỉ lấy sau nó
    need = int(lead * sr)
    have = x[max(floor * n, on * n - need):on * n]
    if len(have) < need:                         # thiếu nền: lặp phần nền đã có (hoặc 0 nếu không có)
        src = have if len(have) else np.zeros(1)
        have = np.concatenate([np.resize(src, need - len(have)), have])
    have = have.copy()
    if len(have) > fade: have[:fade] *= np.linspace(0, 1, fade)
    return np.concatenate([have, body]).astype(np.int16).tobytes()

def chuan_am(path, target):
    # Engine trả giọng nhỏ (~-21 LUFS) mà nhạc nền trong dung_video.py cố định volume=0.22, nên phải nâng giọng lên ~-15 LUFS.
    import subprocess, os
    o = subprocess.run(["ffmpeg", "-hide_banner", "-i", str(path), "-af", "ebur128=framelog=quiet", "-f", "null", "-"],
                       capture_output=True, text=True, encoding="utf-8", errors="replace").stderr
    I = float(re.findall(r"I:\s+(-?[\d.]+) LUFS", o)[-1]); tmp = str(path) + ".tmp.wav"
    subprocess.run(["ffmpeg", "-v", "error", "-y", "-i", str(path), "-af", f"volume={target - I:.2f}dB,alimiter=limit=0.89:level=false",
                    "-c:a", "pcm_s16le", tmp], check=True)
    os.replace(tmp, path); return I

def split(text):
    # tách sau . ! ? (giữ dấu); câu quá ngắn thì gộp với câu trước
    parts = [p.strip() for p in re.split(r"(?<=[.!?])\s+", text) if p.strip()]
    out = []
    for p in parts:
        if out and len(p.split()) < 4: out[-1] += " " + p
        else: out.append(p)
    return out

only = {s.strip() for s in a.only.split(",") if s.strip()}
for line in open(ROOT / "Script/loi_doc.txt", encoding="utf-8"):
    if not line.strip(): continue
    sid, text = line.split("|")[0], line.split("|")[1].strip()
    if only and sid not in only: continue
    out = out_dir / f"{sid}.wav"
    if out.exists(): say(f"skip {sid}"); continue
    k = kieu.get(sid, "giang"); voice = pid[PROFILE[k]]
    t0 = time.time()
    try:
        chunks, params = [], None
        raw_dir = out_dir / "_tho"; raw_dir.mkdir(exist_ok=True)   # giữ audio thô để nối lại không cần tạo lại
        for i, s in enumerate([text] if a.no_split else split(text)):
            rp = raw_dir / f"{sid}_{i}.wav"
            if rp.exists():
                with wave.open(str(rp)) as w: params, frames = w.getparams(), w.readframes(w.getnframes())
            else:
                params, frames = tts(s, voice, speed.get(k, 1.0))
                with wave.open(str(rp), "wb") as w: w.setparams(params); w.writeframes(frames)
            chunks.append(trim(params, frames, lead=0.08 if i == 0 else a.pause, tail=0.12, max_gap=a.gap_max, gap_to=a.gap_to))
        bpf = params.sampwidth * params.nchannels
        pad = b"\x00" * (int(a.pad * params.framerate) * bpf)
        with wave.open(str(out), "wb") as w:
            w.setparams(params)
            w.writeframes(b"".join(chunks) + pad)
        dur = (sum(len(c) for c in chunks) + len(pad)) / bpf / params.framerate
        I = chuan_am(out, a.lufs)
        say(f"{sid} {k} ok {len(chunks)} câu {dur:.1f}s, {I:.1f} -> {a.lufs:.0f} LUFS ({time.time()-t0:.0f}s)")
    except Exception as e:
        say(f"{sid} {k} FAIL {e}"); out.unlink(missing_ok=True)
say("XONG")
