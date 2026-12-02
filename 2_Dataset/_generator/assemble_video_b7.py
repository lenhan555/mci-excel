"""Ghép video B7 demo Excel thật: ảnh slide mở chặng + đoạn quay + chú thích + giọng đọc (vibi.pro, giọng Tuyết).

Chạy: VIBI_API_KEY=... python assemble_video_b7.py [--no-voice]
Ra: Video/B7_Video_HuongDan_TungBuoc.mp4, .srt, Video/Script/Kich_ban_Video_B7_TungBuoc.md
Giọng đọc cache ở Video/Audio/<id>.mp3 kèm <id>.txt (lời đọc đã đổi số thành chữ); đổi lời đọc thì tạo lại, thiếu credit thì dùng im lặng.
"""
import glob, json, os, re, subprocess, sys
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(__file__))
from video_b7_voice import SEGMENTS

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
VID = os.path.join(ROOT, "1_Sessions", "B7_Capstone", "Video")
RAW, AUDIO, WORK, SCRIPT = (os.path.join(VID, d) for d in ("Raw", "Audio", "Working", "Script"))
FF = glob.glob(os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\WinGet\Packages\Gyan.FFmpeg*\ffmpeg-*\bin\ffmpeg.exe"))[0]
FP = FF.replace("ffmpeg.exe", "ffprobe.exe")
W, H = 1920, 1080
NAVY, WHITE = (32, 56, 100), (255, 255, 255)
GLYPH = {"✔": (120, 220, 130), "▲": (255, 192, 0), "✘": (255, 120, 120)}
FB, FS = r"C:\Windows\Fonts\arialbd.ttf", r"C:\Windows\Fonts\seguisym.ttf"

D = "không một hai ba bốn năm sáu bảy tám chín".split()


def _tram(n, full):
    t, c, u = n // 100, n % 100 // 10, n % 10
    s = []
    if t or full: s.append(D[t] + " trăm")
    if c > 1: s.append(D[c] + " mươi")
    elif c == 1: s.append("mười")
    elif u and (t or full): s.append("linh")
    if u == 1 and c > 1: s.append("mốt")
    elif u == 5 and c >= 1: s.append("lăm")
    elif u: s.append(D[u])
    return " ".join(s)


def vn_int(n):
    groups, units, parts = [], ["", " nghìn", " triệu", " tỷ"], []
    while n: groups.append(n % 1000); n //= 1000
    for i in range(len(groups) - 1, -1, -1):
        if groups[i]: parts.append(_tram(groups[i], full=i < len(groups) - 1) + units[i])
    return " ".join(parts)


def speak(t):
    t = re.sub(r"\{n:(\d+)\}", lambda m: vn_int(int(m[1])), t)
    return re.sub(r"\{p:(\d+),(\d+)\}", lambda m: f"{vn_int(int(m[1]))} phẩy {' '.join(D[int(c)] for c in m[2])} phần trăm", t)


assert vn_int(110028) == "một trăm mười nghìn không trăm hai mươi tám"
assert vn_int(5733508000) == "năm tỷ bảy trăm ba mươi ba triệu năm trăm linh tám nghìn"


def sh(*a): subprocess.run([FF, "-y", "-loglevel", "error", *a], check=True)
def dur(p): return float(subprocess.check_output([FP, "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", p]).decode())


def caption_png(text, path):
    im = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    sz = 38
    while sz > 26 and sum(d.textlength(c, font=ImageFont.truetype(FS if c in GLYPH else FB, sz)) for c in text) > W - 200:
        sz -= 2
    tw = sum(d.textlength(c, font=ImageFont.truetype(FS if c in GLYPH else FB, sz)) for c in text)
    x0, y0 = (W - tw) / 2, H - 120
    d.rectangle((x0 - 30, y0 - 14, x0 + tw + 30, y0 + sz + 22), fill=NAVY + (225,))
    x = x0
    for c in text:
        f = ImageFont.truetype(FS if c in GLYPH else FB, sz)
        d.text((x, y0), c, font=f, fill=GLYPH.get(c, WHITE))
        x += d.textlength(c, font=f)
    im.save(path)


def make_voice(sid, text):
    spoken = speak(text)
    mp3, txt = os.path.join(AUDIO, sid + ".mp3"), os.path.join(AUDIO, sid + ".txt")
    if os.path.exists(mp3) and os.path.exists(txt) and open(txt, encoding="utf-8").read() == spoken:
        return mp3, spoken
    if "--no-voice" in sys.argv or "VIBI_API_KEY" not in os.environ:
        return None, spoken
    from vibi_tts import tts
    try:
        c = tts(spoken, mp3)
    except Exception as e:
        print("  voice FAIL", sid, e)
        return None, spoken
    open(txt, "w", encoding="utf-8").write(spoken)
    print("  voice", sid, "credits", c)
    return mp3, spoken


def srt_t(t): return f"{int(t // 3600):02}:{int(t % 3600 // 60):02}:{int(t % 60):02},{int(t % 1 * 1000):03}"


def main():
    os.makedirs(AUDIO, exist_ok=True); os.makedirs(WORK, exist_ok=True)
    enc = ["-c:v", "libx264", "-pix_fmt", "yuv420p", "-r", "30", "-c:a", "aac", "-ar", "44100", "-ac", "2"]
    parts, srt, t0, novoice, md = [], [], 0.0, [], ["# Kịch bản video B7 (demo Excel thật)\n", "Sinh từ `video_b7_voice.py` và `demo_b7_rec.py`.\n"]
    for sid, slide, raw, text in SEGMENTS:
        print(sid, flush=True)
        mp3, spoken = make_voice(sid, text)
        if mp3 is None:
            novoice.append(sid)
        alen = dur(mp3) if mp3 else len(spoken.split()) / 2.6
        # 1) ảnh slide mở chặng (im lặng 3,5 s; riêng cảnh mở và đóng thì đọc luôn)
        if slide:
            png = os.path.join(WORK, slide + ".png")
            seg = os.path.join(WORK, f"{sid}_slide.mp4")
            if raw is None:
                a = ["-i", mp3] if mp3 else ["-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo"]
                sh("-loop", "1", "-i", png, *a, *enc, "-t", f"{alen + 1.0:.2f}", seg)
                d = alen + 1.0
            else:
                sh("-loop", "1", "-i", png, "-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo", *enc, "-t", "3.5", seg)
                d = 3.5
            parts.append(seg); t0 += d
        # 2) đoạn quay thật + chú thích + giọng đọc
        if raw:
            mk = (raw.split("_")[0] if re.match(r"q\d+b?_", raw) else raw) + "_marks.json"
            marks = json.load(open(os.path.join(RAW, mk), encoding="utf-8"))["marks"]
            caps = [c for m in marks for c in m["caps"]]
            src = os.path.join(RAW, raw + ".mp4")
            vlen = dur(src)
            total = max(vlen, alen + 1.5)
            ins, flt, last = ["-i", src], [], "[0:v]"
            for i, c in enumerate(caps, 1):
                p = os.path.join(WORK, f"{sid}_cap{i}.png"); caption_png(c["text"], p)
                ins += ["-i", p]
                flt.append(f"{last}[{i}:v]overlay=0:0:enable='between(t,{c['t']:.2f},{c['t'] + c['dur']:.2f})'[v{i}]")
                last = f"[v{i}]"
            pad = f"tpad=stop_mode=clone:stop_duration={max(0, total - vlen):.2f}"
            flt.append(f"{last}{pad}[vout]")
            ai = len(caps) + 1
            if mp3:
                ins += ["-i", mp3]; flt.append(f"[{ai}:a]adelay=500|500,apad[aout]")
            else:
                ins += ["-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo"]; flt.append(f"[{ai}:a]anull[aout]")
            seg = os.path.join(WORK, f"{sid}_demo.mp4")
            sh(*ins, "-filter_complex", ";".join(flt), "-map", "[vout]", "-map", "[aout]", *enc, "-t", f"{total:.2f}", seg)
            parts.append(seg)
            sents = re.split(r"(?<=[.:?])\s+", spoken)
            tot, t = sum(len(s) for s in sents), t0 + 0.5
            for s in sents:
                e = t + (alen) * len(s) / tot
                srt.append(f"{len(srt) + 1}\n{srt_t(t)} --> {srt_t(e)}\n{s}\n"); t = e
            t0 += total
        elif raw is None and slide:
            sents = re.split(r"(?<=[.:?])\s+", spoken)
            tot, t = sum(len(s) for s in sents), t0 - alen - 1.0 + 0.3
            for s in sents:
                e = t + alen * len(s) / tot
                srt.append(f"{len(srt) + 1}\n{srt_t(t)} --> {srt_t(e)}\n{s}\n"); t = e
        md += [f"\n## {sid}\n", f"- Slide mở chặng: {slide}\n", f"- Đoạn quay: {raw}\n", f"> {spoken}\n"]
    lst = os.path.join(WORK, "list_demo.txt")
    open(lst, "w", encoding="utf-8").write("".join(f"file '{p.replace(chr(92), '/')}'\n" for p in parts))
    out = os.path.join(VID, "B7_Video_HuongDan_TungBuoc.mp4")
    sh("-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", out)
    open(os.path.join(VID, "B7_Video_HuongDan_TungBuoc.srt"), "w", encoding="utf-8").write("\n".join(srt))
    open(os.path.join(SCRIPT, "Kich_ban_Video_B7_TungBuoc.md"), "w", encoding="utf-8").write("\n".join(md))
    print(f"Tổng {t0 / 60:.1f} phút -> {out}")
    if novoice:
        print("Chưa có giọng đọc:", ", ".join(novoice))


sys.stdout.reconfigure(encoding="utf-8")
main()
