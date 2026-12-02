"""Dựng video hướng dẫn Capstone B7 từ video_b7_scenes.py.

Chạy: python 2_Dataset/_generator/build_video_b7.py
Âm thanh: Video/Audio/<id>.mp3 (tạo bằng ElevenLabs MCP từ file Video/Script/Loi_doc_<id>.txt).
Thiếu mp3 thì dùng im lặng theo thời lượng ước tính, để xem trước bố cục.
Ra: Video/Working/*.png, Video/B7_Video_HuongDan.mp4, .srt, Video/Script/Kich_ban_Video_B7.md.
"""
import glob, os, re, shutil, subprocess, sys
from PIL import Image, ImageDraw, ImageFont

sys.path.insert(0, os.path.dirname(__file__))
from video_b7_scenes import SCENES

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
VID = os.path.join(ROOT, "1_Sessions", "B7_Capstone", "Video")
WORK, AUDIO, SCRIPT = (os.path.join(VID, d) for d in ("Working", "Audio", "Script"))
for d in (WORK, AUDIO, SCRIPT):
    os.makedirs(d, exist_ok=True)

FF = shutil.which("ffmpeg") or glob.glob(os.path.expandvars(
    r"%LOCALAPPDATA%\Microsoft\WinGet\Packages\Gyan.FFmpeg*\ffmpeg-*\bin\ffmpeg.exe"))[0]
FP = FF.replace("ffmpeg.exe", "ffprobe.exe")

NAVY, RED, BLUE, GOLD, GRAY, WHITE = "#203864", "#C00000", "#3398DA", "#FFC000", "#595959", "#FFFFFF"
W, H = 1920, 1080
F = r"C:\Windows\Fonts"
def font(sz, bold=False): return ImageFont.truetype(f"{F}\\{'arialbd' if bold else 'arial'}.ttf", sz)
SYM = lambda sz: ImageFont.truetype(f"{F}\\seguisym.ttf", sz)
GLYPH = {"✔": "#2E7D32", "▲": "#E69500", "✘": RED}

# ---- số thành chữ cho lời đọc ----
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
    elif u and not (c == 1 and u == 0): s.append(D[u])
    return " ".join(s)
def vn_int(n):
    parts, units = [], ["", " nghìn", " triệu", " tỷ"]
    groups = []
    while n: groups.append(n % 1000); n //= 1000
    for i in range(len(groups) - 1, -1, -1):
        if groups[i]:
            parts.append(_tram(groups[i], full=i < len(groups) - 1) + units[i])
    return " ".join(parts)
def speak(text):
    text = re.sub(r"\{n:(\d+)\}", lambda m: vn_int(int(m[1])), text)
    return re.sub(r"\{p:(\d+),(\d+)\}", lambda m: f"{vn_int(int(m[1]))} phẩy {' '.join(D[int(c)] for c in m[2])} phần trăm", text)
assert vn_int(110028) == "một trăm mười nghìn không trăm hai mươi tám", vn_int(110028)
assert vn_int(5733508000) == "năm tỷ bảy trăm ba mươi ba triệu năm trăm linh tám nghìn", vn_int(5733508000)
assert vn_int(116127) == "một trăm mười sáu nghìn một trăm hai mươi bảy", vn_int(116127)
assert vn_int(2772) == "hai nghìn bảy trăm bảy mươi hai", vn_int(2772)

# ---- vẽ chữ có đoạn đỏ [[...]] và ký hiệu ✔▲✘→ ----
def runs(text):
    out = []
    for i, seg in enumerate(re.split(r"\[\[|\]\]", text)):
        for ch in re.findall(r"[✔▲✘→]|[^✔▲✘→]+", seg):
            out.append((ch, i % 2 == 1))
    return out
def draw_rich(d, x, y, text, sz, maxw, color=NAVY, bold=False, lh=1.3):
    """Vẽ có xuống dòng theo từ; trả về y sau dòng cuối."""
    words, cx = [], x
    for ch, red in runs(text):
        for w in re.findall(r"\S+\s*|\s+", ch) if ch not in GLYPH and ch != "→" else [ch]:
            words.append((w, red))
    for w, red in words:
        sym = w in GLYPH or w == "→"
        f = SYM(sz) if sym else font(sz, bold or red)
        wl = d.textlength(w, font=f)
        if cx + wl > x + maxw and cx > x:
            cx, y = x, y + int(sz * lh)
        d.text((cx, y), w, font=f, fill=GLYPH.get(w, RED if red else color))
        cx += wl
    return y + int(sz * lh)

def fit(path, bw, bh):
    im = Image.open(path).convert("RGB")
    s = min(bw / im.width, bh / im.height, 2.2)
    return im.resize((int(im.width * s), int(im.height * s)), Image.LANCZOS)

def diagram(d, kind, x0, y0, w, h):
    def box(x, y, bw, bh, head, sub, fill=WHITE, edge=NAVY):
        d.rounded_rectangle((x, y, x + bw, y + bh), 0, fill=fill, outline=edge, width=3)
        d.text((x + 24, y + 18), head, font=font(34, True), fill=edge)
        draw_rich(d, x + 24, y + 70, sub, 26, bw - 48, GRAY)
    if kind == "layout":
        bh = (h - 60) // 3
        for i, (a, b) in enumerate([("KPI", "Hàng thẻ KPI (CUBEVALUE) kèm mốc target và RAG"),
                                    ("Trend", "Xu hướng theo tháng: Actual và Target (PivotChart)"),
                                    ("Detail", "Chi tiết theo chi nhánh, kênh; Slicer lọc mọi visual")]):
            box(x0, y0 + i * (bh + 30), w, bh, a, b)
            if i < 2: d.polygon([(x0 + w // 2 - 20, y0 + (i + 1) * (bh + 30) - 28), (x0 + w // 2 + 20, y0 + (i + 1) * (bh + 30) - 28),
                                 (x0 + w // 2, y0 + (i + 1) * (bh + 30) - 4)], fill=BLUE)
    else:
        bh = (h - 100) // 3
        for i, (a, b) in enumerate([("S · Situation", "Con số có mốc so sánh"),
                                    ("C · Complication", "Nguyên nhân đã kiểm chứng bằng lọc, drill-down"),
                                    ("R · Resolution", "Đề xuất gửi đúng người")]):
            box(x0, y0 + i * (bh + 20), w, bh, a, b)
        d.text((x0, y0 + h - 50), "Phép thử: \"vậy thì sao?\"", font=font(34, True), fill=RED)

def frame(sc):
    im = Image.new("RGB", (W, H), WHITE)
    d = ImageDraw.Draw(im)
    d.rectangle((0, 0, W, 96), fill=NAVY)
    d.text((80, 28), sc["tag"], font=font(36, True), fill=WHITE)
    d.text((W - 80 - d.textlength("MCI Excel · B7", font=font(30)), 32), "MCI Excel · B7", font=font(30), fill="#BFD0EA")
    d.text((80, 130), sc["title"], font=font(58, True), fill=NAVY)
    has_right = "image" in sc or "diagram" in sc
    lw = 880 if has_right else W - 160
    y = 250
    for b in sc["bullets"]:
        d.rectangle((80, y + 14, 92, y + 26), fill=BLUE)
        y = draw_rich(d, 116, y, b, 36, lw - 36) + 14
    if "lock" in sc:
        lh = draw_rich(ImageDraw.Draw(Image.new("RGB", (W, H))), 0, 0, sc["lock"], 38, lw - 70, bold=True, lh=1.2) + 74
        ly = min(max(y + 20, 780), H - 40 - lh)
        d.rectangle((80, ly, 80 + lw, ly + lh), fill="#FFF4D1", outline=GOLD, width=4)
        d.rectangle((80, ly, 98, ly + lh), fill=GOLD)
        d.text((120, ly + 14), "SỐ KHÓA", font=font(26, True), fill=GRAY)
        draw_rich(d, 120, ly + 52, sc["lock"], 38, lw - 70, NAVY, bold=True, lh=1.2)
    px, py, pw, ph = 1040, 150, 800, 800
    if "image" in sc:
        pic = fit(os.path.join(ROOT, sc["image"]), pw, ph - 60)
        ox, oy = px + (pw - pic.width) // 2, py + (ph - 60 - pic.height) // 2
        im.paste(pic, (ox, oy))
        d.rectangle((ox, oy, ox + pic.width, oy + pic.height), outline="#BFBFBF", width=1)
        draw_rich(d, px, py + ph - 40, sc["foot"], 24, pw, GRAY, lh=1.2)
    elif "diagram" in sc:
        diagram(d, sc["diagram"], px, py + 40, pw, 700)
    return im

def dur(path):
    return float(subprocess.check_output([FP, "-v", "error", "-show_entries", "format=duration", "-of", "csv=p=0", path]).decode())
def sh(*a): subprocess.run([FF, "-y", "-loglevel", "error", *a], check=True)

def srt_time(t): return f"{int(t // 3600):02}:{int(t % 3600 // 60):02}:{int(t % 60):02},{int(t % 1 * 1000):03}"

def main():
    clips, srt, t0, md, silent = [], [], 0.0, ["# Kịch bản video hướng dẫn Capstone B7\n", "Sinh tự động từ `2_Dataset/_generator/video_b7_scenes.py`. Sửa ở đó, không sửa file này.\n"], []
    for i, sc in enumerate(SCENES, 1):
        voice = speak(sc["voice"])
        open(os.path.join(SCRIPT, f"Loi_doc_{sc['id']}.txt"), "w", encoding="utf-8").write(voice)
        png = os.path.join(WORK, sc["id"] + ".png")
        frame(sc).save(png)
        mp3 = os.path.join(AUDIO, sc["id"] + ".mp3")
        clip = os.path.join(WORK, sc["id"] + ".mp4")
        enc = ["-c:v", "libx264", "-tune", "stillimage", "-pix_fmt", "yuv420p", "-r", "30", "-c:a", "aac", "-ar", "44100", "-ac", "2"]
        if os.path.exists(mp3):
            sh("-loop", "1", "-i", png, "-i", mp3, *enc, "-shortest", clip)
        else:
            silent.append(sc["id"])
            est = len(voice.split()) / 2.6 + 1  # ~2,6 âm tiết/giây khi đọc tiếng Việt
            sh("-loop", "1", "-i", png, "-f", "lavfi", "-i", "anullsrc=r=44100:cl=stereo", *enc, "-t", f"{est:.2f}", clip)
        clips.append(clip)
        d = dur(clip)
        sents = re.split(r"(?<=[.:?])\s+", voice)
        tot, t = sum(len(s) for s in sents), t0
        for s in sents:
            e = t + d * len(s) / tot
            srt.append(f"{len(srt) + 1}\n{srt_time(t)} --> {srt_time(e)}\n{s}\n")
            t = e
        t0 += d
        md += [f"\n## {i}. {sc['tag']} · {sc['title']}\n", f"- Ảnh: {sc.get('image', sc.get('diagram', 'không'))}\n",
               "- Chữ trên khung:\n" + "\n".join(f"  - {b}" for b in sc["bullets"]) + "\n",
               f"- Số khóa: {sc.get('lock', '-')}\n", f"- Thời lượng: {d:.0f}s\n", f"> {voice}\n"]
    lst = os.path.join(WORK, "list.txt")
    open(lst, "w", encoding="utf-8").write("".join(f"file '{c.replace(chr(92), '/')}'\n" for c in clips))
    out = os.path.join(VID, "B7_Video_HuongDan.mp4")
    sh("-f", "concat", "-safe", "0", "-i", lst, "-c", "copy", out)
    open(os.path.join(VID, "B7_Video_HuongDan.srt"), "w", encoding="utf-8").write("\n".join(srt))
    open(os.path.join(SCRIPT, "Kich_ban_Video_B7.md"), "w", encoding="utf-8").write("\n".join(md))
    print(f"Tổng {t0 / 60:.1f} phút -> {out}")
    if silent: print("Chưa có giọng đọc (đang im lặng):", ", ".join(silent))

sys.stdout.reconfigure(encoding="utf-8")
main()
