"""Dựng deck Buổi 7 (Capstone): Slide_B7.pptx từ Slide_Script_B7.md, theo style của Slide_B1.pptx (cùng khung với build_slides_b6.py).

- Master, layout, theme và slide bìa lấy từ Materials/Design/MCI_Deck_Khuon.pptx (chỉ đọc làm khuôn).
- Chữ trên slide khai báo trong script này, khớp phần "Trên slide" của kịch bản.
- Speaker notes lấy NGUYÊN VĂN từ kịch bản (Lời giảng, Ghi chú giảng viên), bỏ định dạng markdown,
  nên sửa lời giảng thì sửa Slide_Script_B7.md rồi chạy lại script này.
- Quiz (slide 9–12) và bảng lời giải (slide 8): shape đáp án tên "Answer …", lớp mờ "Dim …", hiện khi bấm
 .
- Nội dung chữa bài (slide 21 brief mẫu, 25 hai mẫu SCR, 26 bảng câu chuyện) cũng là shape "Answer …", đặt đè lên
  một khung đề nền trắng (slide 8 cũng vậy), nên bản _HocVien còn khung để tự đối chiếu, không thành trang trống.
- Ảnh chụp thật lấy từ Materials/B7/Images (tên S<số slide>_…png, danh sách: _DANH_SACH_ANH.md); chưa có thì để khung [CHỤP].
- Số liệu Hạt Việt khớp bảng "Số liệu dùng trong buổi" của kịch bản (build_capstone_meta.json, build_b7_khoidau_meta.json).

    python3 _generator/build_slides_b7.py     # cần python-pptx
"""
import copy, os, re, sys
for s_ in (sys.stdout, sys.stderr):
    if hasattr(s_, "reconfigure"): s_.reconfigure(encoding="utf-8", errors="replace")
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.dml import MSO_LINE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn
from lxml import etree

ROOT = os.environ.get("MCI_ROOT") or os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
TEMPLATE = os.path.join(ROOT, "Materials", "Design", "MCI_Deck_Khuon.pptx")   # bản chép khuôn của Slide_B1.pptx cũ (10/12/2026); B1 nay dựng bằng build_slides_b1.py
B7 = os.path.join(ROOT, "1_Sessions", "B7_Capstone")
SCRIPT = os.path.join(B7, "Slide_Script_B7.md")
OUT = os.path.join(B7, "Slide_B7.pptx")
IMG = os.path.join(ROOT, "Materials", "B7", "Images")        # ảnh chụp thật: S<số slide>_<chủ đề>.png
MISSING = []

NAVY, INK, INK2, MUTED = "203864", "1B2230", "585858", "6B6F76"
RED, GOLD, ALT, HAIR, WHITE = "C00000", "FFC000", "F3F5F9", "D9DEE8", "FFFFFF"
GOOD, GOOD_BG, BAD_TXT, BAD_BG, ACCENT = "2E7D32", "E8F5E9", "9C0006", "FFC7CE", "3398DA"
BLUE, WARN_BG, WARN_TXT, PALE = "2A78D6", "FFEB9C", "B7791F", "E3ECF7"
L, R, W = 1.67, 12.74, 11.07          # lề trái, lề phải, bề rộng vùng nội dung (in)

# ---------------------------------------------------------------------
# Khuôn: mở B1, giữ slide bìa, xóa các slide còn lại
# ---------------------------------------------------------------------
prs = Presentation(TEMPLATE)
sldIdLst = prs.slides._sldIdLst
for sldId in list(sldIdLst)[1:]:
    prs.part.drop_rel(sldId.rId); sldIdLst.remove(sldId)
LAYOUT = {l.name: l for l in prs.slide_layouts}

def rgb(h): return RGBColor.from_string(h)

def _runs(p, parts, size, color, bold):
    for part in parts:
        if isinstance(part, str): part = (part, {})
        text, f = part
        r = p.add_run(); r.text = text
        r.font.size = Pt(f.get("size", size)); r.font.bold = f.get("b", bold)
        r.font.color.rgb = rgb(f.get("color", color)); r.font.name = "Arial"
        if f.get("i"): r.font.italic = True

def tb(s, x, y, w, h, paras, size=18, color=INK, bold=False, anchor="t", align=None, name="TextBox", bullet=False, space=6):
    """paras: str | list[para]; para: str | list[run]; run: str | (text, {b, color, size, i})."""
    sh = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); sh.name = name
    tf = sh.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "ctr": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras, str): paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align: p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        if i: p.space_before = Pt(space)
        if isinstance(para, str): para = [para]
        if bullet: para = [("•  ", {"color": NAVY, "b": True})] + list(para)
        _runs(p, para, size, color, bold)
    return sh

def box(s, x, y, w, h, fill=None, line=None, lw=1, shape=MSO_SHAPE.RECTANGLE, radius=None, name="Box", alpha=None):
    sh = s.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h)); sh.name = name
    if radius is not None and shape == MSO_SHAPE.ROUNDED_RECTANGLE: sh.adjustments[0] = radius
    if fill: sh.fill.solid(); sh.fill.fore_color.rgb = rgb(fill)
    else: sh.fill.background()
    if line: sh.line.color.rgb = rgb(line); sh.line.width = Pt(lw)
    else: sh.line.fill.background()
    sh.shadow.inherit = False
    if alpha is not None:
        clr = sh.fill._xPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
        a = etree.SubElement(clr, qn("a:alpha")); a.set("val", str(alpha))
    return sh

def chip(s, x, y, w, text, fill=None, line=NAVY, color=NAVY, size=14, name="Chip", h=0.4):
    sh = box(s, x, y, w, h, fill=fill, line=line, lw=1, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2, name=name)
    tf = sh.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = True
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; _runs(p, [text], size, color, True)
    return sh

def content(title, rail):
    s = prs.slides.add_slide(LAYOUT["Title Only"])
    s.shapes.title.text = title
    if len(title) > 38:                       # tiêu đề dài: thu cỡ chữ để giữ một dòng
        for r in s.shapes.title.text_frame.paragraphs[0].runs: r.font.size = Pt(32 if len(title) <= 46 else 28)
    tb(s, 0, 1.5, 1.07, 5.25, rail, size=14, color=WHITE, bold=True, anchor="ctr", align="ctr", name="Rail label")
    s.shapes[-1].text_frame._bodyPr.set("vert", "vert270")
    return s

def section(title, body=None):
    s = prs.slides.add_slide(LAYOUT["Section Header"])
    s.shapes.title.text = title
    for ph in list(s.placeholders):
        if ph.placeholder_format.idx == 1:
            if body: ph.text = body
            else: ph._element.getparent().remove(ph._element)
    return s

def tip(s, x, y, w, h, text, pro=False, size=16):
    box(s, x, y, w, h, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=("PRO TIP" if pro else "TIP") + " callout")
    if pro:
        chip(s, x + 0.12, y + 0.12, 1.1, "PRO TIP", fill=GOLD, line=None, color=INK, size=12, name="PRO TIP chip", h=0.35)
        tb(s, x + 1.32, y + 0.1, w - 1.44, h - 0.2, text, size=size, name="PRO TIP text", anchor="ctr")
    else:
        tb(s, x + 0.12, y + 0.1, 0.6, h - 0.2, "TIP", size=14, color=NAVY, bold=True, anchor="ctr")
        tb(s, x + 0.75, y + 0.1, w - 0.87, h - 0.2, text, size=size, name="TIP text", anchor="ctr")

def table(s, x, y, colw, rows, size=16, head_size=None, rowh=0.45, bold_first=False, name="Table",
          header=True, fills=None, colors=None, align=None):
    """rows[0] là tiêu đề (nền navy). fills/colors: {(r,c): hex}. Chữ trong ô có thể là list run."""
    nr, nc = len(rows), len(rows[0])
    gf = s.shapes.add_table(nr, nc, Inches(x), Inches(y), Inches(sum(colw)), Inches(rowh * nr)); gf.name = name
    tbl = gf.table
    tbl._tbl.tblPr.set("firstRow", "1"); tbl._tbl.tblPr.set("bandRow", "0")
    style = tbl._tbl.tblPr.find(qn("a:tableStyleId"))
    if style is not None: tbl._tbl.tblPr.remove(style)
    for j, cw in enumerate(colw): tbl.columns[j].width = Inches(cw)
    for i in range(nr):
        tbl.rows[i].height = Inches(rowh)
        for j in range(nc):
            c = tbl.cell(i, j); v = rows[i][j]
            c.margin_left = c.margin_right = Inches(0.08); c.margin_top = c.margin_bottom = Inches(0.03)
            c.vertical_anchor = MSO_ANCHOR.MIDDLE
            tf = c.text_frame; tf.word_wrap = True
            p = tf.paragraphs[0]
            if align and align[j]: p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align[j]]
            head = header and i == 0
            col = WHITE if head else (colors or {}).get((i, j), INK)
            parts = v if isinstance(v, list) else [str(v)]
            _runs(p, parts, head_size or size, col, head or (bold_first and j == 0))
            tcPr = c._tc.get_or_add_tcPr()
            for side in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
                ln = etree.SubElement(tcPr, qn(side))
                if side in ("a:lnL", "a:lnR"):
                    ln.set("w", "0"); etree.SubElement(ln, qn("a:noFill"))
                else:
                    ln.set("w", "12700"); sf = etree.SubElement(ln, qn("a:solidFill"))
                    etree.SubElement(sf, qn("a:srgbClr")).set("val", HAIR)
            f = NAVY if head else (fills or {}).get((i, j))
            if f:
                sf = etree.SubElement(tcPr, qn("a:solidFill")); etree.SubElement(sf, qn("a:srgbClr")).set("val", f)
            else:
                etree.SubElement(tcPr, qn("a:noFill"))
    return gf

def shot(s, x, y, w, h, what, where, img, name="Image placeholder [CHỤP]"):
    """Ảnh chụp thật (Excel 365 Windows, zoom 100%) — xem CLAUDE.md, mục Ảnh minh họa.
    Có file Materials/B7/Images/<img> thì chèn ảnh vào khung (giữ tỉ lệ, canh giữa, viền hairline);
    chưa có thì để khung chờ [CHỤP] ghi nội dung, file · sheet · vùng và tên file ảnh cần lưu."""
    path = os.path.join(IMG, img)
    if os.path.exists(path):
        pic = s.shapes.add_picture(path, Inches(x), Inches(y), width=Inches(w))
        if pic.height > Inches(h):
            ratio = Inches(h) / pic.height; pic.height = Inches(h); pic.width = int(pic.width * ratio)
        pic.left = Inches(x) + (Inches(w) - pic.width) // 2; pic.top = Inches(y) + (Inches(h) - pic.height) // 2
        pic.line.color.rgb = rgb(HAIR); pic.line.width = Pt(0.75); pic.name = f"Screenshot {img[:-4]}"
        return pic
    sh = box(s, x, y, w, h, fill=ALT, line="A6A6A6", lw=1.25, name=name)
    sh.line.dash_style = MSO_LINE.DASH
    tb(s, x + 0.15, y + 0.1, w - 0.3, h - 0.2, [[("[CHỤP] ", {"b": True, "color": NAVY}), (what, {"color": INK2})],
                                               [(f"{where} → {img}", {"color": MUTED, "size": 11})]], size=13, anchor="ctr", align="ctr", space=4)
    MISSING.append(img)
    return sh

def footnote(s, text):
    tb(s, L, 6.8, W, 0.35, text, size=12, color=MUTED, anchor="b", name="Footnote")

def card(s, x, y, w, h, title, body, size=15, fill=WHITE, line=HAIR, title_color=NAVY, name="Card", space=5):
    box(s, x, y, w, h, fill=fill, line=line, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name=name)
    paras = [[(title, {"b": True, "color": title_color, "size": size + 1})]] + [p if isinstance(p, list) else [p] for p in body]
    tb(s, x + 0.18, y + 0.12, w - 0.36, h - 0.24, paras, size=size, space=space)

def numbered(s, x, y, w, h, items, size=16, space=12):
    tb(s, x, y, w, h, [[(f"{k}. ", {"b": True, "color": NAVY}), t] if isinstance(t, str) else [(f"{k}. ", {"b": True, "color": NAVY})] + t
                       for k, t in enumerate(items, 1)], size=size, space=space)

def arrow(s, x1, y1, x2, y2, color=ACCENT, w=2.25, name="Arrow"):
    a = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    a.line.color.rgb = rgb(color); a.line.width = Pt(w); a.name = name
    ln = a.line._get_or_add_ln(); te = etree.SubElement(ln, qn("a:tailEnd")); te.set("type", "triangle")
    return a

def B(t, color=NAVY): return (t, {"b": True, "color": color})

def as_answer(s, n0):
    """Lời giải chữa bài: đổi tên mọi shape thêm từ vị trí n0 thành 'Answer …'.
    Đặt lời giải đè lên một khung đề (nền trắng) để bản học viên còn khung tự điền, không thành trang trống."""
    for sh in list(s.shapes)[n0:]: sh.name = "Answer " + sh.name
    return list(s.shapes)[n0:]

def opaque(rows):
    """fills nền trắng cho mọi ô thân bảng, để bảng lời giải che kín khung đề bên dưới."""
    return {(i, j): WHITE for i in range(1, len(rows)) for j in range(len(rows[0]))}

# ---------------------------------------------------------------------
# Speaker notes từ kịch bản
# ---------------------------------------------------------------------
md = open(SCRIPT, encoding="utf-8").read()
blocks = re.split(r"^### Slide (\d+) · ", md, flags=re.M)
NOTES = {}

def clean(t):
    t = re.sub(r"\*\*(.+?)\*\*", r"\1", t); t = re.sub(r"(?<![\w*])\*(?=\S)(.+?)(?<=\S)\*(?![\w*])", r"\1", t)
    return t.replace("`", "").strip()

def fmt_min(m):
    return (f"{m:g}").replace(".", ",")

for k in range(1, len(blocks), 2):
    n = int(blocks[k]); body = blocks[k + 1]
    head, rest = body.split("\n", 1)
    body = re.split(r"^(?:---|## )", rest, flags=re.M)[0]
    m = re.search(r"· ([\d.]+)'\s*$", head)
    out = [f"Thời lượng: {fmt_min(float(m.group(1)))} phút."] if m else []
    if head.startswith("QUIZ"):
        out[0] = out[0][:-1] + ". Đáp án: " + re.search(r"\*\*([A-D])\)", body).group(1) + "."
    for sec in re.finditer(r"^\*\*(Lời giảng[^*]*|Ghi chú giảng viên[^*]*):\*\*\n(.*?)(?=^\*\*(?:Lời giảng|Ghi chú giảng viên)|\Z)", body, flags=re.M | re.S):
        label, txt = sec.group(1), sec.group(2)
        head_, _, tail_ = label.partition(" (")
        out.append(head_.upper() + (f" ({tail_}" if tail_ else ""))
        for line in txt.splitlines():
            line = line.rstrip()
            if line.startswith(">"): line = line[1:].strip()
            elif line.lstrip().startswith("- "): line = line.lstrip()[2:]
            else: line = line.strip()
            if line: out.append(clean(line))
    NOTES[n] = "\n".join(out)
assert sorted(NOTES) == list(range(1, 32)), sorted(NOTES)
assert all("LỜI GIẢNG" in NOTES[n] for n in NOTES), [n for n in NOTES if "LỜI GIẢNG" not in NOTES[n]]

def notes(s, n):
    s.notes_slide.notes_text_frame.text = NOTES[n]

# ---------------------------------------------------------------------
# Quiz: 4 phương án, đáp án hiện khi bấm (Q1 = slide 9 → nhãn "Question 1")
# ---------------------------------------------------------------------
def _center_text(sh, text):
    tf = sh.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; _runs(p, [text], 20, WHITE, True)

def _reveal(s, shapes):
    """Một lần bấm: mọi shape đáp án/làm mờ hiện dần (fade), giống deck B1."""
    ids = [sh.shape_id for sh in shapes]
    cid = [3]
    def nid(): cid[0] += 1; return cid[0]
    pars = []
    for k, spid in enumerate(ids):
        a, b = nid(), nid(); c = nid()
        node = "clickEffect" if k == 0 else "withEffect"
        pars.append(f'<p:par><p:cTn id="{a}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node}">'
                    f'<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:set><p:cBhvr><p:cTn id="{b}" dur="1" fill="hold">'
                    f'<p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'
                    f'<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="visible"/></p:to></p:set>'
                    f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{c}" dur="400"/><p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
                    f'</p:childTnLst></p:cTn></p:par>')
    bld = "".join(f'<p:bldP spid="{i}" grpId="0" animBg="1"/>' for i in ids)
    xml = ('<p:timing xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:tnLst><p:par>'
           '<p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst><p:seq concurrent="1" nextAc="seek">'
           '<p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst><p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/></p:stCondLst>'
           f'<p:childTnLst><p:par><p:cTn id="{nid() + 900}" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>{"".join(pars)}</p:childTnLst></p:cTn></p:par>'
           '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
           '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>'
           f'<p:bldLst>{bld}</p:bldLst></p:timing>')
    s._element.append(etree.fromstring(xml))

R0 = "PHẦN 0 · MỞ ĐẦU"; R1 = "PHẦN 1 · ÔN TẬP"; R2 = "PHẦN 2 · LÀM BÀI TẠI LỚP"
R3 = "PHẦN 3 · SỬA BÀI CHUNG"; R4 = "PHẦN 4 · TỔNG KẾT"

def quiz(n, topic, question, options, answer, rail=R1, qsize=20, osize=15):
    s = content(f"Question {n - 8}: {topic}", rail)
    tb(s, L, 1.6, W, 1.15, question, size=qsize, color=INK)
    pos = {"A": (L, 2.85), "B": (7.33, 2.85), "C": (L, 4.35), "D": (7.33, 4.35)}
    ow, oh = 5.41, 1.3
    for letter, (x, y) in pos.items():
        box(s, x, y, ow, oh, fill=WHITE, line=HAIR, name=f"Option {letter}")
        if letter == answer:
            box(s, x, y, ow, oh, fill=GOOD_BG, line=GOOD, lw=3, name=f"Answer highlight {letter}")
        lt = box(s, x + 0.2, y + (oh - 0.6) / 2, 0.6, 0.6, fill=NAVY, shape=MSO_SHAPE.OVAL, name=f"Letter {letter}")
        _center_text(lt, letter)
        if letter == answer:
            al = box(s, x + 0.2, y + (oh - 0.6) / 2, 0.6, 0.6, fill=GOOD, shape=MSO_SHAPE.OVAL, name=f"Answer letter {letter}")
            _center_text(al, letter)
        tb(s, x + 1.0, y, ow - 1.1, oh, options[letter], size=osize, anchor="ctr")
    for letter, (x, y) in pos.items():
        if letter != answer: box(s, x, y, ow, oh, fill=WHITE, name=f"Dim {letter}", alpha=60000)
    ax, ay = pos[answer]
    chip(s, ax + ow - 1.6, ay - 0.2, 1.45, "✓ Đáp án", fill=GOOD, line=None, color=WHITE, size=14, name="Answer chip", h=0.32)
    _reveal(s, [sh for sh in s.shapes if sh.name.startswith(("Answer", "Dim"))])
    notes(s, n)

# [VẼ] Dải dòng chảy ở chân slide 14–19 (Slide_Script_B7.md, Slide 13), cùng khuôn build_slides_b6.py:
# ô đang làm tô navy, ô đã có tô nhạt, ô sắp tới chỉ có viền. Đặt dưới chân slide (footnote kết thúc ở 7,15 in).
FLOW = ["Mô hình dựng ở nhà", "Brief", "Measure", "Dashboard", "Insight", "Refresh (tháng mới)", "Nộp"]
F_FILE, F_BRIEF, F_MEASURE, F_DASH, F_INSIGHT, F_REFRESH, F_SUBMIT = range(7)

def flow(s, *active):
    n, gap, y, h = len(FLOW), 0.06, 7.17, 0.26
    w = (W - gap * (n - 1)) / n
    last = max(active)
    for k, label in enumerate(FLOW):
        x = L + k * (w + gap)
        if k in active:   fill, line, color, bold = NAVY, None, WHITE, True
        elif k < last:    fill, line, color, bold = PALE, None, NAVY, False
        else:             fill, line, color, bold = WHITE, HAIR, MUTED, False
        sh = box(s, x, y, w, h, fill=fill, line=line, lw=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3, name=f"Flow {k + 1} {label}")
        tf = sh.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; _runs(p, [label], 9, color, bold)

def fill_line(s, x, y, w, h, label, examples, size=13):
    """Ô 'Lỗi hay gặp lúc đi vòng': slide chỉ gợi ví dụ, viết cho người học (bản _HocVien giữ ô này);
    lỗi thật giảng viên đọc từ phiếu đi vòng, nằm trong notes, không ghi lên slide."""
    box(s, x, y, w, h, fill=WHITE, line=NAVY, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name="Walkround box")
    tb(s, x + 0.15, y + 0.08, w - 0.3, h - 0.16, [[B(label, BAD_TXT)], [(examples, {"color": INK2})]], size=size, space=3, anchor="ctr")

# =====================================================================
# SLIDES
# =====================================================================

# 1 · Bìa
s1 = prs.slides[0]
for sh in s1.shapes:
    if sh.name.startswith("subTitle"):
        sh.text_frame.paragraphs[0].runs[0].text = "Buổi 7: Ôn tập & Thu hoạch (Capstone)"
        for r in sh.text_frame.paragraphs[0].runs[1:]: r.text = ""
    elif sh.has_text_frame and sh.text_frame.text.startswith("Yêu cầu máy"):
        p = sh.text_frame.paragraphs[0]
        p.runs[0].text = "Máy Windows, Excel 365 có Power Pivot"
        for r in p.runs[1:]: r.text = ""
        p2 = copy.deepcopy(p._p); sh.text_frame._txBody.append(p2)
        p2r = sh.text_frame.paragraphs[-1].runs
        p2r[0].text = "Mở sẵn: B7_<HoTen>.xlsx (Data Model đã dựng ở nhà) và thư mục Du_lieu_Capstone/"
        for r in p2r[1:]: r.text = ""
        sh.height = Inches(0.9)
    elif sh.has_text_frame and sh.text_frame.text.startswith("Mở sẵn"):
        p = sh.text_frame.paragraphs[0]
        p.runs[0].text = "Mở sẵn: B7_<HoTen>.xlsx (Data Model đã dựng ở nhà) và thư mục Du_lieu_Capstone/"
        for r in p.runs[1:]: r.text = ""
s1.notes_slide.notes_text_frame.text = NOTES[1]

# 2 · Câu hỏi mở buổi và lịch 150 phút
s = content("Câu hỏi mở buổi và lịch 150 phút", R0)
tb(s, L, 1.55, W, 0.95, [[B("\"Một chuỗi cà phê gửi bạn 12 file CSV và một lá thư mơ hồ. Trong 70 phút, bạn đưa được gì cho Ban điều hành?\"")]], size=22)
chip(s, L, 2.55, 4.0, "Tầng 1–5 trên bộ dữ liệu mới", fill=WHITE, line=NAVY, color=NAVY, size=14, name="Tier chip")
SCHED = [("20'", "Ôn tập", "3 chuỗi xương sống, \"3 điều cần nhớ\" mỗi buổi, xếp câu chuyện vào 5 tầng, quiz", "Trả lời, xếp tầng", WHITE, NAVY),
         ("70'", "Làm bài tại lớp", "Kiểm nhanh Data Model đã dựng ở nhà, Brief → Measure → Dashboard → Insight, rồi bài kiểm tra Refresh; nộp file cuối khối", "Tự làm; giảng viên đi vòng", NAVY, WHITE),
         ("40'", "Sửa bài chung", "Theo từng tiêu chí C1–C6, mở bốn câu chuyện ẩn", "Đối chiếu bài của mình", WHITE, NAVY),
         ("20'", "Tổng kết", "Cách nhận feedback cá nhân, nộp lại, lộ trình tiếp theo", "Nghe, hỏi", WHITE, NAVY)]
bw = (W - 3 * 0.12) / 4
for k, (mins, what, detail, who, fill, col) in enumerate(SCHED):
    x = L + k * (bw + 0.12)
    box(s, x, 3.1, bw, 1.95, fill=fill, line=NAVY, lw=1.25, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name=f"Time block {k + 1}")
    tb(s, x + 0.15, 3.18, bw - 0.3, 1.8, [[(mins, {"b": True, "size": 24, "color": col}), (f"  {what}", {"b": True, "size": 15, "color": col})],
                                          [(detail, {"color": col})], [(who, {"i": True, "color": col})]], size=12, space=4)
box(s, L, 5.2, W, 1.5, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Promise box")
tb(s, L + 0.2, 5.28, W - 0.4, 1.35, [[B("Hẹn trước, cuối buổi dùng:")],
    [B("(1) "), "đầu phần làm bài: kiểm nhanh Data Model bạn dựng ở nhà trong B7_<HoTen>.xlsx (từ file khởi đầu B7_KhoiDau_HatViet.xlsx nhận cuối B6); mọi chặng sau làm trên file này"],
    [B("(2) "), "cuối phần làm bài: file tháng mới Sales_2025-12.csv để Refresh trên chính file của bạn"],
    [B("(3) "), "bốn câu chuyện cài sẵn trong dữ liệu Hạt Việt: tự tìm, phần sửa bài mở cả bốn  ·  ", B("(4) "), "nhận xét chi tiết gửi riêng từng bạn sau buổi"]], size=12, space=3)
footnote(s, "Brief: Brief/Capstone_Brief_HatViet.pdf (thư khách hàng, mục \"Dữ liệu được cung cấp\")")
notes(s, 2)

# 3 · Chia phần 1
notes(section("1. Ôn tập: ba chuỗi, ba điều mỗi buổi, năm tầng"), 3)

# 4 · Bản đồ 7 viên gạch và ba chuỗi xương sống
s = content("Bản đồ 7 viên gạch và ba chuỗi xương sống", R1)
BRICKS = ["B1 Dữ liệu tidy (Table)", "B2 Bảng làm giàu + KPI bằng SUMIFS", "B3 Báo cáo Pivot", "B4 Pipeline Power Query tự refresh",
          "B5 Star schema + KPI dictionary", "B6 Dashboard có target/RAG", "B7 Dự án BI end-to-end"]
gw = (W - 6 * 0.1) / 7
for k, t in enumerate(BRICKS):
    x = L + k * (gw + 0.1)
    last = k == 6
    box(s, x, 1.55, gw, 1.0, fill=WHITE if last else NAVY, line=BLUE if last else None, lw=2.25, name=f"Brick B{k + 1}")   # viên gạch đang học: nền trắng viền xanh như B2–B6
    tb(s, x + 0.06, 1.55, gw - 0.12, 1.0, [[(("" if last else "✓ ") + t[:2], {"b": True, "size": 14})], t[3:]],
       size=10, color=INK if last else WHITE, bold=True, anchor="ctr", align="ctr", space=1)
table(s, L, 2.85, [2.45, 1.39, 1.5, 1.2, 1.2, 1.95, 1.38], [
    ["Chuỗi", "B1", "B2", "B3", "B4", "B5", "B6"],
    ["A. Cấu trúc dữ liệu", "Tidy + Table", "Dimension / Measure / Grain", "Pivot", "Unpivot", "Star schema: fact vs lookup", ""],
    ["B. Nối bảng", "$", "XLOOKUP, khóa duy nhất", "", "Merge", "Relationship, 1-*", ""],
    ["C. Tổng hợp có lọc", "", "SUMIFS", "Ô Pivot", "", "Filter context, CALCULATE", "KPI card, CUBEVALUE"],
], size=13, rowh=0.72, bold_first=True)
tb(s, L, 5.95, W, 0.7, [[B("Mỗi buổi để lộ giới hạn của công cụ vừa học, "), "và giới hạn đó là lý do có buổi sau: SUMIFS → Pivot → Power Query → Data Model → Dashboard."]], size=14)
notes(s, 4)

# 5 · Một con số, bốn công cụ (chuỗi C)
s = content("Một con số, bốn công cụ (chuỗi C)", R1)
tb(s, L, 1.5, W, 0.5, [["Cùng một ô kết quả: ", B("Doanh thu tháng 3/2025 của MCI Mart = 269.608.000")]], size=18)
box(s, L + 0.6, 2.35, 4.2, 1.0, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08, name="Spine result")
tb(s, L + 0.6, 2.35, 4.2, 1.0, [[("Một ô kết quả", {"size": 13})], [("269.608.000", {"b": True, "size": 24})]], color=WHITE, anchor="ctr", align="ctr", space=1)
for k, t in enumerate(["Tháng = 3", "Năm = 2025"]):
    x = L + 0.6 + k * 2.2
    chip(s, x, 4.05, 2.0, f"[{t}]", fill=WHITE, line=BLUE, color=BLUE, size=15, name=f"Spine filter {k + 1}", h=0.5)
    arrow(s, x + 1.0, 4.05, x + 1.0, 3.38, color=BLUE, name=f"Spine arrow {k + 1}")
box(s, L + 0.6, 5.1, 4.2, 0.6, fill=ALT, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, name="Spine sum")
tb(s, L + 0.6, 5.1, 4.2, 0.6, "Σ phép tổng", size=15, color=NAVY, bold=True, anchor="ctr", align="ctr")
arrow(s, L + 4.95, 5.4, L + 4.95, 2.85, color=MUTED, w=1.5, name="Spine arrow sum")
tb(s, L + 2.1, 3.45, 1.2, 0.5, "lọc", size=13, color=BLUE, bold=True, anchor="ctr", align="ctr")
table(s, 7.3, 2.35, [0.9, 2.2, 2.34], [
    ["Buổi", "Công cụ", "Gọi tên bộ lọc là"],
    ["B2", "SUMIFS", "tiêu chí (criteria)"],
    ["B3", "Ô Pivot", "tọa độ hàng/cột"],
    ["B5", "Measure Total Revenue", "filter context"],
    ["B6", "CUBEVALUE", "thành viên và Slicer truyền vào"],
], size=14, rowh=0.62, bold_first=True)
tb(s, 7.3, 5.6, 5.44, 0.6, [[B("Cùng một khái niệm, bốn tên.")]], size=18)
notes(s, 5)

# 6 · Ba điều cần nhớ mỗi buổi
s = content("Ba điều cần nhớ mỗi buổi", R1)
table(s, L, 1.5, [0.8, 10.27], [
    ["Buổi", "Ba điều cần nhớ"],
    ["B1", "(1) Tidy data + Table là nền móng · (2) $ cho phép tái sử dụng công thức · (3) Validation chặn lỗi từ gốc; lỗi là tín hiệu"],
    ["B2", "(1) Định nghĩa KPI trước, công thức sau · (2) Biết grain: 6.187 dòng ≠ 3.144 đơn · (3) Mỗi tiêu chí SUMIFS là một bộ lọc; KPI tỷ lệ luôn tổng ÷ tổng"],
    ["B3", "(1) Mỗi ô Pivot = một SUMIFS · (2) Con số bất thường thì drill-down trước khi kết luận · (3) Chọn chart theo câu hỏi, tiêu đề là câu kết luận"],
    ["B4", "(1) Applied Steps tự chạy lại khi Refresh · (2) Ngày và số Việt Nam đổi kiểu bằng Using Locale; Remove Duplicates ở lookup trước khi Merge · (3) Đối soát số dòng và tổng sau mỗi bước"],
    ["B5", "(1) Star schema: fact giữa, lookup quanh, quan hệ 1-* · (2) Measure tính từng ô; KPI tỷ lệ và đếm phân biệt luôn là measure; CALCULATE đổi bộ lọc · (3) KPI dictionary, đối soát với nguồn trước khi dùng"],
    ["B6", "(1) Brief trước, chart sau; thứ bậc KPI → Trend → Detail · (2) Mọi số từ measure, KPI có mốc so sánh và RAG có biểu tượng · (3) Insight theo SCR đã kiểm chứng; dự báo luôn kèm dải tin cậy"],
], size=13, rowh=0.7, bold_first=True)
footnote(s, "Rút gọn từ \"5 điều cần nhớ\" ở slide tổng kết của từng buổi")
notes(s, 6)

# 7 · Thực hành: xếp câu chuyện vào thang 5 tầng
s = content("Thực hành: xếp câu chuyện vào thang 5 tầng", R1)
LADDER = ["Chuyện gì đã xảy ra?", "Ở đâu, khi nào, nhóm nào?", "Vì sao?", "Vậy thì sao, nên làm gì?", "Sắp tới sẽ thế nào?"]
for k, t in enumerate(LADDER):            # tầng 1 ở dưới, tầng 5 ở trên
    y = 5.75 - k * 1.0; x = L + k * 0.25
    box(s, x, y, 3.5, 0.85, fill=NAVY if k == 3 else PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, name=f"Tier {k + 1}")
    tb(s, x + 0.15, y, 3.2, 0.85, [[(f"{k + 1}  ", {"b": True, "size": 20}), (t, {"b": True})]], size=14,
       color=WHITE if k == 3 else NAVY, anchor="ctr")
tb(s, 6.25, 1.5, 6.49, 0.9, [[B("Việc làm (theo cặp, 3 phút): "), "với mỗi câu chuyện, ghi ", B("công cụ đã làm lộ ra nó"), " và ", B("tầng cao nhất bạn đã đưa nó lên"), "."]], size=14)
table(s, 6.25, 2.5, [0.45, 6.04], [
    ["#", "Câu chuyện MCI Mart"],
    ["1", "Tết: doanh thu tăng khoảng 3 tuần trước Tết, giảm sâu trong kỳ nghỉ"],
    ["2", "ST07 Nha Trang cải tạo 10–31/03/2025: tháng 3 chỉ đạt 44,9% target"],
    ["3", "ST12 Biên Hòa khai trương 01/06/2024: YoY tháng 1–5 trống"],
    ["4", "Target lập theo cùng tháng 2024 nên lệch mùa Tết: T1 ~121%, T2 ~83%"],
    ["5", "GM% 2025 (33–35%) cao hơn 2024 (31%) do dataset dùng một bảng giá vốn"],
    ["6", "Cuối tuần cao hơn: Chủ nhật hơn thứ Hai 25,1%"],
], size=13, rowh=0.55, align=["ctr", None])
notes(s, 7)

# 8 · Lời giải: câu chuyện, công cụ, tầng (khung đề + bảng lời giải "Answer …" đè lên, hiện khi bấm; bản _HocVien còn khung đề)
s = content("Lời giải: câu chuyện, công cụ, tầng", R1)
S8_COLS = ["#", "Công cụ làm lộ ra", "Tầng", "Hàm ý hành động (Tầng 4)"]
S8_STORIES = ["1 Tết", "2 ST07", "3 ST12", "4 Target lệch Tết", "5 GM%", "6 Cuối tuần"]
table(s, L, 1.55, [1.75, 4.6, 0.85, 3.87], [S8_COLS] + [[t, "", "", ""] for t in S8_STORIES],   # khung đề (bản học viên giữ lại)
      size=13, rowh=0.68, bold_first=True, name="Exercise frame", align=[None, None, "ctr", None])
S8_ROWS = [
    S8_COLS,
    ["1 Tết", "SUMIFS theo tháng → Pivot nhóm theo ngày, % of total", "1 → 2", "Dự phòng hàng và nhân sự trước Tết"],
    ["2 ST07", "Pivot Cửa hàng × Tháng, Show Details → Revenue vs Target %", "2 → 3", "Ghi nhận sự kiện, không kết luận cửa hàng kém"],
    ["3 ST12", "Đối soát số dòng Cửa hàng × Tháng → YoY trống, like-for-like", "2 → 3", "Báo cáo hai số: toàn chuỗi và like-for-like"],
    ["4 Target lệch Tết", "Calendar 2 năm → measure vs Target → combo Actual vs Target", "3 → 4", "Lập target 2026 theo lịch âm cho các tháng quanh Tết"],
    ["5 GM%", "Measure GM% theo năm; kiểm tra giả định (D2)", "3", "Không kết luận hiệu quả khi chưa kiểm giả định giá vốn"],
    ["6 Cuối tuần", "Pivot theo Thứ → seasonality 7 trong Forecast Sheet", "2 → 5", "Xếp ca và đặt hàng theo nhịp tuần; dự báo kèm dải tin cậy"],
]
ans = table(s, L, 1.55, [1.75, 4.6, 0.85, 3.87], S8_ROWS, size=13, rowh=0.68, bold_first=True, name="Answer table",
            align=[None, None, "ctr", None], fills=opaque(S8_ROWS))
_reveal(s, [ans])
notes(s, 8)

# 9–12 · Quiz
quiz(9, "khóa trùng ở bảng lookup",
     "tblProduct của Hạt Việt có hai dòng cùng SKU = BK03 (giá vốn 23.000, Updated_At 01/11/2023 và 25.000, Updated_At 01/06/2024). Bạn nối 1-* với Sales. Làm gì trước khi nạp vào Data Model?",
     {"A": "Để nguyên, Excel tự chọn dòng mới", "B": "Sort giảm dần theo Updated_At, rồi Remove Duplicates trên cột SKU, giữ dòng hiện hành",
      "C": "Xóa tay dòng cũ trên sheet", "D": "Lấy trung bình hai giá vốn"}, "B", qsize=18)
quiz(10, "KPI tỷ lệ",
     "Dashboard của một học viên: lọc danh mục Bánh ngọt, Gross Margin % là 0,4 điểm phần trăm lệch so với cách tính tay (Doanh thu − COGS) ÷ Doanh thu của danh mục đó. Measure được viết là AVERAGE của cột biên từng dòng. C4 ở level nào, và sửa thế nào?",
     {"A": "Level 3, vì số lệch rất nhỏ", "B": "Level 2: tỷ lệ phải là tổng chia tổng, DIVIDE([Gross Profit],[Total Revenue])",
      "C": "Level 4, vì có dùng measure", "D": "Level 1, vì không dùng Sum"}, "B", qsize=17)
quiz(11, "Target khác grain",
     "Trong mô hình Hạt Việt, Target ở grain Chi nhánh × Tháng. Bạn kéo Product_Name vào hàng của Pivot cùng measure Target. Điều gì xảy ra, và vì sao?",
     {"A": "Target tự chia theo sản phẩm theo tỷ trọng doanh thu", "B": "Mọi sản phẩm hiện cùng một giá trị Target: bảng Target không nối với Product, chỉ nối qua Branch và Calendar",
      "C": "Pivot báo lỗi relationship", "D": "Target bằng 0 cho mọi sản phẩm"}, "B", osize=14)
quiz(12, "số đối soát",
     "Tổng 12 file Sales thô có 110.039 dòng; brief ghi số sạch phải ra 110.028. Chênh 11 dòng. Cách xử lý đúng nhất?",
     {"A": "Xóa 11 dòng trùng trên sheet sau khi nạp",
      "B": "Remove Duplicates trong query (sau Trim và UPPERCASE), và ghi vào nhật ký đối soát: \"11 dòng trùng tuyệt đối, mỗi file 2025 một dòng\"",
      "C": "Bỏ qua, chênh 0,01% là nhỏ", "D": "Giữ nguyên số 110.039, vì đó là số của nguồn"}, "B", osize=13)

# 13 · Chia phần 2: luật chơi 70 phút (bảng chặng cần chỗ nên dùng layout nội dung)
s = content("2. Làm bài tại lớp: 6 chặng, 1 file, 70 phút", R2)
table(s, L, 1.45, [0.8, 3.4, 1.15, 0.8, 4.92], [
    ["Chặng", "Việc", "Tiêu chí", "Phút", "Số khóa"],
    ["0", "Kiểm nhanh Data Model đã dựng ở nhà", "C3 (nền)", "2,5", "Kiem_tra_KhoiDau 15/15 ✔ · 110.028 dòng · 5.733.508.000"],
    ["1", "Brief", "C1", "10", "4–5 câu hỏi, mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh"],
    ["2", "Measure dẫn xuất và KPI Card", "C4", "17", "Tháng 1/2025: 236.751.800 · 2.772 đơn · AOV 85.408 · GM 66,9%"],
    ["3", "Dashboard", "C5", "20", [B("Thẻ Doanh thu tháng 1: 86,6% target ✘", INK)]],
    ["4", "Insight SCR", "C6", "10", "2 câu SCR có con số, kiểm chứng, đề xuất"],
    ["5", "Bài kiểm tra Refresh, nộp file", "C2", "10", [B("116.127 dòng · 6.071.589.500 VNĐ", INK)]],
], size=13, rowh=0.5, align=["ctr", None, "ctr", "ctr", None])
box(s, L, 5.05, W, 0.55, fill=PALE, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, name="Pre-class box")
tb(s, L + 0.2, 5.05, W - 0.4, 0.55, [[B("Việc trước buổi (giao cuối B6): "), "xem video hướng dẫn B7, dựng Data Model trên B7_KhoiDau_HatViet.xlsx theo sheet Huong_dan, lưu thành B7_<HoTen>.xlsx. ",
                                        "Chưa xong: giơ tay ở chặng 0, nhận file đã có mô hình."]], size=13, anchor="ctr")
STAGES = ["0 Kiểm mô hình", "1 Brief", "2 Measure", "3 Dashboard", "4 Insight", "5 Refresh · Nộp"]
cw = (W - 5 * 0.1) / 6
for k, t in enumerate(STAGES):
    chip(s, L + k * (cw + 0.1), 5.7, cw, t, fill=NAVY if k in (1, 2, 3, 4) else WHITE, line=NAVY,
         color=WHITE if k in (1, 2, 3, 4) else NAVY, size=13, name=f"Stage {k}", h=0.4)
tip(s, L, 6.2, W, 0.55, "Ra khác số khóa: quay lại tìm nguyên nhân, đừng chạy tiếp. Hết giờ chặng nào: nộp phần đã có.", size=14)
notes(s, 13)

# 14 · Chặng 0: kiểm nhanh Data Model đã dựng ở nhà (+ ba sheet có sẵn, phiếu lý lịch query Sales)
s = content("Chặng 0: kiểm nhanh Data Model đã dựng ở nhà", R2)
tb(s, L, 1.42, 6.65, 1.55, [
    [B("B7_<HoTen>.xlsx: "), "file khởi đầu B7_KhoiDau_HatViet.xlsx nhận cuối B6 (Power Query + Calendar), bạn đã dựng thêm Data Model ở nhà. Mọi chặng hôm nay làm và nộp trên file này."],
    [B("Ba sheet có sẵn: "), "Huong_dan (các bước làm ở nhà) · Kiem_tra_KhoiDau (15 dòng tự kiểm mô hình, mỗi quan hệ một dòng) · Doi_soat (đọc thẳng Data Model, dùng ở Chặng 5)."],
    [B("Kiểm trong 2,5 phút: "), "Kiem_tra_KhoiDau 15/15 ✔ · 7 quan hệ 1-* · Calendar đã Mark as Date Table · DataFolder = thư mục Du_lieu_Capstone, có dấu \\ ở cuối; ", B("chưa Refresh.", BAD_TXT)],
    [B("6 measure cơ sở: "), "5 KPI (Total Revenue · Total COGS · Total Commission · Orders · Total Target) + Sales Rows (đếm dòng đối soát)."],
    [B("Còn ✘ hoặc chưa dựng xong: ", BAD_TXT), "nhận B7_KhoiDau_DaCoMoHinh.xlsx, lưu thành tên mình, làm tiếp."],
], size=10, space=2)
shot(s, 8.45, 4.52, 4.29, 2.2, "Applied Steps của query Sales", "bản sao B7_KhoiDau_HatViet.xlsx · Power Query Editor · query Sales", "S14a_applied_steps_sales.png")
shot(s, 8.45, 1.45, 4.29, 2.98, "Diagram View đủ 7 quan hệ", "GiangVien/B7_KhoiDau_DaCoMoHinh.xlsx · Power Pivot · Diagram View", "S14b_star_schema.png")
table(s, L, 3.05, [0.27, 1.95, 0.53, 2.05, 1.85], [
    ["#", "Bước (1–7 query Sales · 8 tblProduct · 9 Target)", "Học ở", "Vì sao có", "Nếu thiếu"],
    ["1", "From Folder, Combine, tham số DataFolder", "B4", "Gom 12 file; đổi máy không sửa query", "Lỗi không tìm thấy nguồn khi đổi máy"],
    ["2", "Using Locale Order_Time", "B4", "Ngày dạng chữ Việt Nam", "Ngày đảo tháng/ngày hoặc lỗi"],
    ["3", "Using Locale Unit_Price", "B4", "\"45.000\"", "Giá thành 45 thay vì 45.000"],
    ["4", "Trim Branch_Code", "B4", "18 dòng/file dính dấu cách; thô có 20 mã cho 10 chi nhánh", "20 mã chi nhánh; Merge không khớp"],
    ["5", "UPPERCASE SKU", "B4", "5 dòng/file viết thường", "Dòng bán không nối được tblProduct"],
    ["6", "Remove Duplicates (sau 4, 5)", "B4", "1 dòng trùng/file 2025 (11 dòng)", "Dòng và doanh thu đếm đôi"],
    ["7", [B("Thêm cột Order_Date", INK), " (ngày của Order_Time)"], "B4, B5", "Quan hệ với Calendar[Date] cần cột ngày không có giờ", "Không nối được Calendar; số theo tháng ra một giá trị lặp"],
    ["8", "tblProduct: giữ Updated_At mới nhất", "B4, B5", "BK03 trùng khóa (giá vốn 23.000 và 25.000)", "Không tạo được quan hệ 1-*"],
    ["9", "Target: bỏ dòng tổng, Unpivot tháng", "B4", "Dòng 3 là tiêu đề, tháng dạng cột", "Target gấp đôi hoặc không nối Calendar"],
], size=8.5, rowh=0.3, align=["ctr", None, "ctr", None, None])
footnote(s, "Ảnh: B7_KhoiDau_HatViet.xlsx (Power Query Editor, query Sales) · Diagram View sau khi dựng đủ 7 quan hệ")
flow(s, F_FILE)
notes(s, 14)

# 15 · Chặng 1: viết brief (C1)
s = content("Chặng 1: viết brief (chấm C1)", R2)
numbered(s, L, 1.55, 6.6, 4.3, [
    "Đọc lại thư khách hàng trong Brief/Capstone_Brief_HatViet.pdf.",
    ["Tạo sheet ", B("Brief"), " trong B7_<HoTen>.xlsx: ", B("người xem"), ", ", B("4–5 câu hỏi"), " (mỗi câu đủ chỉ số · chiều · thời gian · mốc so sánh), ",
     B("tần suất refresh"), ", ", B("quyết định"), " dashboard hỗ trợ."],
    ["Thêm một mục ", B("\"Dữ liệu chưa trả lời được\""), " (C1 Level 4)."],
    "Đổi cặp với bạn bên cạnh: câu nào còn là chủ đề thì gạch và viết lại.",
], size=16, space=12)
box(s, 8.5, 1.55, 4.24, 5.1, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.03, name="Check box")
tb(s, 8.7, 1.65, 3.84, 0.4, "Sheet Brief: 4 mục + 1", size=16, color=NAVY, bold=True)
table(s, 8.7, 2.1, [3.84], [["Mục"], ["Người xem"], ["Câu hỏi (4–5)"], ["Tần suất refresh"], ["Quyết định"],
                            [[B("Dữ liệu chưa trả lời được", BAD_TXT)]]], size=14, rowh=0.42, name="Brief frame")
tb(s, 8.7, 4.75, 3.84, 1.8, [[B("Kiểm tra")], "Không câu nào bắt đầu bằng \"Xem...\" hoặc \"Phân tích...\".", "Mỗi câu có mốc so sánh."], size=14, space=6)
footnote(s, "Thư khách hàng: Brief/Capstone_Brief_HatViet.pdf (trang 1)")
flow(s, F_BRIEF)
notes(s, 15)

# 16 · Chặng 2: measure dẫn xuất và KPI Card (C4)
s = content("Chặng 2: measure dẫn xuất và KPI Card (chấm C4)", R2)
numbered(s, L, 1.45, 6.25, 2.4, [
    ["Trong Data Model, viết các measure ", B("dẫn xuất"), " từ 5 measure KPI cơ sở dựng ở nhà (Sales Rows chỉ để đối soát): AOV · GM % · Net GM % · Revenue vs Target % · Revenue YoY % · Revenue LFL YoY %."],
    ["Tạo sheet ", B("KPI_Cards"), ": mỗi KPI một thẻ (công thức · grain · dimensions · target)."],
    [B("Trợ giúp: "), "Revenue PY · Revenue LFL · Revenue LFL PY · Target Guard; tách measure hoặc viết logic ngay trong measure dẫn xuất."],
    [B("Đối soát tháng 1/2025"), ": so measure với số nguồn trong Kiem_tra_KhoiDau; tính tay AOV = Revenue ÷ Orders; GM % = (Revenue − COGS) ÷ Revenue."],

], size=11, space=5)
table(s, L, 3.9, [1.8, 1.1, 1.75, 1.6], [
    ["Tháng 1/2025", "Số khóa", "Tháng 1/2025", "Số khóa"],
    ["Doanh thu", "236.751.800", "GM %", "66,9% (0,6686)"],
    ["Số đơn", "2.772", "Hoa hồng", "6.758.295"],
    ["AOV", "85.408", "GM % sau hoa hồng", "64,0% (0,6400)"],
    ["COGS", "78.462.000", "Target", "273.400.000"],
    ["Revenue vs Target %", [B("86,6% ✘", BAD_TXT)], "", ""],
], size=11, rowh=0.32, align=[None, "r", None, "r"], name="Key numbers")
shot(s, 8.14, 1.45, 4.6, 3.45, "KPI_Cards: tên measure và cột đối soát", "GiangVien/B7_Mau_GiangVien.xlsx · KPI_Cards · A4:A15 và H4:K15 (ẩn tạm B:G)", "S16_kpi_card.png")
tip(s, L, 5.95, W, 0.75, "Tỷ lệ luôn là tổng chia tổng; Revenue lấy từ Sales[Unit_Price], không lấy giá ở lookup.", size=14)
footnote(s, "Ảnh: sheet KPI_Cards của bản mẫu · Số trên ảnh theo định dạng Mỹ (236,751,800 = 236.751.800)")
flow(s, F_MEASURE)
notes(s, 16)

# 17 · Chặng 3: dashboard cho Ban điều hành (C5)
s = content("Chặng 3: dashboard cho Ban điều hành (chấm C5)", R2)
tb(s, L, 1.42, 4.7, 0.5, [[B("Bố cục KPI → Trend → Detail, "), "5–8 visual, mỗi visual trả lời đúng một câu của brief"]], size=11)
table(s, L, 2.0, [0.25, 2.65, 1.05, 0.75], [
    ["#", "Visual", "Nguồn", "Trả lời"],
    ["1", "Hàng thẻ KPI (Doanh thu · Đơn · AOV · GM % · Net GM %) kèm mốc target và RAG", "CUBEVALUE", "Q1"],
    ["2", "Combo: Actual (cột) vs Target (đường nét đứt) theo tháng", "PivotChart", "Q1, Q2"],
    ["3", "Bar: Revenue vs Target % theo chi nhánh, màu RAG", "PivotChart", "Q2"],
    ["4", "Line: GM % trước và sau hoa hồng theo kênh, theo tháng", "PivotChart", "Q3"],
    ["5", "Cột: YoY toàn chuỗi so với like-for-like, T9–T11", "CUBEVALUE", "Q4"],
], size=9.5, rowh=0.4, align=["ctr", None, None, "ctr"])
tb(s, L, 4.85, 4.7, 1.9, [
    [B("RAG: "), ("✔", {"b": True, "color": GOOD}), " Đạt ≥ 100% · ", ("▲", {"b": True, "color": WARN_TXT}), " Cảnh báo 90% đến dưới 100% · ",
     ("✘", {"b": True, "color": BAD_TXT}), " Không đạt dưới 90%. Luôn kèm biểu tượng và chữ."],
    [B("Slicer: "), "tối thiểu 2, Tháng và một chiều khác (Kênh hoặc Chi nhánh); bản mẫu có 3. Nối mọi visual cần lọc: Pivot qua ", B("Report Connections"),
     ", thẻ CUBEVALUE qua tên Slicer. Tiêu đề chart là ", B("câu kết luận"), "."],
], size=10.5, space=5)
tb(s, 6.5, 5.65, 6.24, 1.1, [
    [B("Số khóa: "), "tháng 1/2025: thẻ Doanh thu 236.751.800, ", B("86,6% ✘", BAD_TXT), "; tháng 2: ", B("105,4% ✔", GOOD), "; tháng 3: ", B("97,9% ▲", WARN_TXT), "."],
    [B("Tối thiểu để nộp: "), "hàng thẻ KPI (visual 1) và một chart xu hướng."],
], size=11, space=4)
# Sơ đồ khái niệm: không dùng ảnh dashboard có lời giải trước khi học viên nộp bài.
for y, height, label, detail in [
    (1.5, 1.05, "KPI", "Chỉ số chính · mốc so sánh · trạng thái RAG"),
    (2.75, 1.15, "TREND", "Xu hướng theo thời gian · Actual và Target"),
    (4.1, 1.15, "DETAIL", "Chi tiết theo chiều phân tích của brief"),
]:
    box(s, 6.5, y, 6.24, height, fill=PALE, line=NAVY, name=f"Dashboard concept {label}")
    tb(s, 6.7, y + 0.12, 5.8, 0.3, [[B(label)]], size=16)
    tb(s, 6.7, y + 0.52, 5.8, 0.42, [detail], size=13)
footnote(s, "Sơ đồ bố cục khái niệm · Chọn visual theo câu hỏi của brief")
flow(s, F_DASH)
# Chặn ảnh hoặc kết luận cũ vô tình trở lại slide giao bài.
assert not any(sh._element.tag.endswith("}pic") for sh in s.shapes), "Slide 17 không được chứa ảnh dashboard mẫu"
s17_text = " ".join(sh.text for sh in s.shapes if sh.has_text_frame)
assert not any(term in s17_text for term in ("bão miền Trung", "HV10", "16.4%", "16,4%", "khai trương 01/09")), "Slide 17 làm lộ câu chuyện ẩn"
notes(s, 17)

# 18 · Chặng 4: insight SCR (C6)
s = content("Chặng 4: insight SCR (chấm C6)", R2)
for k, (lab, body) in enumerate([
    ("S (Situation)", "Con số có mốc so sánh."),
    ("C (Complication)", "Nguyên nhân bạn đã kiểm chứng bằng thao tác trên dashboard (lọc, drill-down), không phải đoán."),
    ("R (Resolution)", "Đề xuất cho đúng người (Ban điều hành, Giám đốc Vận hành)."),
]):
    card(s, L + k * 3.73, 1.55, 3.61, 2.2, lab, [body], size=16, name=f"SCR {k + 1}")
tb(s, L, 4.0, W, 2.7, [
    ["Viết ", B("2 insight"), " vào sheet ", B("Insight"), ", xếp theo tác động kinh doanh ước lượng (C6 Level 4)."],
    [B("Gợi ý tìm: "), "thư khách hàng nhắc \"một chi nhánh mới và vài thay đổi trong menu và cách bán hàng\". Hỏi \"chi nhánh nào dưới 90% target, và vì sao?\"."],
    [B("Tối thiểu để nộp: "), "1 insight có đủ S–C–R."],
], size=16, space=12, bullet=True)
flow(s, F_INSIGHT)
notes(s, 18)

# 19 · Chặng 5: bài kiểm tra Refresh và nộp file (C2)
s = content("Chặng 5: bài kiểm tra Refresh và nộp file (chấm C2)", R2)
tb(s, L, 1.45, 5.93, 0.45, [[B("Mục đích: "), "chứng minh pipeline chạy lại không cần sửa tay khi có dữ liệu tháng mới."]], size=13)
numbered(s, L, 2.0, 5.93, 3.85, [
    [B("Ghi trước"), " số hiện tại của query Sales: 110.028 dòng, 5.733.508.000 VNĐ, vào sheet ", B("Doi_soat"), " (cột C đọc thẳng Data Model; chép số sang cột D \"TRƯỚC Refresh\")."],
    ["Giảng viên đưa file ", B("Sales_2025-12.csv"), " (tháng 12/2025, chưa ai từng thấy)."],
    ["Thả vào thư mục ", B("Du_lieu_Capstone\\Sales\\"), " (DataFolder trỏ tới Du_lieu_Capstone\\, query Sales đọc thư mục con Sales)."],
    [B("Data → Refresh All."), " Không mở Power Query Editor, không sửa bước nào."],
    ["Ghi số mới vào cột E \"SAU Refresh\". Kết quả đúng: ", B("116.127 dòng, 6.071.589.500 VNĐ"), " (tháng 12 thêm 6.099 dòng, 338.081.500 VNĐ)."],
    [B("Lưu file và nộp"), " B7_<HoTen>.xlsx tại hocvien.mcivietnam.com."],
], size=12, space=6)
shot(s, 7.8, 1.45, 2.95, 4.4, "Thư mục Du_lieu_Capstone\\Sales\\ có 13 file, Sales_2025-12.csv tô viền", "Windows Explorer · bản sao thư mục Du_lieu_Capstone/Sales", "S19a_folder_sales.png")
shot(s, 10.85, 1.45, 1.89, 4.4, "Queries & Connections sau Refresh: Sales 116.127 rows loaded", "bản sao file khởi đầu sau Refresh · Queries & Connections", "S19b_refresh_116127.png")
tip(s, L, 5.95, W, 0.75, "Chấm: chạy sạch, số khớp, không sửa tay → C2 Level 3. Phải sửa tay một bước → Level 2.", size=14)
footnote(s, "Ảnh: Du_lieu_Capstone/Sales/ (Windows Explorer) · file khởi đầu sau Refresh (Queries & Connections)")
flow(s, F_REFRESH, F_SUBMIT)
notes(s, 19)

# 20 · Chia phần 3
notes(section("3. Sửa bài chung: lỗi hay gặp, cách làm đúng",
              "Phần làm bài để lại trong tay bạn một file đã nộp. Phần này đi qua lỗi hay gặp theo từng tiêu chí C1–C6, để bạn đối chiếu bài của mình."), 20)

# 21 · Sửa C1 (brief mẫu là lời giải "Answer …" đè lên khung đề; bản _HocVien còn khung để tự đối chiếu)
s = content("Sửa C1: brief tốt và brief còn là chủ đề", R3)
S21_ITEMS = ["Người xem", "Câu hỏi (4–5)", "Tần suất refresh", "Quyết định", [B("Dữ liệu chưa trả lời được", BAD_TXT)]]
table(s, L, 1.5, [2.4, 8.67], [["Mục", "Brief của bạn: tự đối chiếu từng mục"]] + [[t, ""] for t in S21_ITEMS],
      size=13, rowh=0.5, bold_first=True, name="Exercise frame")
S21_ROWS = [
    ["Mục", "Brief mẫu: Hạt Việt Coffee"],
    ["Người xem", "Lan Phương, Giám đốc Vận hành, và Ban điều hành họp cuối năm"],
    ["Câu hỏi", [B("Q1 ", INK), "Doanh thu tháng 11/2025 đạt bao nhiêu % target, so với tháng 10 và cùng kỳ 2024? · ", B("Q2 ", INK),
                 "Chi nhánh nào dưới 90% target trong tháng 10 và 11/2025? · ", B("Q3 ", INK),
                 "Biên lợi nhuận gộp sau hoa hồng theo kênh bán thay đổi thế nào từ tháng 1 đến tháng 11/2025? · ", B("Q4 ", INK),
                 "Tăng trưởng YoY tháng 9–11/2025 của chuỗi là bao nhiêu, và còn bao nhiêu nếu bỏ chi nhánh khai trương trong năm?"]],
    ["Tần suất refresh", "Hằng tháng, khi phòng Vận hành xuất file POS mới"],
    ["Quyết định", "Chi nhánh và kênh nào cần can thiệp; điều chỉnh target 2026; chính sách kênh giao hàng"],
    [[B("Dữ liệu chưa trả lời được", BAD_TXT)], "Gần hai phần ba dòng bán không có Customer_ID, nên không biết khách ngoài thẻ là ai"],
]
table(s, L, 1.5, [2.4, 8.67], S21_ROWS, size=13, rowh=0.5, bold_first=True, name="Answer brief sample", fills=opaque(S21_ROWS))
_reveal(s, [sh for sh in s.shapes if sh.name.startswith("Answer")])
fill_line(s, L, 5.65, W, 1.05, "Lỗi hay gặp lúc đi vòng",
          "ví dụ: \"câu hỏi chỉ là chủ đề\" · \"thiếu mốc so sánh\" · \"visual không trả lời câu nào\"")
notes(s, 21)

# 22 · Sửa C2 và C3: mô hình các bạn dựng ở nhà
s = content("Sửa C2 và C3: mô hình các bạn dựng ở nhà", R3)
tb(s, L, 1.42, W, 0.72, [
    [B("C2 (Refresh): "), "bài của bạn ở Slide 19 thuộc nhóm nào: chạy sạch · báo lỗi · ra số khác? Lỗi phổ biến: DataFolder thiếu dấu \\ ở cuối hoặc trỏ vào Sales thay vì Du_lieu_Capstone (báo không tìm thấy nguồn); thả file tháng 12 sai thư mục (số không đổi)."],
    [B("C3 (Star schema): "), "7 quan hệ đều 1-*, bộ lọc chảy từ lookup xuống fact."],
], size=12, space=3)
table(s, L, 2.2, [2.15, 1.85, 2.4], [
    ["Từ (lookup, duy nhất)", "Đến (fact)", "Cột nối"],
    ["tblProduct", "Sales", "SKU"],
    ["tblBranch", "Sales và Target_2025", "Branch_Code"],
    ["tblChannel", "Sales", "Channel_Code"],
    ["tblCustomer", "Sales", "Customer_ID"],
    ["Calendar (01/01/2024–31/12/2025, Mark as Date Table)", "Sales và Target_2025", "Order_Date · Ngay_Dau_Thang → Date"],
], size=11, rowh=0.34, bold_first=True)
tb(s, L, 4.55, 6.4, 0.3, "Lỗi hay gặp ở mô hình", size=12, color=BAD_TXT, bold=True)
tb(s, L, 4.88, 6.4, 1.85, [
    [B("Grain Target: "), "Target_2025 chỉ nối tblBranch và Calendar. Quên nối Calendar thì Target tháng 1 ra cả năm 3.167.400.000. Kéo Product_Name cùng Total Target: mọi sản phẩm một số (C3 Level 4)."],
    [B("Calendar thiếu tháng 12: "), "Calendar có sẵn phủ đến 31/12/2025; tự thay bằng bảng ngày dừng ở 30/11/2025 thì tháng 12 lọt ra ngoài, số thiếu mà không báo lỗi."],
    [B("BK03: "), "quan hệ Sales–tblProduct báo trùng khi nối nhầm cột, hoặc query tblProduct mất bước giữ Updated_At mới nhất (bước 8)."],
    [B("Customer_ID trống "), "= khách không dùng thẻ: giữ nguyên, nối vào tblCustomer thành (Blank)."],
], size=11, space=3, bullet=True)
shot(s, 8.3, 2.2, 4.44, 4.5, "Pivot Product_Name × Total Target: giá trị lặp", "GiangVien/B7_Mau_GiangVien.xlsx · Pivot_Target · A5:C20", "S22_target_lap.png")
footnote(s, "Ảnh: sheet Pivot_Target của bản mẫu (Product_Name × Total Target)")
notes(s, 22)

# 23 · Sửa C4
s = content("Sửa C4: measure theo tầng và phép thử tính tay", R3)
table(s, L, 1.45, [0.85, 1.65, 3.8], [
    ["Tầng", "Measure", "Định nghĩa"],
    ["Cơ sở", "Total Revenue", ["Qty × Unit_Price × (1 − Discount_Pct/100), ", B("Unit_Price từ Sales", INK)]],
    ["Cơ sở", "Total COGS", "Qty × Unit_Cost (từ tblProduct)"],
    ["Cơ sở", "Total Commission", "Doanh thu dòng × Commission_Rate (tỷ lệ: 0,25 = 25%)"],
    ["Cơ sở", "Orders", "Đếm Order_ID khác nhau"],
    ["Cơ sở", "Total Target", "Tổng Target_2025"],
    ["Đối soát", "Sales Rows", "Đếm dòng Sales (110.028); không phải KPI"],
    ["Trợ giúp", "Target Guard", ["Total Target; ", B("BLANK", INK), " khi lọc Kênh, Sản phẩm, Khách"]],
    ["Dẫn xuất", "AOV", "Total Revenue ÷ Orders"],
    ["Dẫn xuất", "GM %", "(Revenue − COGS) ÷ Revenue"],
    ["Dẫn xuất", "Net GM %", "(Revenue − COGS − Commission) ÷ Revenue"],
    ["Dẫn xuất", "Revenue vs Target %", "Total Revenue ÷ Target Guard"],
    ["So sánh", "Revenue YoY %", "(Revenue − PY) ÷ PY; PY: SAMEPERIODLASTYEAR"],
    ["So sánh", "Revenue LFL YoY %", "Như YoY, chỉ chi nhánh mở trước 2025 (bỏ HV10)"],
], size=10, rowh=0.3, fills={(i, 0): PALE for i in range(8, 12)}, colors={(r, c): MUTED for r in (6, 7) for c in range(3)})
shot(s, 8.14, 1.45, 4.6, 3.45, "hộp Measure của Net GM %", "GiangVien/B7_Mau_GiangVien.xlsx · Power Pivot · hộp Measure (Net GM %)", "S23_measure.png")
fill_line(s, 8.14, 5.0, 4.6, 0.95, "Lỗi hay gặp lúc đi vòng", "ví dụ: \"dùng AVERAGE cho AOV\" · \"quên hoa hồng\" · \"giá ở lookup\"", size=11)
tip(s, L, 6.05, W, 0.62, "Phép thử C4 trên bản mẫu: lọc một danh mục, tổng doanh thu ÷ số đơn tính tay, so với AOV. Lệch là Level 2, kể cả khi mọi KPI dạng tổng đều đúng.", size=12)
footnote(s, "Ảnh: Power Pivot, hộp Measure của Net GM % · Định nghĩa: brief, mục \"Thuật ngữ nghiệp vụ\"")
notes(s, 23)

# 24 · Sửa C5
s = content("Sửa C5: thứ bậc, RAG, Slicer và phát hành", R3)
tb(s, L, 1.45, 6.6, 4.2, [
    [B("Bài kiểm tra 5 giây: "), "thấy KPI chính, biết đạt hay chưa, lọc được bằng Slicer."],
    [B("Thứ bậc "), "KPI → Trend → Detail; 5–8 visual; mỗi visual một câu của brief."],
    [B("RAG: "), ("✔", {"b": True, "color": GOOD}), " ≥ 100% · ", ("▲", {"b": True, "color": WARN_TXT}), " 90% đến dưới 100% · ",
     ("✘", {"b": True, "color": BAD_TXT}), " dưới 90%; luôn kèm biểu tượng và chữ."],
    [B("Slicer nối đúng visual: "), "Pivot qua Report Connections, thẻ CUBEVALUE qua tên Slicer. Bản mẫu: Slicer Tháng chỉ nối PT_Kenh; hai chart xu hướng theo tháng chỉ nối Kênh và Chi nhánh (trục đã là tháng); cột RAG chi nhánh nghe Tháng và Kênh, không nghe Chi nhánh. ",
     B("Lỗi", BAD_TXT), " là visual cần lọc mà không nối."],
    [B("Phát hành (C5 Level 4): "), "ẩn sheet kỹ thuật · ", B("Protect Sheet"), " (bỏ Locked của Slicer, tick Use PivotTable & PivotChart) · bật ",
     B("Refresh on open"), " · alt text cho chart."],
], size=12.5, space=7, bullet=True)
fill_line(s, L, 5.75, 6.6, 0.95, "Lỗi hay gặp lúc đi vòng", "ví dụ: \"thẻ KPI không có target\" · \"Slicer không lọc thẻ KPI\" · \"pie 3D\"")
shot(s, 8.55, 1.5, 4.19, 5.2, "Hộp Protect Sheet, tick Use PivotTable & PivotChart", "GiangVien/B7_Mau_GiangVien.xlsx · Dashboard · Unprotect Sheet (không mật khẩu) → Protect Sheet", "S24_protect_sheet.png")
footnote(s, "Ảnh: bản mẫu, sheet Dashboard · Review → Protect Sheet")
notes(s, 24)

# 25 · Sửa C6 (1): hai câu chuyện mẫu (khung "Insight của bạn" + hai mẫu "Answer …" đè lên)
s = content("Sửa C6 (1): insight theo SCR, hai câu chuyện mẫu", R3)
for k in range(2):
    card(s, L + k * 5.62, 1.55, 5.45, 5.15, f"Insight {k + 1} của bạn: tự đối chiếu", [[B("S: ")], [B("C: ")], [B("R: ")]],
         size=16, name=f"Exercise frame {k + 1}", space=40)
STORY = [
    ("Mẫu 1, kênh giao hàng (Q3)", [
        [B("S: "), "Tỷ trọng doanh thu kênh giao hàng tăng từ ", B("11,8%", INK), " (T1/2025) lên ", B("34,0%", INK), " (T11/2025)."],
        [B("C: "), "GM % toàn chuỗi trước hoa hồng tăng từ ", B("66,9%", INK), " lên ", B("69,0%", INK), ", nhưng sau hoa hồng (22–25%) giảm từ ", B("64,0%", INK), " xuống ",
         B("60,8%", BAD_TXT), ". AOV tháng 11: GRAB 106.030, SHOPEE 105.413, DINE 87.483, TAKE 81.580."],
        [B("R: "), "Đàm phán hoa hồng, giá menu riêng cho app, giới hạn voucher; theo dõi biên sau hoa hồng, không chỉ doanh thu. Gửi Giám đốc Vận hành."]]),
    ("Mẫu 2, HV10 khai trương (Q4)", [
        [B("S: "), "YoY toàn chuỗi tháng 11 là ", B("26,9%", INK), ", nhưng bỏ HV10 chỉ còn ", B("16,4%", BAD_TXT), "."],
        [B("C: "), "HV10 Cần Thơ khai trương 01/09/2025 nên không có cùng kỳ; đạt target T9 64,8% · T10 94,4% · T11 113,5%. YoY toàn chuỗi T9 21,3% vs like-for-like 15,5%; T10 15,7% vs 7,4%."],
        [B("R: "), "Báo cáo hai số (toàn chuỗi và like-for-like); theo dõi HV10 theo đường tăng dần, không so với chi nhánh trưởng thành."]]),
]
n0 = len(s.shapes)
for k, (title, body) in enumerate(STORY):
    card(s, L + k * 5.62, 1.55, 5.45, 5.15, title, body, size=16, name=f"SCR story {k + 1}", space=12)
_reveal(s, as_answer(s, n0))
footnote(s, "Thao tác kiểm chứng trên sheet Dashboard của bản mẫu: Slicer Kênh (mẫu 1), Slicer Chi nhánh (mẫu 2)")
notes(s, 25)

# 26 · Sửa C6 (2): hai câu chuyện còn lại (khung đề + bảng "Answer …" đè lên)
s = content("Sửa C6 (2): hai câu chuyện còn lại", R3)
S26_W = [0.4, 2.35, 2.95, 2.05, 0.75, 2.57]
S26_HEAD = ["#", "Câu chuyện", "Bằng chứng", "Công cụ phát hiện", "Tầng gợi ý", "Đề xuất hợp lý"]
fr = table(s, L, 1.5, S26_W, [S26_HEAD, ["2", "", "", "", "", ""], ["4", "", "", "", "", ""]],
           size=12, rowh=0.5, align=["ctr", None, None, None, "ctr", None], name="Exercise frame")
for i in (1, 2): fr.table.rows[i].height = Inches(0.85)    # chỗ trống để học viên ghi; bảng lời giải (cao hơn) che kín
S26_ROWS = [
    S26_HEAD,
    ["2", [B("Bão miền Trung 07–20/10/2025", INK), ": HV04, HV05, HV06 đóng cửa 07–09/10, hạn chế đến 20/10"],
     "Đạt target tháng 10: HV04 73,9% · HV05 86,1% · HV06 75,5%; 6 chi nhánh còn lại (không tính HV10) 107,4%. Tháng 11: 106,2% · 107,6% · 100,9%",
     "Pivot Chi nhánh × Tháng, drill xuống ngày; Revenue vs Target % theo Region", "2 → 3",
     "Không kết luận chi nhánh kém; ghi nhận sự kiện, cân nhắc điều chỉnh target, kế hoạch dự phòng mùa bão"],
    ["4", [B("Cold Brew ra mắt 01/06/2025", INK), " ăn một phần vào Cà phê sữa đá"],
     "Tỷ trọng trong Cà phê T6 7,0% → T11 22,0%; CF02 30,8% (T5) → 19,5% (T11); GM% nhóm Cà phê 71,7% (T6) → 73,6% (T11)",
     "Pivot Sản phẩm × Tháng, % of Column Total; measure GM% theo nhóm", "3 → 4",
     "Đẩy mạnh Cold Brew (biên cao); cân nhắc cannibalization khi định giá và khuyến mãi"],
]
table(s, L, 1.5, S26_W, S26_ROWS, size=12, rowh=0.5, align=["ctr", None, None, None, "ctr", None], name="Answer stories", fills=opaque(S26_ROWS))
_reveal(s, [sh for sh in s.shapes if sh.name.startswith("Answer")])
tb(s, L, 5.65, W, 0.5, [[B("Hiệu ứng nền (không phải câu chuyện chính): "), "Tết 10/02/2024 và 29/01/2025 (target lập theo cùng tháng 2024 nên lệch mùa); cà phê tăng giá 5% từ 01/07/2025; cuối tuần cao hơn."]], size=12)
tip(s, L, 6.2, W, 0.55, "Câu chuyện nào các bạn tự tìm thấy, câu nào đi qua mà không để ý?", size=14)
notes(s, 26)

# 27 · Chia phần 4
notes(section("4. Cách chấm, nhận feedback và lộ trình tiếp theo"), 27)

# 28 · Cách chấm
s = content("Cách chấm: D1–D4, Level và nộp lại", R4)
table(s, L, 1.5, [2.85, 3.45, 1.0], [
    ["Năng lực", "Qua sản phẩm", "Chấm ở"],
    [[B("D1 ", INK), "Bắt đầu từ câu hỏi"], "Brief có câu hỏi đo lường được", "C1"],
    [[B("D2 ", INK), "Hoài nghi và đối soát"], "Số dòng, tổng, tính tay, số trước/sau Refresh", "C2, C4"],
    [[B("D3 ", INK), "Tự động hóa"], "Query, tham số, Refresh không sửa tay", "C2"],
    [[B("D4 ", INK), "Truyền đạt insight"], "SCR, kiểm chứng, đề xuất", "C6"],
], size=14, rowh=0.7, align=[None, None, "ctr"])
for k, (title, body, fill, line, col) in enumerate([
    ("Hoàn thành khóa · Level 3 Builder", "Không tiêu chí nào Level 1, C2 ≥ 3, C5 ≥ 3", GOOD_BG, GOOD, GOOD),
    ("Level 4 Modeler", "Đạt Builder, C3 = 4, C4 = 4", PALE, NAVY, NAVY),
    ("Chưa hoàn thành", "Được nộp lại một lần sau khi nhận phản hồi", WARN_BG, WARN_TXT, WARN_TXT)]):
    card(s, 9.25, 1.5 + k * 1.2, 3.49, 1.08, title, [body], size=13, fill=fill, line=line, title_color=col, name=f"Result {k + 1}", space=2)
tb(s, L, 5.25, 3.0, 0.4, "Trọng số", size=14, color=NAVY, bold=True)
for k, t in enumerate(["C1 10%", "C2 20%", "C3 15%", "C4 20%", "C5 20%", "C6 15%"]):
    chip(s, L + k * 1.86, 5.7, 1.74, t, fill=WHITE, line=NAVY, color=NAVY, size=15, name=f"Weight {t[:2]}", h=0.5)
tb(s, L, 6.3, W, 0.4, [[B("C2 và C3 chấm trên chính file bạn nộp: "), "C2 qua bài kiểm tra Refresh và sheet Doi_soat; C3 qua Data Model bạn dựng ở nhà."]], size=13)
footnote(s, "Rubric tự đánh giá: Brief/Capstone_Brief_HatViet.pdf (mục \"Rubric tự đánh giá\")")
notes(s, 28)

# 29 · Feedback cá nhân và nộp lại
s = content("Feedback cá nhân và nộp lại", R4)
tb(s, L, 1.5, 6.6, 2.4, [
    [B("Bạn nhận: "), "nhận xét riêng theo C1–C6, kèm ", B("ảnh đối chiếu"), " \"bài của bạn\" và \"đáp án\" cho từng lỗi chính; điểm làm tròn số nguyên."],
    [B("Nhận khi nào: "), "giảng viên báo ngày gửi nhận xét và ", B("hạn nộp lại"), "."],
    [B("Nộp lại một lần "), "nếu có tiêu chí Level 1 hoặc C2 < 3 hoặc C5 < 3."],
    [B("Dùng file có mô hình ở chặng 0: "), "C3 chấm riêng; giảng viên báo cách chấm khi gửi nhận xét."],
    [B("Trước khi nhận nhận xét: "), "tự chấm bài của mình bằng bảng 6 phép thử dưới đây."],
], size=12, space=4, bullet=True)
box(s, 8.6, 1.5, 4.14, 2.4, fill=ALT, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Feedback mail")
tb(s, 8.75, 1.58, 3.84, 0.35, "Thư nhận xét B7 · C4", size=13, color=NAVY, bold=True)
for k, t in enumerate(["Ảnh bài của bạn", "Ảnh đáp án"]):   # không viết hoa "Đáp án"
    box(s, 8.75 + k * 1.97, 2.0, 1.87, 1.25, fill=WHITE, line=BAD_TXT if k == 0 else GOOD, lw=1.25, name=f"Mail image {k + 1}")
    tb(s, 8.75 + k * 1.97, 2.0, 1.87, 1.25, t, size=12, color=BAD_TXT if k == 0 else GOOD, bold=True, anchor="ctr", align="ctr")
tb(s, 8.75, 3.35, 3.84, 0.45, "Cùng sheet, cùng vùng: so được ngay", size=11, color=INK2, align="ctr")
table(s, L, 4.05, [0.75, 6.0, 4.32], [
    ["Tiêu chí", "Phép thử 1 phút", "Level 3 khi"],
    ["C1", "Mỗi câu hỏi có chỉ số · chiều · thời gian · mốc so sánh; mỗi visual trả lời một câu", "Không visual nào mồ côi"],
    ["C2", "Thả thêm một file, Refresh", "Không lỗi; số khớp nguồn"],
    ["C3", "Kiem_tra_KhoiDau 15/15 ✔; lọc theo Branch, Channel, Product: số đúng không?", "Star schema 7 quan hệ 1-*, Calendar liên tục, đã Mark as Date Table"],
    ["C4", "Lọc một danh mục, tính tay AOV hoặc GM%", "Khớp measure; mỗi KPI có thẻ"],
    ["C5", "Bài kiểm tra 5 giây", "KPI chính, RAG có biểu tượng, Slicer lọc mọi visual cần lọc"],
    ["C6", "Mỗi insight tự hỏi \"vậy thì sao?\"", "Con số có mốc → nguyên nhân đã kiểm chứng → đề xuất"],
], size=11, rowh=0.36, bold_first=True, align=["ctr", None, None])
notes(s, 29)

# 30 · Lộ trình tiếp theo
s = content("Lộ trình tiếp theo", R4)
table(s, L, 1.5, [2.4, 4.9, 3.77], [
    ["Hướng", "Nội dung", "Từ khóa này đi tiếp thế nào"],
    ["Power BI", "Workspace, gateway, scheduled refresh, row-level security, bookmarks, drillthrough, Copilot", [B("Power Query, Data Model, DAX chuyển thẳng", INK), " sang Power BI"]],
    ["Thống kê suy luận", "Phân phối chuẩn, CLT, khoảng tin cậy, kiểm định giả thuyết; hồi quy tuyến tính", "Mean, Median, StDev (B2), Histogram, Correlation, Trendline (B6)"],
    ["Analytics nâng cao", "Goal Seek, Scenario Manager, Solver, Monte Carlo, phát hiện outlier", "Forecast Sheet và giới hạn của dự báo (B6)"],
    ["Power Query / DAX nâng cao", "Dữ liệu bán cấu trúc (JSON), semi-additive measure", "B4, B5"],
], size=13, rowh=0.66, bold_first=True)
chip(s, L, 5.0, 2.4, "Khóa này: Excel cho BI", fill=NAVY, line=None, color=WHITE, size=13, name="Path start", h=0.45)
for k, t in enumerate(["Power BI", "Thống kê suy luận", "Analytics nâng cao", "PQ / DAX nâng cao"]):
    x = L + 2.75 + k * 2.1
    arrow(s, x - 0.32, 5.225, x - 0.05, 5.225, color=MUTED, w=1.5, name=f"Path arrow {k + 1}")
    chip(s, x, 5.0, 1.95, t, fill=WHITE, line=NAVY, color=NAVY, size=12, name=f"Path {k + 1}", h=0.45)
tb(s, L, 5.65, W, 1.1, [
    [B("Khi Excel hết đường: ", BAD_TXT), "Excel không tự refresh theo lịch; nhiều người xem, dữ liệu lớn, phân quyền theo dòng thì cần Power BI."],
    [B("Chứng chỉ: "), "MO-211 (Excel Expert) cần tự học thêm macro, hàm tài chính, Consolidate, quản lý phiên bản workbook. PL-300 cần Power BI Desktop/Service."],
], size=12, space=5)
notes(s, 30)

# 31 · Tổng kết
s = content("Một điều bạn sẽ làm khác từ tuần sau", R4)
box(s, L, 1.6, W, 2.2, fill=ALT, line=NAVY, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Fill-in frame")
tb(s, L + 0.4, 1.7, W - 0.8, 1.6, [[B("\"Từ tuần sau, ở công việc của mình, việc đầu tiên tôi sẽ làm khác là ________________.\"")]], size=24, anchor="ctr")
tb(s, L + 0.4, 3.3, W - 0.8, 0.4, "1 câu, 1 phút, rồi đọc nhanh", size=14, color=INK2, align="r")
tb(s, L, 4.1, W, 0.45, "Ba điều mang theo", size=18, color=NAVY, bold=True)
for k, t in enumerate(["Câu hỏi trước, công cụ sau", "Đối soát trước khi tin", "\"Vậy thì sao?\" trước khi kết luận"]):
    box(s, L + k * 3.73, 4.65, 3.61, 1.6, fill=NAVY, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=f"Takeaway {k + 1}")
    tb(s, L + k * 3.73 + 0.2, 4.65, 3.21, 1.6, t, size=20, color=WHITE, bold=True, anchor="ctr", align="ctr")
notes(s, 31)

ANSWER_SLIDES = {8, 9, 10, 11, 12, 21, 25, 26}     # shape "Answer …"/"Dim …" ở các slide này
assert len(prs.slides) == 31, len(prs.slides)
for i, sl in enumerate(prs.slides, 1):      # mọi slide có speaker notes; quiz 9–12 và slide lời giải 8, 21, 25, 26 có shape đáp án
    assert sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip(), i
    assert (i in ANSWER_SLIDES) == any(sh.name.startswith(("Answer ", "Dim ")) for sh in sl.shapes), i
    assert (i not in ANSWER_SLIDES) or sl._element.find(qn("p:timing")) is not None, ("lời giải phải hiện khi bấm", i)
    # chữ còn lại ở bản demo _HocVien không được có lời nhắc nội bộ của giảng viên (phiếu đi vòng, ô [ĐIỀN] bỏ trống)
    kept = " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame and not sh.name.startswith(("Answer ", "Dim ")))
    assert not any(t in kept for t in ("phiếu đi vòng", "giảng viên đọc", "[ĐIỀN", "___ ")), (i, kept[:120])
prs.save(OUT)
print("ok", OUT, len(prs.slides), "slide;", f"còn {len(MISSING)} khung [CHỤP] chưa có ảnh:" if MISSING else "đủ ảnh.", " ".join(MISSING))
