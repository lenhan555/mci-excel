"""Dựng deck Buổi 1: Slide_B1.pptx từ Slide_Script_B1.md (phiên bản 4, 45 slide), cùng khung với build_slides_b6.py / b7.py.

- Master, layout, theme và slide bìa lấy từ Materials/Design/MCI_Deck_Khuon.pptx (bản chép Slide_B1.pptx dựng tay cũ;
  chỉ đọc làm khuôn). Deck cũ sao lưu ở 1_Sessions/B1_Nen_tang_Excel_Du_lieu/_backup_deck_20261210/.
- Chữ trên slide khai báo trong script này, khớp phần "Trên slide" của kịch bản.
- Speaker notes lấy NGUYÊN VĂN từ kịch bản (Lời giảng, Ghi chú giảng viên), bỏ định dạng markdown,
  nên sửa lời giảng thì sửa Slide_Script_B1.md rồi chạy lại script này.
- Slide THỰC HÀNH BN1–BN8: câu hướng dẫn kết thúc bằng dấu hai chấm, mỗi công thức một dòng lùi (step() / fxl(),
  CLAUDE.md "Công thức trên slide"). Dải dòng chảy [VẼ] ở chân slide 28–35.
- Quiz (slide 37–43): shape đáp án tên "Answer …", lớp mờ "Dim …", hiện khi bấm.
- Ảnh chụp thật lấy từ Materials/B1/Images (tên S<số slide>_…png, danh sách: _DANH_SACH_ANH.md); chưa có thì để khung [CHỤP].

    python3 _generator/build_slides_b1.py     # cần python-pptx
"""
import os, re, sys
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
TEMPLATE = os.path.join(ROOT, "Materials", "Design", "MCI_Deck_Khuon.pptx")   # bản chép khuôn của Slide_B1.pptx cũ (10/12/2026)
B1 = os.path.join(ROOT, "1_Sessions", "B1_Nen_tang_Excel_Du_lieu")
SCRIPT = os.path.join(B1, "Slide_Script_B1.md")
OUT = os.path.join(B1, "Slide_B1.pptx")
IMG = os.path.join(ROOT, "Materials", "B1", "Images")        # ảnh chụp thật: S<số slide>_<chủ đề>.png
MISSING = []

NAVY, INK, INK2, MUTED = "203864", "1B2230", "585858", "6B6F76"
RED, GOLD, ALT, HAIR, WHITE = "C00000", "FFC000", "F3F5F9", "D9DEE8", "FFFFFF"
GOOD, GOOD_BG, BAD_TXT, ACCENT = "2E7D32", "E8F5E9", "9C0006", "3398DA"
BLUE, PALE, CELL_IN, WARN_BG, WARN_TXT = "2A78D6", "E3ECF7", "E2EFDA", "FFEB9C", "B7791F"
L, R, W = 1.67, 12.74, 11.07          # lề trái, lề phải, bề rộng vùng nội dung (in)

# ---------------------------------------------------------------------
# Khuôn: giữ slide bìa, xóa các slide còn lại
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
        r.font.color.rgb = rgb(f.get("color", color)); r.font.name = f.get("font", "Arial")
        if f.get("i"): r.font.italic = True

def tb(s, x, y, w, h, paras, size=18, color=INK, bold=False, anchor="t", align=None, name="TextBox", bullet=False, space=6):
    """paras: str | list[para]; para: str | list[run] | (list[run], {space, indent}); run: str | (text, {b, color, size, i, font})."""
    sh = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); sh.name = name
    tf = sh.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = {"t": MSO_ANCHOR.TOP, "ctr": MSO_ANCHOR.MIDDLE, "b": MSO_ANCHOR.BOTTOM}[anchor]
    if isinstance(paras, str): paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if align: p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER, "r": PP_ALIGN.RIGHT}[align]
        opt = {}
        if isinstance(para, tuple) and isinstance(para[1], dict) and isinstance(para[0], list): para, opt = para
        if i: p.space_before = Pt(opt.get("space", space))
        if opt.get("indent"): p._p.get_or_add_pPr().set("marL", str(int(Inches(opt["indent"]))))  # lùi dòng công thức
        if isinstance(para, str): para = [para]
        if bullet: para = [("•  ", {"color": NAVY, "b": True})] + list(para)
        _runs(p, para, size, color, bold)
    return sh

def step(n, text):          # dòng bước: số thứ tự + câu hướng dẫn (CLAUDE.md, "Công thức trên slide")
    return [(f"{n}. ", {"b": True, "color": NAVY})] + (text if isinstance(text, list) else [text])

def fxl(col=None, formula=None, text=None, size=13, lead=None):
    """Dòng lùi vào: tên cột/ô (đậm NAVY) + [lead] + công thức Consolas RED (nhỏ hơn chữ thường 1 pt) + [text]."""
    runs = [(col + "  ", {"b": True, "color": NAVY})] if col else []
    if lead: runs.append(lead)
    if formula: runs.append((formula, {"font": "Consolas", "color": RED, "size": size}))
    if text: runs.append(text)
    return (runs, {"space": 2, "indent": 0.3})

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

def label(sh, paras, size=14, color=NAVY, bold=True, align="ctr"):
    """Chữ đặt ngay trong shape (khối quy trình, viên gạch, số chú thích)."""
    tf = sh.text_frame; tf.margin_left = tf.margin_right = Inches(0.05); tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE; tf.word_wrap = True
    for i, para in enumerate(paras if isinstance(paras, list) else [paras]):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = {"l": PP_ALIGN.LEFT, "ctr": PP_ALIGN.CENTER}[align]
        _runs(p, para if isinstance(para, list) else [para], size, color, bold)
    return sh

def chip(s, x, y, w, text, fill=None, line=NAVY, color=NAVY, size=14, name="Chip", h=0.4):
    sh = box(s, x, y, w, h, fill=fill, line=line, lw=1, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2, name=name)
    return label(sh, [text], size, color, True)

def num(s, x, y, k, d=0.4, fill=ACCENT, size=14):
    """Số chú thích tròn (khớp số khoanh trên ảnh chụp)."""
    return label(box(s, x, y, d, d, fill=fill, shape=MSO_SHAPE.OVAL, name=f"Callout number {k}"), [str(k)], size, WHITE, True)

def vline(s, x, y, h):
    ln = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x), Inches(y), Inches(x), Inches(y + h))
    ln.line.color.rgb = rgb(HAIR); ln.line.width = Pt(1); return ln

def arrow(s, x1, y1, x2, y2, color=ACCENT, w=2.25, name="Arrow"):
    a = s.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    a.line.color.rgb = rgb(color); a.line.width = Pt(w); a.name = name
    ln = a.line._get_or_add_ln(); te = etree.SubElement(ln, qn("a:tailEnd")); te.set("type", "triangle")
    return a

def content(title, rail):
    s = prs.slides.add_slide(LAYOUT["Title Only"])
    s.shapes.title.text = title
    if len(title) > 38:                       # tiêu đề dài: thu cỡ chữ để giữ một dòng
        for r in s.shapes.title.text_frame.paragraphs[0].runs: r.font.size = Pt(32 if len(title) <= 46 else 28 if len(title) <= 56 else 24)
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

def tool(s, x, y, w, name, purpose, h_purpose=0.7, size=24, psize=16):
    tb(s, x, y, w, 0.5, name, size=size, color=RED, bold=True, name="Tool name")
    tb(s, x, y + 0.5, w, h_purpose, purpose, size=psize, color=INK2, name="Tool purpose")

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
    Có file Materials/B1/Images/<img> thì chèn ảnh vào khung (giữ tỉ lệ, canh giữa, viền hairline);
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

def stat(s, x, y, w, h, label_, value, sub=None, name="Stat card", vcolor=NAVY, vsize=32):
    box(s, x, y, w, h, fill=WHITE, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=name)
    paras = [[(label_, {"size": 14, "color": INK2})], [(value, {"size": vsize, "b": True, "color": vcolor})]]
    if sub: paras.append([(sub, {"size": 14, "color": INK})])
    tb(s, x + 0.2, y + 0.1, w - 0.4, h - 0.2, paras, anchor="ctr", space=2)

def B(t, color=NAVY): return (t, {"b": True, "color": color})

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
    if head.startswith("QUESTION"):
        out[0] = out[0][:-1] + ". Đáp án: " + re.search(r"\*\*([A-D])\)", body).group(1) + "."
    for sec in re.finditer(r"^\*\*(Lời giảng[^*]*|Ghi chú giảng viên[^*]*):\*\*\n(.*?)(?=^\*\*(?:Lời giảng|Ghi chú giảng viên)|\Z)", body, flags=re.M | re.S):
        label_, txt = sec.group(1), sec.group(2)
        head_, _, tail_ = label_.partition(" (")
        out.append(head_.upper() + (f" ({tail_}" if tail_ else ""))
        for line in txt.splitlines():
            line = line.rstrip()
            if line.startswith(">"): line = line[1:].strip()
            elif line.lstrip().startswith("- "): line = line.lstrip()[2:]
            else: line = line.strip()
            if line: out.append(clean(line))
    inline = re.search(r"^- \*\*Ghi chú giảng viên:\*\* (.+)$", body, flags=re.M)   # slide 1: ghi chú nằm trong danh sách "Trên slide"
    if inline: out += ["GHI CHÚ GIẢNG VIÊN", clean(inline.group(1))]
    NOTES[n] = "\n".join(out)
assert sorted(NOTES) == list(range(1, 46)), sorted(NOTES)
assert all("LỜI GIẢNG" in NOTES[n] for n in NOTES), [n for n in NOTES if "LỜI GIẢNG" not in NOTES[n]]

def notes(s, n):
    s.notes_slide.notes_text_frame.text = NOTES[n]

# ---------------------------------------------------------------------
# Quiz: 4 phương án, đáp án hiện khi bấm (Q1 = slide 37 → nhãn "Question 1")
# ---------------------------------------------------------------------
def _center_text(sh, text):
    tf = sh.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; _runs(p, [text], 20, WHITE, True)

def _reveal(s, shapes):
    """Một lần bấm: mọi shape đáp án/làm mờ hiện dần (fade), giống deck B1 cũ."""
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

R0 = "PHẦN 0 · MỞ ĐẦU"; R1 = "PHẦN 1 · PHIÊN BẢN & MÁY"; R2 = "PHẦN 2 · GIAO DIỆN"; R3 = "PHẦN 3 · PHÍM TẮT"
R4 = "PHẦN 4 · CÔNG THỨC"; R5 = "PHẦN 5 · TIDY DATA"; R6 = "PHẦN 6 · DATA VALIDATION"; R7 = "PHẦN 7 · CHỮA BÀI"
R8 = "PHẦN 8 · QUIZ & TỔNG KẾT"

def quiz(n, topic, question, options, answer, rail=R8, qsize=22, osize=18):
    s = content(f"Question {n - 36}: {topic}", rail)
    long_q = len(question) > 80
    tb(s, L, 1.65, W, 1.25 if long_q else 0.9, question, size=qsize, color=INK)
    y0 = 3.15 if long_q else 2.85
    oh = 1.05 if long_q else 1.2
    pos = {"A": (L, y0), "B": (7.33, y0), "C": (L, y0 + oh + 0.25), "D": (7.33, y0 + oh + 0.25)}
    ow = 5.41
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

# [VẼ] Dải dòng chảy ở chân slide 28–35 (Slide_Script_B1.md, mục Quy ước), cùng khuôn build_slides_b6.py:
# ô đang làm tô navy, ô đã có tô nhạt, ô sắp tới chỉ có viền. Đặt dưới chân slide (footnote kết thúc ở 7,15 in).
FLOW = ["File Dirty: hồ sơ cột (BN5)", "Bảng phẳng, tblSales (BN6)", "Revenue, Pct_Share (BN7)", "Sửa lỗi, Validation (BN8)", "File khởi đầu B2"]
F_BN5, F_BN6, F_BN7, F_BN8, F_B2 = range(5)

def flow(s, *active):
    n, gap, y, h = len(FLOW), 0.08, 7.17, 0.26
    w = (W - gap * (n - 1)) / n
    last = max(active)
    for k, lab in enumerate(FLOW):
        x = L + k * (w + gap)
        if k in active:   fill, line, color, bold = NAVY, None, WHITE, True
        elif k < last:    fill, line, color, bold = PALE, None, NAVY, False
        else:             fill, line, color, bold = WHITE, HAIR, MUTED, False
        sh = box(s, x, y, w, h, fill=fill, line=line, lw=0.75, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.3, name=f"Flow {k + 1} {lab}")
        tf = sh.text_frame; tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]; p.alignment = PP_ALIGN.CENTER; _runs(p, [lab], 10, color, bold)

def practice(n, bn, title, minutes, rail, paras, check, size=15, space=8, flow_at=None, foot=None):
    """Slide THỰC HÀNH BN<số>: tiêu đề, chip thời lượng, bước làm (bên trái), khung Tự kiểm (bên phải)."""
    s = content(f"THỰC HÀNH {bn} · {title}", rail)
    chip(s, L, 1.5, 1.53, f"{minutes} phút", name="Time chip")
    tb(s, L, 2.05, 6.9, 4.65, paras, size=size, space=space, name="Steps")
    box(s, 8.87, 1.5, 3.87, 5.2, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.03, name="Check box")
    tb(s, 9.07, 1.65, 3.47, 4.9, [[("Tự kiểm", {"b": True, "color": NAVY, "size": 17})]] + check, size=15, space=8, name="Check text")
    if foot: footnote(s, foot)
    if flow_at is not None: flow(s, flow_at)
    notes(s, n)
    return s

def BIG(t, color=NAVY, size=26): return [(t, {"b": True, "color": color, "size": size})]

# =====================================================================
# SLIDES
# =====================================================================

# 1 · Bìa (giữ nguyên khuôn; thêm câu nhắc Mac vào dòng yêu cầu máy)
s1 = prs.slides[0]
for sh in s1.shapes:
    if sh.has_text_frame and sh.text_frame.text.startswith("Yêu cầu máy"):
        runs = sh.text_frame.paragraphs[0].runs
        runs[-1].text = ". Dùng Mac? Báo giảng viên ngay hôm nay."
notes(s1, 1)

# 2 · Câu hỏi mở buổi
s = content("Câu hỏi mở buổi", R0)
tb(s, L, 2.0, 4.9, 3.5, "“Công ty có một file bán hàng. Trước khi phân tích, làm sao biết file này dùng được?”",
   size=28, color=NAVY, bold=True, anchor="ctr")
shot(s, 6.87, 1.6, 5.87, 4.9, "phần đầu file Dirty: tiêu đề báo cáo, tiêu đề 2 tầng tô vàng, cột Vùng gộp ô, màu nền theo miền",
     "Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx · BaoCao_Q1_2025 · dòng 1–38", "S02_file_dirty.png")
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx, sheet BaoCao_Q1_2025 (dòng 1–38)")
notes(s, 2)

# 3 · Quy trình BI 5 bước & 7 viên gạch
s = content("Quy trình BI 5 bước & 7 viên gạch", R0)
STEPS = [("Hỏi", "Câu hỏi kinh doanh"), ("Thu thập", "Get Data"), ("Làm sạch", "Power Query"), ("Phân tích", "Pivot–DAX"), ("Trình bày", "Dashboard")]
for k, (st, toolname) in enumerate(STEPS):           # [VẼ] 5 khối mũi tên: bước "Hỏi" navy đậm, còn lại tô nhạt
    x = L + k * 2.2
    sh = box(s, x, 1.5, 2.27, 0.9, fill=NAVY if k == 0 else PALE, shape=MSO_SHAPE.CHEVRON if k else MSO_SHAPE.PENTAGON, name=f"Step {k + 1}")
    label(sh, [[(f"{k + 1}  ", {"size": 14}), (st, {"size": 18})]], color=WHITE if k == 0 else NAVY)
    tb(s, x + 0.1, 2.48, 2.0, 0.4, toolname, size=15, color=INK2 if k == 0 else RED, bold=k > 0, align="ctr")
BRICKS = [("B1", "Dữ liệu gốc tidy (Excel Table)"), ("B2", "Bảng làm giàu + bảng KPI bằng SUMIFS"), ("B3", "Báo cáo Pivot"),
          ("B4", "Pipeline Power Query tự refresh"), ("B5", "Star schema + KPI dictionary"), ("B6", "Dashboard có target / RAG"),
          ("B7", "Dự án BI end-to-end, làm và sửa bài tại lớp (bộ dữ liệu mới)")]
tb(s, L, 3.0, 7.2, 0.35, "7 viên gạch: mỗi buổi một viên", size=14, color=NAVY, bold=True)
for k, (b, t) in enumerate(BRICKS):                  # [VẼ] xếp chồng, B1 dưới cùng và tô đậm
    y = 6.33 - k * 0.47; today = k == 0
    sh = box(s, L, y, 7.2, 0.42, fill=NAVY if today else WHITE, line=None if today else HAIR, name=f"Brick {b}")
    label(sh, [[(f"{b}  ", {"b": True}), (t, {"b": today})]], size=13, color=WHITE if today else NAVY, bold=False, align="l")
box(s, 9.2, 4.95, 3.54, 1.8, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Brick note")
tb(s, 9.4, 5.05, 3.14, 1.6, [[B("Viên gạch hôm nay")], "nằm dưới cùng: sản phẩm hôm nay là nguyên liệu của Buổi 2."], size=14, anchor="ctr", space=4)
arrow(s, 9.15, 5.85, 8.95, 6.5, color=NAVY, w=1.5, name="Brick arrow")
notes(s, 3)

# 4 · Case MCI Mart & hai file của buổi
s = content("Case MCI Mart & hai file của buổi", R0)
for k, (v, lab, sub) in enumerate([("12", "cửa hàng", "Bắc 4 · Trung 3 · Nam 5"), ("3", "miền", "Bắc · Trung · Nam"),
                                   ("40", "sản phẩm", "6 ngành hàng"), ("1.500", "khách hàng", "thành viên")]):
    x = L + k * 2.83
    box(s, x, 1.5, 2.58, 1.2, fill=WHITE, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=f"KPI {lab}")
    tb(s, x + 0.15, 1.55, 2.28, 1.1, [[(v, {"b": True, "size": 28, "color": NAVY}), (f"  {lab}", {"b": True, "size": 15, "color": NAVY})],
                                      [(sub, {"size": 13, "color": INK2})]], anchor="ctr", space=2)
tb(s, L, 2.85, W, 0.4, [[B("Người dùng báo cáo: Giám đốc bán hàng"), "   ·   Dữ liệu: 01/2024 – 04/2025"]], size=16)
tb(s, L, 3.45, 5.3, 0.35, "Các bảng dữ liệu", size=14, color=NAVY, bold=True)
for k, t in enumerate(["Sales", "Product", "Store", "Customer", "Target"]):   # [VẼ] 5 hộp bảng, chưa nối quan hệ
    x = L + (k % 3) * 1.78; y = 3.9 + (k // 3) * 1.25
    box(s, x, y, 1.6, 1.05, fill=WHITE, line=NAVY, lw=1.25, name=f"Table box {t}")
    label(box(s, x, y, 1.6, 0.38, fill=NAVY, name=f"Table head {t}"), [t], size=13, color=WHITE)
    for j, rw in enumerate((1.3, 1.3, 0.9)):
        box(s, x + 0.15, y + 0.52 + j * 0.16, rw, 0.07, fill=HAIR, name="row")
tb(s, L + 3.56, 5.15, 1.75, 1.05, "Đứng riêng lẻ, chưa nối quan hệ.", size=12, color=INK2, anchor="ctr")
tb(s, 7.3, 3.45, 5.44, 0.35, "Hai file mở trong buổi (thư mục Practice/)", size=14, color=NAVY, bold=True)
FILES = [("B1_MCI_Mart_Q1_2025_Dirty.xlsx", [["File bán hàng Quý 1 vừa xem. Phần 5 làm sạch thành bảng ", B("tblSales"), ", nguyên liệu Buổi 2."]]),
         ("B1_Bai_Nhanh.xlsx", [["Bài nhanh 5–10 phút sau mỗi phần, mỗi bài một sheet (BN1–BN5)."],
                                ["Ô nền ", B("xanh nhạt", GOOD), " để làm; ô nền ", B("vàng", WARN_TXT), " tự kiểm, hiện ✔ khi đúng."]])]
for k, (fname, body) in enumerate(FILES):
    y = 3.9 + k * 1.45
    label(box(s, 7.3, y + 0.1, 0.75, 0.95, fill=CELL_IN, line=GOOD, lw=1.25, shape=MSO_SHAPE.FOLDED_CORNER, name=f"File icon {k + 1}"),
          ["xlsx"], size=12, color=GOOD)
    tb(s, 8.25, y, 4.49, 1.3, [[B(fname)]] + body, size=13, space=3, anchor="ctr")
notes(s, 4)

# 5 · Chia phần 1
notes(section("1. Excel dùng cho BI: phiên bản & chuẩn bị máy"), 5)

# 6 · So sánh phiên bản
s = content("So sánh phiên bản Excel cho BI", R1)
table(s, L, 1.6, [3.27, 2.0, 2.1, 1.8, 1.9], [
    ["", "Excel 2016+ (Windows)", "Microsoft 365 (Windows)", "Excel Online", "Excel cho Mac"],
    ["Power Query", "Có", "Có", "Hạn chế", "Có, thiếu một số connector"],
    ["Power Pivot / Data Model", "Chỉ một số bản", "Có", [B("Không", BAD_TXT)], [B("Không", BAD_TXT)]],
    ["Dynamic Arrays (FILTER, XLOOKUP…)", "Không (2016/2019)", "Có", "Có", "Có (365)"],
    [[B("Học được khóa này?", INK)], "Được nếu có Power Pivot", [B("Khuyến nghị", GOOD)], "Không (từ B4)", "Không (từ B4)"],
], size=16, rowh=0.72, bold_first=True, fills={(4, j): ALT for j in range(5)})
tip(s, L, 5.45, W, 1.1, [["Bạn dùng Mac? Nên cài máy ảo Windows (Parallels Desktop hoặc VMware Fusion) và báo giảng viên ", B("ngay hôm nay", INK), ". ",
                          B("Nên có máy từ Buổi 2", INK), "; hạn chót trước Buổi 4."]], size=17)
notes(s, 6)

# 7 · Xác nhận kiểm tra máy (3 công cụ, ngăn bằng đường kẻ dọc)
s = content("Xác nhận kiểm tra máy", R1)
CHECKS = [("Get Data", "Có Power Query không?", "Tab Data → Get Data", "S07a_get_data.png", "menu Data → Get Data"),
          ("COM Add-ins", "Có Power Pivot không?", "File → Options → Add-ins → Manage: COM Add-ins → Go → tick Microsoft Power Pivot for Excel",
           "S07b_power_pivot.png", "hộp COM Add-ins, tick Power Pivot"),
          ("About Excel", "32-bit hay 64-bit?", "File → Account → About Excel", "S07c_64bit.png", "About Excel, dòng 64-bit")]
for k, (name, purpose, path, img, what) in enumerate(CHECKS):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=0.4)
    tb(s, x, 2.4, 3.46, 0.6, path, size=12, color=INK2, name="Path")
    shot(s, x, 3.05, 3.46, 2.15, what, "Excel 365", img)
    if k: vline(s, x - 0.17, 1.5, 5.2)
tip(s, 5.47, 5.35, 3.46, 1.1, "Tick xong, Ribbon có tab Power Pivot.", size=14)
tip(s, 9.28, 5.35, 3.46, 1.1, "64-bit xử lý mô hình lớn tốt hơn.", pro=True, size=14)
footnote(s, "Checklist đã gửi trong nhóm chat trước buổi học. Chưa đạt hoặc chưa làm được: báo trợ giảng ngay.")
notes(s, 7)

# 8 · Chia phần 2
notes(section("2. Giao diện Excel: những gì người làm BI dùng hằng ngày"), 8)

# 9 · Giao diện chính (7 chú thích, số khớp số khoanh trên ảnh)
s = content("Giao diện chính", R2)
shot(s, L, 1.5, 6.85, 4.3, "giao diện Excel, 7 chú thích; chọn cột Revenue, Status Bar Sum = 941.454.000",
     "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx · Sales · cột Revenue", "S09_giao_dien.png")
PARTS = ["Ribbon", "Name Box", "Formula Bar", "Ô / Dòng / Cột", "Sheet tabs", "Status Bar", "Workbook = file, Sheet = trang tính"]
for k, t in enumerate(PARTS, 1):
    y = 1.55 + (k - 1) * 0.6
    num(s, 8.85, y + 0.05, k)
    tb(s, 9.4, y, 3.34, 0.5, [[B(t)]] if k == 6 else t, size=18, anchor="ctr")
tip(s, L, 5.95, W, 0.75, [["Chọn một cột số, ", B("Status Bar hiện ngay Sum / Average / Count", INK), ". Đây là cách đối soát nhanh nhất trong Excel."]], size=16)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx, sheet Sales (chọn cột Revenue: Status Bar Sum = 941.454.000)")
notes(s, 9)

# 10 · 8 tab Ribbon
s = content("8 tab Ribbon: tab nào dùng ở buổi nào", R2)
table(s, L, 1.5, [2.0, 4.3], [
    ["Tab", "Dùng ở"],
    ["Home", "Mọi buổi"],
    ["Insert", "B1 (Table), B3 (Pivot), B6 (Chart)"],
    ["Page Layout", "B6"],
    ["Formulas", "B1 (Auditing), B2"],
    ["Data", "B1 (Filter, Validation), B3 (Refresh All), B4 (Get Data)"],
    ["Review", "B6 (Protect Sheet)"],
    ["View", "B1 (Freeze Panes), B6 (ẩn gridline)"],
    ["Power Pivot", "B5–B6 (bật ở B1, dùng từ B5)"],
], size=15, rowh=0.55, bold_first=True)
shot(s, 8.3, 1.5, 4.44, 2.3, "dải Ribbon, mỗi tab đóng khung và đánh số", "Excel 365 · Ribbon", "S10_ribbon.png")
box(s, 8.3, 4.1, 4.44, 2.0, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Rule box")
tb(s, 8.5, 4.2, 4.04, 1.8, [[B("Quy tắc cần nhớ")], [B("Cần làm việc X → vào tab Y.", INK)], [("Tour chi tiết từng tab có trong handout.", {"color": INK2})]],
   size=17, anchor="ctr", space=6)
footnote(s, "Ảnh: dải Ribbon Excel 365, số 1–8 khớp thứ tự tab trong bảng")
notes(s, 10)

# 11 · Chia phần 3
notes(section("3. Phím tắt: làm việc với dữ liệu lớn không cần chuột"), 11)

# 12 · Ctrl Shortcuts
s = content("Ctrl Shortcuts", R3)
for k, (name, purpose) in enumerate([("Ctrl + Arrow", "Nhảy tới ô cuối vùng dữ liệu theo hướng mũi tên"),
                                     ("Ctrl + Shift + Arrow", "Chọn tới ô cuối vùng dữ liệu"),
                                     ("Ctrl + Home / End", "Về ô đầu / ô cuối có dữ liệu")]):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=0.75)
    if k: vline(s, x - 0.17, 1.5, 1.25)
shot(s, L, 2.95, 6.0, 3.8, "Ctrl + Shift + mũi tên chọn tới cuối vùng", "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx · Sales", "S12_ctrl_mui_ten.png")
tip(s, 8.0, 3.05, 4.74, 0.95, "Ctrl + PgUp / PgDn để chuyển sheet.")
box(s, 8.0, 4.25, 4.74, 2.4, fill=WHITE, line=NAVY, lw=1.5, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.05, name="Detect box")
tb(s, 8.2, 4.35, 4.34, 2.2, [[B("Ctrl + ↓ dừng giữa chừng?", BAD_TXT)], "Dữ liệu có dòng trống. Phím tắt này cũng là công cụ phát hiện lỗi.",
                             [("File Dirty dừng ở khoảng dòng 2.700: sửa ở BN6.", {"color": INK2, "size": 14})]], size=17, anchor="ctr", space=6)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx, sheet Sales")
notes(s, 12)

# 13 · Fn Shortcuts (F2, F4 vòng 4 trạng thái [VẼ], F9)
s = content("Fn Shortcuts", R3)
FN = [("F2", "Sửa ô đang chọn; tô màu các ô công thức tham chiếu"),
      ("F4", "Khi đang sửa công thức: đổi A1 → $A$1 → A$1 → $A1. Khi không sửa: lặp lại thao tác cuối"),
      ("F9", "Tính giá trị phần công thức đang bôi đen")]
for k, (name, purpose) in enumerate(FN):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=1.0)
    if k: vline(s, x - 0.17, 1.5, 4.9)
shot(s, 1.67, 3.3, 3.46, 2.2, "F2: ô công thức, vùng tham chiếu có màu", "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx · Sales · cột Revenue", "S13a_f2.png")
tb(s, 5.47, 3.35, 3.46, 0.35, "Mỗi lần nhấn F4", size=14, color=INK2, align="ctr")
REFS = [("A1", 5.72, 3.85), ("$A$1", 7.43, 3.85), ("A$1", 7.43, 4.85), ("$A1", 5.72, 4.85)]   # [VẼ] vòng 4 trạng thái
for t, x, y in REFS:
    sh = box(s, x, y, 1.25, 0.45, fill=WHITE, line=NAVY, lw=1.25, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.2, name=f"Ref {t}")
    label(sh, [[(t, {"font": "Consolas", "color": RED, "size": 17})]])
arrow(s, 6.99, 4.075, 7.41, 4.075, name="F4 arrow 1"); arrow(s, 8.055, 4.32, 8.055, 4.83, name="F4 arrow 2")
arrow(s, 7.41, 5.075, 6.99, 5.075, name="F4 arrow 3"); arrow(s, 6.345, 4.83, 6.345, 4.32, name="F4 arrow 4")
shot(s, 9.28, 3.3, 3.46, 2.2, "F9: bôi đen phần công thức, nhấn F9", "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx · Sales", "S13b_f4.png")
tip(s, 9.28, 5.65, 3.46, 1.1, "Xong nhấn Esc để không ghi đè công thức.", size=14)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx, sheet Sales (cột Revenue)")
notes(s, 13)

# 14 · Alt Key Tips & Quick Access Toolbar
s = content("Alt Key Tips & Quick Access Toolbar", R3)
tool(s, L, 1.5, 5.36, "Alt Key Tips", "Nhấn rồi thả Alt, Ribbon hiện chữ cái; gõ lần lượt để đi sâu vào menu", h_purpose=0.8)
shot(s, L, 2.85, 5.36, 2.5, "Ribbon hiện Key Tips (Alt → H → V)", "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx", "S14a_key_tips.png")
vline(s, 7.2, 1.5, 3.85)
tool(s, 7.38, 1.5, 5.36, "Quick Access Toolbar", "Ghim lệnh hay dùng lên thanh trên cùng", h_purpose=0.8)
shot(s, 7.38, 2.85, 5.36, 2.5, "QAT có nút Refresh All", "Excel 365 · Quick Access Toolbar", "S14b_qat.png")
tip(s, L, 5.5, W, 1.25, [[B("3 tổ hợp đáng nhớ nhất:", INK)],
                         [B("Alt H V V", RED), "  dán giá trị (Paste Values)    ·    ", B("Alt A T", RED), "  bật/tắt Filter    ·    ",
                          B("Alt M V", RED), "  Evaluate Formula"]], pro=True, size=17)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx (Key Tips) · Quick Access Toolbar có Refresh All")
notes(s, 14)

# 15 · THỰC HÀNH BN1
practice(15, "BN1", "Đi nhanh trong 6.187 dòng", 5, R3, [
    [("File ", {}), B("Practice/B1_Bai_Nhanh.xlsx", INK), ", sheet ", B("BN1_PhimTat", INK), ". Không dùng chuột, ghi số vào cột M:"],
    step(1, "Bấm A1 → Ctrl + ↓. Đọc số dòng ở Name Box, ghi vào M2."),
    step(2, "Bấm B2 → Ctrl + Shift + ↓. Đọc Count trên Status Bar, ghi vào M3."),
    step(3, "Bấm I2 → Ctrl + Shift + ↓. Đọc Sum, ghi vào M4. Ctrl + Home để về A1."),
    step(4, "Alt, A, T bật Filter → lọc Store_Code = ST07 → đọc số bản ghi ở góc trái Status Bar, ghi vào M5. Alt, A, T lần nữa để tắt."),
], [["N2:N5 hiện ✔."]], size=16, space=12)

# 16 · Nghỉ
notes(section("Nghỉ 10 phút", "Trước khi quay lại: mở sẵn Practice/B1_Bai_Nhanh.xlsx, sheet BN2_CongThuc."), 16)

# 17 · Chia phần 4
notes(section("4. Công thức: viết đúng, sao chép đúng, tìm lỗi nhanh"), 17)

# 18 · Formula Syntax
s = content("Formula Syntax", R4)
tb(s, L, 1.5, W, 0.9, [[("= ", {"color": ACCENT}), ("MATCH", {"color": NAVY}), ("(", {"color": INK2}),
                         ("lookup_value, lookup_array, ", {"color": INK}), ("[match_type]", {"color": MUTED}), (")", {"color": INK2})]],
   size=32, bold=True, anchor="ctr", name="Formula")
SYN = [["Luôn bắt đầu bằng ", B("=")], [B("Tên hàm"), ": khoảng 500 hàm, không phân biệt hoa thường"],
       [B("Đối số"), " trong ngoặc tròn, ngăn bằng ", B("dấu phẩy hoặc chấm phẩy tùy cài đặt vùng", INK)], ["Đối số trong ", B("[ ]"), " là tùy chọn"]]
for k, t in enumerate(SYN, 1):
    x = L + (k - 1) * 2.815
    box(s, x, 2.6, 2.62, 1.75, fill=WHITE, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=f"Syntax card {k}")
    num(s, x + 0.1, 2.7, k)
    tb(s, x + 0.1, 3.2, 2.42, 1.1, [t], size=15)
shot(s, L, 4.55, 6.2, 2.15, "ScreenTip khi gõ tên hàm và mở ngoặc", "Excel 365 · gõ =MATCH(", "S18_screentip.png")
tip(s, 8.12, 4.55, 4.62, 2.15, "Đọc ScreenTip khi gõ hàm; nó hướng dẫn từng đối số.", pro=True, size=18)
footnote(s, "Ảnh: ScreenTip khi gõ =MATCH( trên Excel 365 (đối số đang nhập in đậm, [ ] là tùy chọn)")
notes(s, 18)

# 19 · THỰC HÀNH BN2
practice(19, "BN2", "Công thức đầu tiên", 5, R4, [
    ["File ", B("Practice/B1_Bai_Nhanh.xlsx", INK), ", sheet ", B("BN2_CongThuc", INK), ":"],
    step(1, "Ô D5, gõ rồi kéo xuống D8:"),
    fxl("Chênh lệch", "=B5-C5", size=15),
    step(2, "Ô E5, gõ rồi kéo xuống E8:"),
    fxl("% đạt", "=B5/C5", size=15),
], [["Cột G hiện ✔ cả 4 dòng."], [B("% đạt")], "T1 120,6%", "T2 82,5%", "T3 94,6%", [B("Quý 1 100,6%")]], size=16, space=12)

# 20 · Reference Types
s = content("Reference Types", R4)
REFT = [("Relative", "A1", "B1", "A2"), ("Fixed row", "A$1", "B$1", "A$1"), ("Fixed column", "$A1", "$A1", "$A2"), ("Fixed both", "$A$1", "$A$1", "$A$1")]
for k, (name, ref, right, down) in enumerate(REFT):
    x = L + k * 2.815
    box(s, x, 1.5, 2.62, 2.05, fill=WHITE, line=HAIR, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=f"Ref card {name}")
    tb(s, x + 0.1, 1.58, 2.42, 0.4, name, size=19, color=RED, bold=True, align="ctr")
    tb(s, x + 0.1, 1.98, 2.42, 0.65, [[(ref, {"font": "Consolas"})]], size=34, color=NAVY, bold=True, align="ctr", anchor="ctr")
    tb(s, x + 0.1, 2.7, 2.42, 0.8, [f"Kéo sang phải → {right}", f"Kéo xuống → {down}"], size=14, color=INK2, align="ctr", space=2)
tb(s, L, 3.7, W, 0.45, [["Dấu ", B("$"), " đứng trước phần nào thì phần đó bị khóa."]], size=18)
shot(s, L, 4.3, 6.2, 2.4, "% đóng góp 3 miền: cột C sai (không $, ra #DIV/0!), cột D đúng (34,4% / 20,2% / 45,4%)",
     "Demo/B1_Demo_PctShare.xlsx · Demo_PctShare · A1:D5", "S20_pct_share.png")
tip(s, 8.12, 4.3, 4.62, 2.4, "Vững 4 kiểu tham chiếu là việc đầu tiên cần làm để viết công thức không lỗi.", pro=True, size=18)
footnote(s, "Ảnh: Demo/B1_Demo_PctShare.xlsx, sheet Demo_PctShare (cột C không $, cột D có $)")
notes(s, 20)

# 21 · THỰC HÀNH BN3
practice(21, "BN3", "Dự phóng doanh thu 3 miền × 6 tháng", 7, R4, [
    ["File ", B("Practice/B1_Bai_Nhanh.xlsx", INK), ", sheet ", B("BN3_ThamChieu", INK), ":"],
    step(1, "Ô D5, gõ (dùng F4 để đặt $):"),
    fxl("T4, Bắc", "=$C5*(1+$B5)^D$3", size=15),
    step(2, "Kéo D5 sang I5, rồi kéo cả D5:I5 xuống dòng 7."),
    step(3, "Bấm I7, nhấn F2: xem ba vùng màu."),
], [["C11 và C12 hiện ✔."], [B("I7")], BIG("163.780.363")], size=16, space=12)

# 22 · Common Errors
s = content("Common Errors", R4)
ERR = [("######", "Cột quá hẹp", "Kéo hoặc double-click mép cột"),
       ("#NAME?", "Excel không nhận ra tên trong công thức", "Kiểm tra chính tả tên hàm, dấu ngoặc kép"),
       ("#VALUE!", "Sai kiểu đối số", "Kiểm tra phép tính trên text / số dạng text"),
       ("#DIV/0!", "Chia cho 0 hoặc ô trống", "Kiểm tra mẫu số; IF / IFERROR"),
       ("#REF!", "Tham chiếu tới ô đã bị xóa", "Không xóa ô đang được tham chiếu"),
       ("#N/A", "Không tìm thấy giá trị", "Kiểm tra giá trị tra cứu có tồn tại")]
table(s, L, 1.6, [2.0, 4.4, 4.67], [["Lỗi", "Nghĩa", "Cách sửa"]] + [[[(e, {"font": "Consolas", "b": True, "color": RED})], m, f] for e, m, f in ERR],
      size=17, rowh=0.68)
notes(s, 22)

# 23 · Auditing Tools (1)
s = content("Auditing Tools (1)", R4)
AUD1 = [("Trace Precedents", "Mũi tên từ các ô ảnh hưởng tới ô đang chọn", "S23a_trace_precedents.png", "Trace Precedents ở ô D2"),
        ("Trace Dependents", "Mũi tên tới các ô bị ảnh hưởng bởi ô đang chọn", "S23b_trace_dependents.png", "Trace Dependents ở ô B5"),
        ("Show Formulas", "Hiện toàn bộ công thức thay cho kết quả (Ctrl + `)", "S23c_show_formulas.png", "Show Formulas")]
for k, (name, purpose, img, what) in enumerate(AUD1):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=0.8)
    shot(s, x, 2.95, 3.46, 2.3, what, "Demo/B1_Demo_PctShare.xlsx · Demo_PctShare", img)
    if k: vline(s, x - 0.17, 1.5, 5.2)
tip(s, 9.28, 5.45, 3.46, 1.25, "Ctrl + G → Special → Formulas để chọn mọi ô chứa công thức.", size=14)
footnote(s, "Ảnh: Demo/B1_Demo_PctShare.xlsx, sheet Demo_PctShare")
notes(s, 23)

# 24 · Auditing Tools (2)
s = content("Auditing Tools (2)", R4)
AUD2 = [("Evaluate Formula", "Chạy công thức từng bước", "S24a_evaluate.png", "Evaluate Formula ở ô E2"),
        ("Error Checking", "Quét sheet tìm lỗi", "S24b_error_checking.png", "Error Checking dừng ở ô C3"),
        ("Watch Window", "Theo dõi giá trị các ô quan trọng khi đang làm ở chỗ khác", "S24c_watch_window.png", "Watch Window chứa ô B5")]
for k, (name, purpose, img, what) in enumerate(AUD2):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=0.8)
    shot(s, x, 2.95, 3.46, 2.3, what, "Demo/B1_Demo_PctShare.xlsx · Demo_PctShare", img)
    if k: vline(s, x - 0.17, 1.5, 5.2)
tip(s, 1.67, 5.45, 3.46, 1.25, "Evaluate Formula là công cụ số 1 để hiểu một công thức lạ.", pro=True, size=13)
footnote(s, "Ảnh: Demo/B1_Demo_PctShare.xlsx, sheet Demo_PctShare (Watch Window: ô B5, tổng doanh thu 941.454.000)")
notes(s, 24)

# 25 · THỰC HÀNH BN4
practice(25, "BN4", "Sửa báo cáo hỏng: dự toán mở cửa hàng mới", 7, R4, [
    ["File ", B("Practice/B1_Bai_Nhanh.xlsx", INK), ", sheet ", B("BN4_SuaLoi", INK), ":"],
    step(1, "Formulas → Error Checking; ở từng ô lỗi trong B13:B18, dùng Trace Precedents hoặc Evaluate Formula tìm nguyên nhân."),
    step(2, "Sửa nguyên nhân cho hết lỗi ở B13:B18 và cột E (sửa công thức, không gõ số đè lên ô công thức). Gợi ý: sheet Huong_dan, bước 4.2."),
    step(3, "Lỗi không báo: bấm E6 → Trace Precedents. Công thức đang cộng ô nào? Sửa E5 rồi kéo xuống E15."),
], [["H4, H5, H6 hiện ✔."]], size=16, space=12)

# 26 · Chốt Phần 4
s = content("Chốt Phần 4", R4)
for k, t in enumerate([[B("$"), " quyết định công thức có tái sử dụng được không."], ["Lỗi là tín hiệu."],
                       ["Auditing giúp tìm nguyên nhân thay vì đoán."]], 1):
    y = 1.8 + (k - 1) * 1.55
    box(s, L, y, W, 1.4, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.06, name=f"Point {k}")
    tb(s, L + 0.2, y, 1.0, 1.4, str(k), size=44, color=NAVY, bold=True, anchor="ctr", align="ctr")
    tb(s, L + 1.3, y, W - 1.5, 1.4, [t], size=24, anchor="ctr")
notes(s, 26)

# 27 · Chia phần 5
notes(section("5. Dữ liệu \"sạch về cấu trúc\": nền móng của mọi phân tích"), 27)

# 28 · THỰC HÀNH BN5 (dải dòng chảy bắt đầu)
practice(28, "BN5", "Hồ sơ chất lượng cột", 5, R5, [
    ["File ", B("Practice/B1_Bai_Nhanh.xlsx", INK), ", sheet ", B("BN5_HoSoCot", INK), " (cột A, B chép nguyên Order_Date, Quantity của file Dirty):"],
    step(1, "Cột E (Order_Date), từ E5 xuống E8, gõ lần lượt:"),
    fxl("Số ô", "=ROWS(A5:A6196)"),
    fxl("Có dữ liệu", "=COUNTA(A5:A6196)"),
    fxl("Là số / ngày", "=COUNT(A5:A6196)"),
    fxl("Ô trống", "=COUNTBLANK(A5:A6196)"),
    step(2, "Cột F (Quantity): làm tương tự với vùng B5:B6196."),
    step(3, "Ô không phải số:"),
    fxl("E9", "=E6-E7"),
    fxl("F9", "=F6-F7"),
], [["H5 và H9 hiện ✔."]], size=14, space=7, flow_at=F_BN5)

# 29 · Good vs Bad Data Structure
s = content("Good vs Bad Data Structure", R5)
table(s, L, 1.5, [3.3, 3.3], [
    ["GOOD", "BAD"],
    ["Hình chữ nhật: biến là cột, bản ghi là dòng", "Đảo chiều, biến nằm theo dòng"],
    ["Không định dạng thừa", "Ô gộp, tô màu thừa"],
    ["Chỉ gồm dimension & measure", "Cột tính toán lẫn vào"],
    ["Tiêu đề cột rõ ràng, 1 dòng", "Tiêu đề 2 tầng"],
    ["Không dòng tổng, không tiêu đề phụ", "Có dòng tổng, subtotal giữa dữ liệu"],
], size=15, rowh=0.78, colors={(i, 0): GOOD for i in range(1, 6)} | {(i, 1): BAD_TXT for i in range(1, 6)})
shot(s, 8.5, 1.5, 4.24, 1.6, "file Dirty (dòng Tổng Miền Bắc) đặt cạnh sheet Sales của file Answer",
     "Dirty · BaoCao_Q1_2025 · dòng 2117–2122 / Answer · Sales", "S29_dirty_vs_answer.png")
stat(s, 8.5, 3.35, 4.24, 1.9, "SUM cả cột Quantity khi còn 4 dòng tổng", "32.931  thay vì 10.990", "Gần gấp 3 lần, và Excel không báo lỗi.",
     vcolor=BAD_TXT, vsize=24)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx, sheet BaoCao_Q1_2025 (dòng 2117–2122) · Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx, sheet Sales")
flow(s, F_BN6)
notes(s, 29)

# 30 · Excel Table
s = content("Excel Table", R5)
TBL = [("Ctrl + T", ["Format as Table: biến vùng tidy thành Table"], "S30a_create_table.png", "hộp Create Table"),
       ("Table Name", [["Đặt tên bảng có nghĩa: ", B("tblSales", INK)]], "S30b_table_name.png", "Table Design → Table Name = tblSales"),
       ("Structured Reference", ["Công thức theo tên cột, tự điền cả cột:", fxl(formula="=[@Quantity]*[@Unit_Price]", size=14)],
        "S30c_revenue.png", "cột Revenue tự điền")]
for k, (name, purpose, img, what) in enumerate(TBL):
    x = [1.67, 5.47, 9.28][k]
    tool(s, x, 1.5, 3.46, name, purpose, h_purpose=0.85, psize=15)
    shot(s, x, 2.95, 3.46, 2.35, what, "Demo/B1_Demo_Table_Validation.xlsx · Sales", img)
    if k: vline(s, x - 0.17, 1.5, 3.8)
tip(s, L, 5.5, W, 1.1, [["Table ", B("tự mở rộng", INK), " khi thêm dòng, nên công thức, Pivot (B3) và Power Query (B4) tự nhận dữ liệu mới."]], pro=True, size=17)
footnote(s, "Ảnh: Demo/B1_Demo_Table_Validation.xlsx, sheet Sales")
flow(s, F_BN6)
notes(s, 30)

# 31 · THỰC HÀNH BN6
practice(31, "BN6", "Làm phẳng file case thành tblSales", 10, R5, [
    ["File ", B("Practice/B1_MCI_Mart_Q1_2025_Dirty.xlsx", INK), ", sheet ", B("BaoCao_Q1_2025", INK), ":"],
    step(1, ["Xóa dòng tiêu đề báo cáo và dòng nhóm; tiêu đề chỉ còn 1 dòng; cột A đặt tên ", B("Region", INK), "."]),
    step(2, "Bỏ gộp ô cột Region và điền đầy giá trị (Bắc / Trung / Nam)."),
    step(3, "Xóa dòng trống (Ctrl + ↓ dừng ngay trên nó). Rồi xóa 4 dòng \"Tổng…\" bằng nút lọc: Ctrl + Shift + L → cột Order_ID → Text Filters → Contains \"Tổng\" → chọn các dòng đang hiện → chuột phải → Delete Row → Clear Filter."),
    step(4, "Chuyển 15 ô Quantity và 20 ô Order_Date dạng chữ (đã đếm ở BN5) thành số và ngày: Quantity dùng Error Checking → Convert to Number; Order_Date dùng Data → Text to Columns, định dạng DMY."),
    step(5, ["Ctrl + T, đặt tên ", B("tblSales", INK), "."]),
], ["Ctrl + ↓ chạy thẳng tới dòng cuối.", "Chọn ô Order_ID đầu tiên → Ctrl + Shift + ↓:", [("Count = ", {}), ("6.187", {"b": True, "color": NAVY, "size": 22})],
    "Chọn ô Quantity đầu tiên → Ctrl + Shift + ↓:", [("Sum = ", {}), ("10.984", {"b": True, "color": NAVY, "size": 22})],
    [("(còn 2 ô âm, sửa ở BN8)", {"color": INK2, "size": 13})]], size=16, space=11, flow_at=F_BN6)

# 32 · THỰC HÀNH BN7
practice(32, "BN7", "Revenue, Pct_Share và Watch Window", 5, R5, [
    ["Trên ", B("tblSales", INK), " của file Dirty vừa làm:"],
    step(1, "Thêm cột cuối bảng:"),
    fxl("Revenue", "=[@Quantity]*[@Unit_Price]", size=14),
    step(2, ["Thêm sheet ", B("Kiem_tra", INK), ", ô C5 là tổng doanh thu:"]),
    fxl("C5", "=SUM(tblSales[Revenue])", size=14),
    step(3, "Thêm cột cuối bảng (khóa ô tổng bằng F4):"),
    fxl("Pct_Share", "=[@Revenue]/Kiem_tra!$C$5", size=14),
    step(4, "Formulas → Watch Window → Add Watch: ô Kiem_tra!C5."),
], ["Tổng cột Pct_Share =", BIG("100%"), "Kiem_tra!C5 lúc này =", BIG("941.314.000")], size=15, space=9, flow_at=F_BN7)

# 33 · Data Validation
s = content("Data Validation: chặn lỗi mới, tìm lỗi cũ", R6)
tool(s, L, 1.45, W, "Data Validation", "Giới hạn giá trị được phép nhập: Whole/Decimal, khoảng giá trị, List, Date, Text length, Custom.", h_purpose=0.45, psize=15)
DV = [("S33a_list.png", "Store_Code: List =Store!$A$2:$A$13", "Data Validation · List · Source =Store!$A$2:$A$13"),
      ("S33b_quantity.png", "Quantity: Whole number > 0", "Data Validation · Whole number · greater than 0"),
      ("S33c_error_alert.png", "Error Alert tiếng Việt", "Data Validation · tab Error Alert, câu tiếng Việt"),
      ("S33d_loc_st3.png", "Nút lọc Store_Code: ST3 nằm cuối danh sách, sau ST12",
       "nút lọc Store_Code mở ra, ST3 nằm cuối danh sách, sau ST12")]
for k, (img, cap, what) in enumerate(DV):
    x = L + k * 2.8
    shot(s, x, 2.45, 2.67, 2.3, what, "Demo/B1_Demo_Table_Validation.xlsx · Sales" + (" (sau Ctrl + T ở slide 30)" if k == 3 else ""), img)
    tb(s, x, 4.8, 2.67, 0.35, cap, size=12, color=INK2, align="ctr")
tip(s, L, 5.3, 4.3, 1.4, [["Tab ", B("Error Alert", INK), " cho phép tự viết thông báo lỗi bằng tiếng Việt."]], size=14)
tip(s, 6.12, 5.3, 6.62, 1.4, [["Validation chỉ chặn dữ liệu ", B("nhập mới", INK), "; ô sai có sẵn vẫn nằm im. Tìm chúng bằng ", B("nút lọc", INK),
                               " của cột, sửa, rồi đếm lại bằng COUNTIF cho tới khi bằng 0."]], pro=True, size=14)
footnote(s, "Ảnh: Demo/B1_Demo_Table_Validation.xlsx, sheet Sales")
flow(s, F_BN8)
notes(s, 33)

# 34 · THỰC HÀNH BN8
practice(34, "BN8", "Tìm lỗi có sẵn, chặn lỗi mới", 7, R6, [
    ["Trên ", B("tblSales", INK), " của file Dirty:"],
    step(1, ["Ở sheet ", B("Kiem_tra", INK), ", đếm lỗi có sẵn:"]),
    fxl("C7", "=COUNTIF(tblSales[Store_Code],\"ST3\")"),
    fxl("C8", "=COUNTIF(tblSales[Quantity],\"<=0\")"),
    step(2, "Dùng nút lọc tìm từng dòng sai và sửa:"),
    fxl("Store_Code:", text="mã ngoài ST01–ST12 → sửa thành mã đúng cùng miền"),
    fxl("Quantity:", text="Number Filters → Less Than Or Equal To 0 → sửa thành số dương"),
    step(3, "Đặt Data Validation:"),
    fxl("Store_Code", "=Store!$A$2:$A$13", lead="List, Source "),
    fxl("Quantity", text="Whole number, greater than 0"),
    step(4, "Gõ thử ST99 và -1: Excel phải chặn; bấm Cancel."),
], [[("C7 và C8 = ", {}), ("0", {"b": True, "color": NAVY, "size": 22})], [("(trước khi sửa là 3 và 2)", {"color": INK2, "size": 13})],
    "Watch Window: Kiem_tra!C5 =", BIG("941.454.000", size=22), "Sum Quantity =", BIG("10.990", size=22)], size=13, space=6, flow_at=F_BN8)

# 35 · Chữa bài nhanh & lý lịch tblSales
s = content("Chữa bài nhanh & lý lịch tblSales", R7)
tb(s, L, 1.45, 4.4, 0.35, "Checklist brick output B1", size=15, color=NAVY, bold=True)
CHK = [["Table ", B("tblSales", INK), ", 6.187 dòng"], ["Không ô gộp, không dòng tổng, không dòng trống"],
       ["Có Validation; hai ô COUNTIF đếm ô sai (ST3, Quantity ≤ 0) bằng 0"], ["Không còn lỗi công thức"],
       ["Tổng doanh thu = 941.454.000; tổng Pct_Share = 100%"]]
for k, t in enumerate(CHK):
    y = 1.9 + k * 0.55
    box(s, L, y + 0.08, 0.26, 0.26, fill=WHITE, line=NAVY, lw=1.5, name=f"Checkbox {k + 1}")
    tb(s, L + 0.4, y, 4.0, 0.5, [t], size=12, anchor="ctr")
shot(s, L, 4.7, 4.4, 1.95, "sheet Kiem_tra của file đáp án, 8 dòng ✔",
     "Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx · Kiem_tra · A4:E12", "S35_kiem_tra.png")
tb(s, 6.3, 1.45, 6.44, 0.35, "Lý lịch tblSales", size=15, color=NAVY, bold=True)
table(s, 6.3, 1.9, [2.6, 1.45, 2.39], [
    ["Bước", "Làm ở", "Vì sao"],
    ["Tiêu đề 1 dòng, bỏ gộp ô, điền Region", "BN6 (slide 31)", "Tiêu đề 2 tầng, ô gộp làm Filter, Sort chạy sai"],
    ["Xóa dòng trống, lọc Contains \"Tổng\" xóa 4 dòng tổng", "BN6 (slide 31)", "SUM cả cột cộng gần gấp ba"],
    ["Chuyển 15 ô Quantity, 20 ô Order_Date dạng chữ", "BN6, đếm ở BN5 (slide 28)", "COUNT, SUM bỏ sót ô chữ"],
    [["Ctrl + T, tên ", B("tblSales", INK)], "BN6 (học ở slide 30)", "Tự mở rộng, công thức theo tên cột"],
    ["Cột Revenue, Pct_Share; ô Kiem_tra!C5", "BN7 (slide 32)", "Không có trong file gốc; Pct_Share cần $ (slide 20)"],
    ["Sửa 3 ô ST3, 2 ô Quantity âm", "BN8 (slide 34)", "Tổng từ 941.314.000 lên 941.454.000"],
    ["Validation Store_Code, Quantity", "BN8 (học ở slide 33)", "Chặn nhập sai từ nay"],
], size=10.5, rowh=0.59)
footnote(s, "Ảnh: Practice/B1_MCI_Mart_Q1_2025_Answer.xlsx, sheet Kiem_tra (8 dòng đối soát). File này là file khởi đầu Buổi 2.")
flow(s, F_B2)
notes(s, 35)

# 36 · Quiz
notes(section("Excel Quiz Challenge", "7 câu hỏi nhanh · câu 6–7 là tình huống"), 36)

# 37–43 · Quiz
quiz(37, "Cell References", "Ký hiệu nào dùng để tạo tham chiếu tuyệt đối?", {"A": "#", "B": "$", "C": "@", "D": "!"}, "B")
quiz(38, "Cell References", "Tham chiếu nào cố định dòng nhưng để cột tương đối?", {"A": "$A$1", "B": "A1", "C": "A$1", "D": "$A1"}, "C")
quiz(39, "Shortcuts", "Tổ hợp nào dán giá trị?", {"A": "Alt H V V", "B": "Ctrl V", "C": "Ctrl Alt V", "D": "Alt V V"}, "A")
quiz(40, "Auditing", "Công cụ nào vẽ mũi tên tới các ô bị ảnh hưởng bởi ô đang chọn?",
     {"A": "Error Checking", "B": "Trace Precedents", "C": "Trace Dependents", "D": "Evaluate Formula"}, "C")
quiz(41, "Common Errors", "Lỡ xóa một ô đang được công thức tham chiếu, lỗi nào xuất hiện?",
     {"A": "#NAME?", "B": "#N/A", "C": "#VALUE!", "D": "#REF!"}, "D")
quiz(42, "Tình huống — Data Structure",
     "Sếp gửi file bán hàng có ô gộp theo vùng và dòng \"Tổng\" sau mỗi vùng, nhờ tính doanh thu từng vùng. Việc đầu tiên nên làm là gì?",
     {"A": "Viết SUM cho từng vùng ngay", "B": "Đưa về dạng tidy rồi chuyển thành Table", "C": "Tô màu từng vùng", "D": "Chụp màn hình gửi lại sếp"},
     "B", qsize=20, osize=17)
quiz(43, "Tình huống — Automation",
     "Mỗi tháng bạn dán thêm dữ liệu mới vào cuối bảng và muốn cột Revenue tự tính. Nên dùng gì?",
     {"A": "Data Validation", "B": "Excel Table", "C": "Freeze Panes", "D": "Show Formulas"}, "B", qsize=20)

# 44 · Tổng kết
s = content("Tổng kết", R8)
tb(s, L, 1.6, 5.6, 0.45, "Điểm chính cần nhớ", size=18, color=NAVY, bold=True)
tb(s, L, 2.15, 5.6, 4.5, ["(1) Kiểm tra máy trước.", [B("(2) $", INK), " cho phép tái sử dụng công thức."], "(3) Lỗi là tín hiệu.",
                         "(4) Tidy data + Table là nền móng.", "(5) Validation chặn lỗi mới; nút lọc và COUNTIF tìm lỗi cũ."], size=18, space=12)
box(s, 7.5, 1.6, 5.24, 3.6, fill=ALT, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.04, name="Question box")
tb(s, 7.7, 1.75, 4.84, 0.45, "Câu hỏi cuối buổi (trả lời miệng)", size=16, color=NAVY, bold=True)
tb(s, 7.7, 2.3, 4.84, 1.6, "“File này giờ dùng được chưa, vì sao?”", size=26, color=NAVY, bold=True, anchor="ctr")
for k, t in enumerate(["Số dòng", "Tổng doanh thu", "Ô sai còn lại"]):
    chip(s, 7.7 + k * 1.64, 4.35, 1.52, t, fill=WHITE, line=HAIR, size=12, name=f"Tag {t}", h=0.45)
notes(s, 44)

# 45 · Preview B2
s = content("Buổi sau: tính KPI bằng SUMIFS và XLOOKUP", R8)
tb(s, L, 1.55, 7.0, 0.9, "“Doanh thu, số đơn, biên lợi nhuận của từng miền tháng này là bao nhiêu?”", size=19, color=NAVY, bold=True)
tb(s, L, 2.5, 7.0, 0.85, [[B("Nguyên liệu: ", INK), B("tblSales", INK), " hôm nay + bảng ", B("Product", INK)],
                         [B("Công cụ: ", INK), "Dimension / Measure / Grain, SUMIFS, XLOOKUP"]], size=15, space=4)
tb(s, L, 3.45, 7.0, 2.6, [[B("Về nhà")],
                         ["Làm nốt bài nhanh chưa xong (", B("B1_Bai_Nhanh.xlsx", INK), ") · đọc handout B1 · ôn dấu $"],
                         ["Làm ", B("Bài tập về nhà (bắt buộc)", INK), ": file ", B("B1_BTVN_MCI_Mart_T4_2025.xlsx", INK)],
                         "Nộp trước Buổi 2 tại hocvien.mcivietnam.com, tên file B1_BTVN_<HoTen>.xlsx",
                         "Tick \"Checklist trước Buổi 2\" (mục 11 handout)"], size=14, space=4)
box(s, L, 6.15, 7.0, 0.55, fill=WARN_BG, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.1, name="Mac box")
tb(s, L + 0.15, 6.15, 6.7, 0.55, [[B("Dùng Mac: ", INK), "báo giảng viên và chốt phương án máy Windows ", B("trước Buổi 2", INK), "."]], size=14, anchor="ctr")
box(s, 9.07, 4.6, 3.67, 1.0, fill=NAVY, name="Brick B1")                       # [VẼ] viên gạch B1 xong → B2 sáng lên
tb(s, 9.17, 4.6, 3.47, 1.0, "✓  B1 · Dữ liệu tidy (Table)", size=17, color=WHITE, bold=True, anchor="ctr")
box(s, 9.07, 3.3, 3.67, 1.0, fill=WHITE, line=BLUE, lw=2.25, name="Brick B2")
tb(s, 9.17, 3.3, 3.47, 1.0, "B2 · Bảng làm giàu + KPI (SUMIFS)", size=17, color=NAVY, bold=True, anchor="ctr")
arrow(s, 10.9, 4.55, 10.9, 4.35, color=NAVY, w=1.5, name="Brick arrow")
notes(s, 45)

QUIZ = set(range(37, 44))
assert len(prs.slides) == 45, len(prs.slides)
for i, sl in enumerate(prs.slides, 1):      # mọi slide có speaker notes; quiz 37–43 có shape đáp án hiện khi bấm
    assert sl.has_notes_slide and sl.notes_slide.notes_text_frame.text.strip(), i
    assert sl.notes_slide.notes_text_frame.text == NOTES[i], ("notes lệch số slide", i)
    assert (i in QUIZ) == any(sh.name.startswith(("Answer ", "Dim ")) for sh in sl.shapes), i
    assert (i not in QUIZ) or sl._element.find(qn("p:timing")) is not None, ("đáp án phải hiện khi bấm", i)
    assert (i in range(28, 36)) == any(sh.name.startswith("Flow ") for sh in sl.shapes), ("dải dòng chảy chỉ ở slide 28–35", i)
    txt = " ".join(sh.text_frame.text for sh in sl.shapes if sh.has_text_frame)
    assert "=@" not in txt and "[VẼ]" not in txt, i
prs.save(OUT)
print("ok", OUT, len(prs.slides), "slide;", f"còn {len(MISSING)} khung [CHỤP] chưa có ảnh:" if MISSING else "đủ ảnh.", " ".join(MISSING))
