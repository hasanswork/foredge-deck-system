"""Foredge deck design system for python-pptx.

Usage:
    from foredge_deck import *          # tokens, layout grid and components
    sl = new("speaker notes")           # new 16:9 slide with background + footer
    header(sl, "Title", "Subtitle", tag="Optional tag")
    ...
    save("out.pptx")

Most decks should use the ready-made layouts in foredge_patterns.py. See BRAND_BOOK.md for the rules,
examples/template.py for every pattern and examples/wireless-routers/ for a full real deck.
"""
import sys, os
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.oxml.ns import qn
from lxml import etree

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
CROP = os.path.join(ROOT, "products"); ICON = os.path.join(ROOT, "icons"); LOGO = os.path.join(ROOT, "logo")
FAC = os.path.join(ROOT, "factory"); CERTS = os.path.join(ROOT, "certs.png")

# ---- tokens: Foredge DC deck + brand positioning deck ----
BLACK = "000000"; INK = "111827"; BODY = "1F2937"; SLATE = "374151"
BLUE = "1F87F6"; BLUE2 = "267CE1"; NAVY = "0B3FBF"; NAVY2 = "0A2A7A"
BGTOP = "EAF2FF"; PANEL = "E3F0FF"; CHIP = "D3E5FD"; ROW = "EEF5FF"; LINE = "D5DEEB"; WHITE = "FFFFFF"
GREEN = "2E9F5A"; GREENBG = "E6F5EA"; GREY = "4B5568"
FONT = "Arial"
SCALE = [12, 14, 16, 20, 28, 36, 44]

prs = Presentation()
prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]; SW = 13.333; M = 0.6; CW = SW - 2 * M

def rgb(h): return RGBColor.from_string(h)

def _clr(parent, hexv, alpha=None):
    c = etree.SubElement(parent, qn("a:srgbClr")); c.set("val", hexv)
    if alpha is not None:
        a = etree.SubElement(c, qn("a:alpha")); a.set("val", str(int(alpha * 100000)))
    return c

def gradient(s, stops, angle=90, radial=False):
    spPr = s._element.spPr
    old = spPr.find(qn("a:solidFill"))
    if old is None: old = spPr.find(qn("a:noFill"))
    g = etree.Element(qn("a:gradFill")); g.set("rotWithShape", "1")
    lst = etree.SubElement(g, qn("a:gsLst"))
    for pos, hexv, al in stops:
        gs = etree.SubElement(lst, qn("a:gs")); gs.set("pos", str(int(pos * 1000))); _clr(gs, hexv, al)
    if radial:
        p = etree.SubElement(g, qn("a:path")); p.set("path", "circle")
        f = etree.SubElement(p, qn("a:fillToRect")); [f.set(k, "50000") for k in "ltrb"]
    else:
        l = etree.SubElement(g, qn("a:lin")); l.set("ang", str(int(angle * 60000))); l.set("scaled", "0")
    old.addprevious(g); spPr.remove(old)

def shadow(s, blur=0.22, dist=0.06, alpha=0.18, color="1F3A68"):
    spPr = s._element.spPr
    eff = etree.SubElement(spPr, qn("a:effectLst"))
    sh = etree.SubElement(eff, qn("a:outerShdw"))
    sh.set("blurRad", str(int(Emu(Inches(blur))))); sh.set("dist", str(int(Emu(Inches(dist))))); sh.set("dir", "5400000"); sh.set("algn", "t"); sh.set("rotWithShape", "0")
    _clr(sh, color, alpha)

def shape(sl, kind, x, y, w, h, fill=None, line=None, lw=1.0, radius=None, alpha=None, name=None, adj=None):
    s = sl.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
    s.shadow.inherit = False
    if fill:
        s.fill.solid(); s.fill.fore_color.rgb = rgb(fill)
        if alpha is not None:
            c = s._element.spPr.find(qn("a:solidFill")).find(qn("a:srgbClr"))
            a = etree.SubElement(c, qn("a:alpha")); a.set("val", str(int(alpha * 100000)))
    else: s.fill.background()
    if line: s.line.color.rgb = rgb(line); s.line.width = Pt(lw)
    else: s.line.fill.background()
    if radius is not None: s.adjustments[0] = radius
    if adj is not None: s.adjustments[0] = adj
    if name: s.name = name
    return s

def rrect(sl, x, y, w, h, fill, r=0.08, **k): return shape(sl, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h, fill=fill, radius=r, **k)
def rect(sl, x, y, w, h, fill, **k): return shape(sl, MSO_SHAPE.RECTANGLE, x, y, w, h, fill=fill, **k)
def oval(sl, cx, cy, w, h, fill=None, **k): return shape(sl, MSO_SHAPE.OVAL, cx - w/2, cy - h/2, w, h, fill=fill, **k)
def hline(sl, x, y, w, color=LINE, t=0.012): rect(sl, x, y, w, t, color)
def vline(sl, x, y, h, color=BLUE, t=0.018): rect(sl, x, y, t, h, color)

def text(sl, x, y, w, h, paras, size=14, color=INK, bold=False, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
         italic=False, space_after=0, line_spacing=None, name=None):
    tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    if name: tb.name = name
    tf = tb.text_frame; tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    tf.vertical_anchor = anchor
    if isinstance(paras, str): paras = [paras]
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        if space_after: p.space_after = Pt(space_after)
        if line_spacing: p.line_spacing = line_spacing
        runs = [para] if isinstance(para, (str, tuple)) else para
        for r in runs:
            t, o = (r, {}) if isinstance(r, str) else r
            run = p.add_run(); run.text = t
            f = run.font; f.name = FONT
            f.size = Pt(min(SCALE, key=lambda s: (abs(s - o.get("size", size)), -s))); f.bold = o.get("bold", bold); f.italic = o.get("italic", italic)
            f.color.rgb = rgb(o.get("color", color))
    return tb

def img(sl, path, cx, cy, bw, bh, alt=None, name=None):
    iw, ih = Image.open(path).size
    s = min(bw / iw, bh / ih); w, h = iw * s, ih * s
    p = sl.shapes.add_picture(path, Inches(cx - w/2), Inches(cy - h/2), Inches(w), Inches(h))
    if name: p.name = name
    if alt: p._element.nvPicPr.cNvPr.set("descr", alt)
    return p, w, h

def prod(sl, key, cx, cy, bw, bh, alt=None, glow_=True):
    path = os.path.join(CROP, key + ".png")
    iw, ih = Image.open(path).size
    s = min(bw / iw, bh / ih); w, h = iw * s, ih * s
    if glow_:
        g = oval(sl, cx, cy + h/2 - 0.02, w * 1.15, max(0.22, h * 0.12), fill=BLUE)
        gradient(g, [(0, BLUE, 0.55), (100, BLUE, 0)], radial=True)
    return img(sl, path, cx, cy, bw, bh, alt=alt or key.upper(), name=key)

def icon(sl, name, cx, cy, size, color="blue"):
    return img(sl, os.path.join(ICON, f"{name}_{color}.png"), cx, cy, size, size, alt=f"{name} icon", name=f"icon-{name}")


# ================= DESIGN SYSTEM =================
# Type scale (pt): CAPTION 12 / BODY 14 / H3 16 / H2 20 / STAT 28 / H1 36 / DISPLAY 44
CAP, BODYPT, H3, H2, STAT, H1, DISP = 12, 14, 16, 20, 28, 36, 44
G = 0.3                      # gap between blocks
CT, CB = 2.3, 6.7            # content top / bottom
X1 = SW - M                  # right edge of content

def cols(n, x0=M, x1=None, gap=G):
    x1 = X1 if x1 is None else x1
    w = (x1 - x0 - gap * (n - 1)) / n
    return [(x0 + i * (w + gap), w) for i in range(n)]

def logo(sl, x=M, y=0.45, h=0.34, white=False):
    path = os.path.join(LOGO, "logo_white.png" if white else "logo.png")
    iw, ih = Image.open(path).size; w = h * iw / ih
    p = sl.shapes.add_picture(path, Inches(x), Inches(y), Inches(w), Inches(h)); p.name = "Foredge logo"
    p._element.nvPicPr.cNvPr.set("descr", "Foredge logo")
    return w

def pill(sl, x, y, label, fill=CHIP, color=BLUE2, h=0.34, pad=0.18, bold=True, size=CAP):
    w = 0.092 * len(label) * size / 12 + 2 * pad
    rrect(sl, x, y, w, h, fill, r=0.5)
    text(sl, x, y, w, h, label, size=size, color=color, bold=bold, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    return w

def header(sl, title, sub=None, tag=None):
    if len(title) > 44: print(f"WARNING slide {N[0]}: title is {len(title)} chars; keep titles to 44 or fewer so they fit on one line: {title!r}")
    if sub and len(sub) > 110: print(f"WARNING slide {N[0]}: subtitle is {len(sub)} chars; keep it to 110 or fewer: {sub!r}")
    lw = logo(sl)
    if tag: pill(sl, M + lw + 0.3, 0.45, tag, bold=False)
    text(sl, M, 0.92, CW, 0.72, title, size=H1, bold=True, color=BLACK, anchor=MSO_ANCHOR.MIDDLE, name="Title")
    if sub: text(sl, M, 1.66, CW, 0.34, sub, size=H3, color=SLATE, anchor=MSO_ANCHOR.MIDDLE, name="Subtitle")

def footer(sl):
    icon(sl, "globe", X1 - 1.98, 7.0, 0.2)
    text(sl, X1 - 1.8, 6.87, 1.8, 0.26, "www.foredgetech.com", size=CAP, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)

def bg(sl):
    b = rect(sl, 0, 0, SW, 7.5, WHITE, name="Background")
    gradient(b, [(0, BGTOP, None), (55, "F6FAFF", None), (100, WHITE, None)], angle=90)

def panel(sl, x, y, w, h, r=0.06, name="Panel"):
    s = rrect(sl, x, y, w, h, PANEL, r=r, name=name)
    gradient(s, [(0, PANEL, None), (65, "F5FAFF", None), (100, WHITE, None)], angle=90)
    return s

def card(sl, x, y, w, h, kind, label, value, unit=None):
    s = rrect(sl, x, y, w, h, BLUE2, r=0.1)
    g = {"blue": ("2F8DF8", "1D63D6"), "navy": ("2257D6", NAVY2), "green": ("3DB06C", "23854A"),
         "grey": ("5E687C", "3D4556"), "black": ("1A1A1A", "000000")}[kind]
    gradient(s, [(0, g[0], None), (100, g[1], None)], angle=45); shadow(s)
    text(sl, x + 0.2, y + 0.16, w - 0.4, 0.22, label, size=CAP, color="D9E6FA", bold=True)
    text(sl, x + 0.2, y + 0.42, w - 0.4, 0.48, value, size=STAT, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    if unit: text(sl, x + 0.2, y + h - 0.38, w - 0.4, 0.22, unit, size=CAP, color="D9E6FA")

LH = {CAP: 0.25, BODYPT: 0.3, H3: 0.33}
def chev_list(sl, x, y, w, items, size=BODYPT, color=INK, lh=None):
    paras = [[("›  ", {"color": BLUE2, "bold": True}), (t, {})] for t in items]
    lh = lh or LH[size]
    return text(sl, x, y, w, lh * len(items) + 0.05, paras, size=size, color=color, line_spacing=1.0, space_after=size * 0.35)

def check_row(sl, x, y, w, t, size=BODYPT, color=INK):
    icon(sl, "circle-check", x + 0.12, y + 0.17, 0.24)
    text(sl, x + 0.4, y, w - 0.4, 0.34, t, size=size, color=color, anchor=MSO_ANCHOR.MIDDLE)

def h2(sl, x, y, w, t, color=BLUE2): return text(sl, x, y, w, 0.36, t, size=H2, bold=True, color=color, anchor=MSO_ANCHOR.MIDDLE)
def h3(sl, x, y, w, t, color=INK): return text(sl, x, y, w, 0.3, t, size=H3, bold=True, color=color, anchor=MSO_ANCHOR.MIDDLE)
def body(sl, x, y, w, h, t, color=INK, **k): return text(sl, x, y, w, h, t, size=BODYPT, color=color, **k)
def cap(sl, x, y, w, t, color=SLATE, bold=True, **k): return text(sl, x, y, w, 0.24, t, size=CAP, color=color, bold=bold, anchor=MSO_ANCHOR.MIDDLE, **k)

N = [0]
def new(notes="", foot=True):
    sl = prs.slides.add_slide(BLANK); N[0] += 1
    bg(sl)
    if notes: sl.notes_slide.notes_text_frame.text = notes
    if foot: footer(sl)
    return sl


import tempfile
_TMP = tempfile.mkdtemp(prefix="foredge_deck_")

def pimg(k):
    """Path of a product cut-out (assets/products/<k>.png)."""
    return os.path.join(CROP, k + ".png")

def photo(sl, name, x, y, w, h, caption=None):
    src = Image.open(os.path.join(FAC, name + ".jpg")).convert("RGB")
    iw, ih = src.size; ta = w / h
    if iw / ih > ta: nw = int(ih * ta); src = src.crop(((iw - nw) // 2, 0, (iw - nw) // 2 + nw, ih))
    else: nh = int(iw / ta); src = src.crop((0, (ih - nh) // 2, iw, (ih - nh) // 2 + nh))
    out = os.path.join(_TMP, f"_{name}_{int(w*100)}x{int(h*100)}.jpg"); src.save(out, quality=88)
    p = sl.shapes.add_picture(out, Inches(x), Inches(y), Inches(w), Inches(h)); p.name = name
    p._element.nvPicPr.cNvPr.set("descr", caption or name)
    if caption:
        cw_ = 0.088 * len(caption) + 0.36
        s = rrect(sl, x + 0.12, y + h - 0.46, cw_, 0.34, WHITE, r=0.5); shadow(s, blur=0.1, dist=0.03, alpha=0.2)
        text(sl, x + 0.12, y + h - 0.46, cw_, 0.34, caption, size=CAP, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def save(path, title=None):
    if title: prs.core_properties.title = title
    prs.save(path)
    print("saved", path, N[0], "slides")
