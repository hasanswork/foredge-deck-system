"""Foredge slide patterns: ready-made, topic-neutral slide layouts.

Each function adds one finished slide built only from foredge_deck tokens and components.
Pass your own content; the layout, grid, type and colours stay fixed.

    from foredge_patterns import *
    cover(["Data Center", "Products", "Introduction"], ["Full-stack. AI-ready.", "From data center to edge"],
          tiles=[("assets/photos/factory/smt-placement.jpg", "Manufacturing"), ...])
    features("Why Foredge", "Six reasons customers choose us", [("factory", "Own manufacturing", "..."), ...])
    save("out.pptx")

Images: pass a file path, a product key (a file in assets/products without .png), or None for a labelled placeholder.
"""
import os
from foredge_deck import *
from foredge_deck import _TMP

# ---------------------------------------------------------------- images
def _resolve(src):
    if src is None: return None
    if os.path.exists(src): return src
    for d, ext in ((CROP, ".png"), (FAC, ".jpg"), (ROOT, "")):
        p = os.path.join(d, src + ext)
        if os.path.exists(p): return p
    raise FileNotFoundError(f"image not found: {src}")

def placeholder(sl, x, y, w, h, label="Image"):
    """Labelled empty slot for a template: replace with a real product photo or picture."""
    rrect(sl, x, y, w, h, WHITE, r=0.06, line="BFD8FA", lw=1)
    icon(sl, "image", x + w / 2, y + h / 2 - 0.18, 0.4)
    text(sl, x, y + h / 2 + 0.1, w, 0.3, label, size=CAP, color=SLATE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def picture(sl, src, cx, cy, w, h, glow=True, label="Product image"):
    """Cut-out (transparent PNG) fitted into a w x h box centred on (cx, cy), with blue floor glow."""
    p = _resolve(src)
    if p is None:
        return placeholder(sl, cx - w / 2, cy - h / 2, w, h, label)
    iw, ih = Image.open(p).size; s = min(w / iw, h / ih); pw, ph = iw * s, ih * s
    if glow and p.lower().endswith(".png"):
        g = oval(sl, cx, cy + ph / 2 - 0.02, pw * 1.15, max(0.22, ph * 0.12), fill=BLUE)
        gradient(g, [(0, BLUE, 0.55), (100, BLUE, 0)], radial=True)
    return img(sl, p, cx, cy, w, h, alt=os.path.basename(p))

def fill_photo(sl, src, x, y, w, h, caption=None):
    """Photo cropped to fill the box exactly, with an optional white caption pill."""
    p = _resolve(src)
    if p is None:
        return placeholder(sl, x, y, w, h, caption or "Photo")
    im = Image.open(p).convert("RGB"); iw, ih = im.size; ta = w / h
    if iw / ih > ta: nw = int(ih * ta); im = im.crop(((iw - nw) // 2, 0, (iw - nw) // 2 + nw, ih))
    else: nh = int(iw / ta); im = im.crop((0, (ih - nh) // 2, iw, (ih - nh) // 2 + nh))
    out = os.path.join(_TMP, f"fill_{abs(hash((p, w, h)))}.jpg"); im.save(out, quality=88)
    pic = sl.shapes.add_picture(out, Inches(x), Inches(y), Inches(w), Inches(h)); pic.name = os.path.basename(p)
    if caption:
        cw_ = 0.088 * len(caption) + 0.36
        s = rrect(sl, x + 0.12, y + h - 0.46, cw_, 0.34, WHITE, r=0.5); shadow(s, blur=0.1, dist=0.03, alpha=0.2)
        text(sl, x + 0.12, y + h - 0.46, cw_, 0.34, caption, size=CAP, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

def _cards_row(sl, x0, x1, y, cards, h=1.3, gap=0.2):
    for (x, w), c in zip(cols(len(cards), x0, x1, gap), cards):
        kind, label, value = c[:3]; unit = c[3] if len(c) > 3 else None
        card(sl, x, y, w, h, kind, label, value, unit)

# ---------------------------------------------------------------- 1 cover
def cover(title_lines, tagline_lines, tiles=(), company="Shenzhen Foredge Technology Co., Ltd",
          strapline="World-Class Supplier of ICT Infrastructure Network Equipment", notes=""):
    """Title slide. title_lines: up to 3 short lines (44 pt). tagline_lines: 1-2 lines.
    tiles: up to 4 (image, label) pairs shown on slanted blue tiles; image may be None."""
    sl = new(notes, foot=False)
    X = 0.9
    logo(sl, X, 0.85, 0.62)
    text(sl, X, 1.6, 5.5, 0.3, company, size=BODYPT, color=INK)
    text(sl, X, 2.35, 5.6, 2.3, list(title_lines), size=DISP, bold=True, color=BLACK, line_spacing=0.95, name="Title")
    text(sl, X, 4.8, 5.6, 0.3, strapline, size=BODYPT, color=INK)
    text(sl, X, 5.45, 5.6, 0.8, list(tagline_lines), size=H2, bold=True, color=SLATE)
    icon(sl, "globe", X + 0.1, 6.72, 0.2)
    text(sl, X + 0.28, 6.59, 2.5, 0.26, "www.foredgetech.com", size=BODYPT, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
    pos = [(6.55, 1.0, 5.95), (8.15, 1.55, 6.5), (9.75, 1.0, 5.95), (11.35, 1.55, 6.5)]
    for (x, y, ly), (src, lab) in zip(pos, list(tiles)[:4]):
        t = shape(sl, MSO_SHAPE.PARALLELOGRAM, x, y, 1.95, 4.1, fill=BLUE, adj=0.22, name="Tile")
        gradient(t, [(0, "3C93FA", None), (100, "CFE3FD", 0.6)], angle=90)
        p = _resolve(src)
        if p: img(sl, p, x + 0.98, y + 2.0, 1.45, 2.6, alt=lab)
        else: icon(sl, "image", x + 0.98, y + 2.0, 0.5, "white")
        lx = x + 0.55
        c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(lx + 0.12), Inches(y + 4.2), Inches(lx), Inches(ly - 0.06))
        c.line.color.rgb = rgb("9CC3F5"); c.line.width = Pt(1)
        text(sl, lx - 0.35, ly, 2.2, 0.3, lab, size=BODYPT, color=BLUE2)
    return sl

# ---------------------------------------------------------------- 2 section divider
def section(number, title, subtitle="", image=None, notes=""):
    """Section divider: big number + title on the left, one tall blue tile with an image on the right."""
    sl = new(notes)
    logo(sl)
    text(sl, M, 2.2, 7.0, 0.9, f"{number:02d}" if isinstance(number, int) else str(number), size=DISP, bold=True, color=BLUE2)
    text(sl, M, 3.1, 7.4, 1.4, title, size=H1, bold=True, color=BLACK, name="Title")
    if subtitle: text(sl, M, 4.55, 7.0, 0.7, subtitle, size=H3, color=SLATE)
    t = shape(sl, MSO_SHAPE.PARALLELOGRAM, 8.6, 0.9, 3.6, 5.7, fill=BLUE, adj=0.18, name="Tile")
    gradient(t, [(0, "3C93FA", None), (100, "CFE3FD", 0.6)], angle=90)
    p = _resolve(image)
    if p: img(sl, p, 10.4, 3.75, 2.4, 3.6, alt=title)
    else: icon(sl, "image", 10.4, 3.75, 0.6, "white")
    return sl

# ---------------------------------------------------------------- 3 agenda
def agenda(items, title="Agenda", subtitle="What this presentation covers", notes=""):
    """Numbered agenda, up to 8 (heading, one-line description) items in two columns."""
    sl = new(notes); header(sl, title, subtitle)
    half = (len(items) + 1) // 2
    for ci, (x, w) in enumerate(cols(2)):
        for ri, (h, d) in enumerate(items[ci * half:(ci + 1) * half]):
            n = ci * half + ri + 1; y = CT + ri * 1.1
            oval(sl, x + 0.27, y + 0.27, 0.54, 0.54, fill=BLUE2)
            text(sl, x, y, 0.54, 0.54, str(n), size=H3, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
            h2(sl, x + 0.8, y + 0.07, w - 0.8, h)
            body(sl, x + 0.8, y + 0.48, w - 0.8, 0.3, d, color=SLATE)
    return sl

# ---------------------------------------------------------------- 4 features grid
def features(title, subtitle, items, tag=None, notes=""):
    """3 or 6 (icon, heading, text) items in a 3-column grid. Use for reasons, benefits, capabilities."""
    sl = new(notes); header(sl, title, subtitle, tag)
    rows = 1 if len(items) <= 3 else 2
    rh = (CB - CT) / rows
    for i, (ic, h, d) in enumerate(items[:6]):
        x, w = cols(3)[i % 3]; y = CT + (i // 3) * rh
        rrect(sl, x, y, 0.62, 0.62, CHIP, r=0.25); icon(sl, ic, x + 0.31, y + 0.31, 0.34)
        h2(sl, x, y + 0.85, w, h, color=INK)
        body(sl, x, y + 1.3, w - 0.2, 0.8, d, color=SLATE)
        if rows == 2 and i < 3: hline(sl, x, CT + rh - 0.2, w)
    return sl

# ---------------------------------------------------------------- 5 stats + story
def stats(title, subtitle, cards, points, image=None, image_label="Image", tag=None, notes=""):
    """Up to 4 stat cards across the top; below, check-mark points (left) and an image panel (right)."""
    sl = new(notes); header(sl, title, subtitle, tag)
    _cards_row(sl, M, X1, CT, cards[:4])
    y = CT + 1.3 + G
    (lx, lw), (rx, rw) = cols(2)
    for j, t in enumerate(points[:5]):
        check_row(sl, lx, y + 0.1 + j * 0.5, lw, t)
    panel(sl, rx, y, rw, CB - y)
    picture(sl, image, rx + rw / 2, y + (CB - y) / 2, rw - 0.6, CB - y - 0.5, label=image_label)
    return sl

# ---------------------------------------------------------------- 6 spotlight (product / solution / service)
def spotlight(title, subtitle, images, series, specs, cards, highlights, best_for, alt_label="Rear view", notes=""):
    """The product slide pattern. images: [main, alt, (alt2)] paths/keys/None. specs: up to 3 lines.
    cards: 3 (kind, LABEL, value, unit). highlights: up to 4 one-line benefits. best_for: one line."""
    sl = new(notes); header(sl, title, subtitle)
    PW = 6.9
    panel(sl, M, CT, PW, CB - CT)
    iy = CT + 1.3
    imgs = list(images) + [None] * (2 - len(images)) if len(images) < 2 else list(images)
    if len(imgs) == 2:
        picture(sl, imgs[0], M + 2.1, iy, 2.6, 2.0, label="Main image")
        picture(sl, imgs[1], M + 4.7, iy, 1.5, 1.8, label="Alt view")
        vline(sl, M + 5.75, iy - 0.75, 1.5); cap(sl, M + 5.9, iy - 0.75, 0.9, alt_label, color=BLUE2, bold=False)
    else:
        picture(sl, imgs[0], M + 1.5, iy, 1.4, 2.0, label="Main image")
        for j, im in enumerate(imgs[1:3]):
            picture(sl, im, M + 3.35 + j * 1.85, iy, 1.4, 1.6, label="Alt view")
    h2(sl, M + 0.35, CT + 2.75, PW - 0.7, series)
    chev_list(sl, M + 0.35, CT + 3.25, PW - 0.7, specs[:3])
    rx = M + PW + G; rw = X1 - rx
    _cards_row(sl, rx, X1, CT, cards[:3])
    h3(sl, rx, CT + 1.6, rw, "Highlights")
    for j, t in enumerate(highlights[:4]):
        check_row(sl, rx, CT + 2.0 + j * 0.44, rw, t)
    rrect(sl, rx, CB - 0.5, rw, 0.5, CHIP, r=0.3)
    text(sl, rx + 0.2, CB - 0.5, rw - 0.4, 0.5, [[("Best for  ", {"bold": True, "color": NAVY}), (best_for, {"color": INK})]], size=BODYPT, anchor=MSO_ANCHOR.MIDDLE)
    return sl

# ---------------------------------------------------------------- 7 columns (use cases / segments / offers)
def columns(title, subtitle, items, label="RECOMMENDED", notes=""):
    """3 or 4 columns. Each item: dict(icon, tag, quote, heading, bullets, images) — images: 1 or 2 srcs/None.
    Use for use cases, customer segments, solution bundles or offers."""
    sl = new(notes); header(sl, title, subtitle)
    PH = 1.95
    for (x, w), it in zip(cols(len(items)), items):
        panel(sl, x, CT, w, PH)
        ims = it.get("images") or [None]
        if len(ims) == 2:
            picture(sl, ims[0], x + w * 0.34, CT + 1.15, w * 0.38, 1.25, label="Image")
            picture(sl, ims[1], x + w * 0.7, CT + 1.2, w * 0.42, 1.1, label="Image")
        else:
            picture(sl, ims[0], x + w / 2, CT + 1.15, w * 0.6, 1.25, label="Image")
        tg = it.get("tag", "")
        pw2 = 0.092 * len(tg) + 0.75
        s = rrect(sl, x + 0.15, CT + 0.15, pw2, 0.34, WHITE, r=0.5); shadow(s, blur=0.1, dist=0.03, alpha=0.15)
        icon(sl, it.get("icon", "circle-check"), x + 0.36, CT + 0.32, 0.2)
        text(sl, x + 0.54, CT + 0.15, pw2 - 0.6, 0.34, tg, size=CAP, bold=True, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
        if it.get("quote"): body(sl, x, CT + PH + 0.2, w, 0.62, it["quote"], color=SLATE, italic=True)
        cap(sl, x, CT + PH + 0.9, w, label)
        h3(sl, x, CT + PH + 1.15, w, it["heading"], color=BLUE2)
        chev_list(sl, x, CT + PH + 1.52, w, it.get("bullets", [])[:3])
    return sl

# ---------------------------------------------------------------- 8 table
def table(title, subtitle, header_row, rows, best=(), widths=None, tag=None, notes=""):
    """Spec / comparison table: blue rounded header, zebra rows, green 'best' cells.
    best: set of (row_index, col_index) to highlight. widths: inches per column (sum is scaled to full width)."""
    sl = new(notes); header(sl, title, subtitle, tag)
    n = len(header_row)
    widths = widths or [1.0] * n
    k = CW / sum(widths); colw = [w * k for w in widths]
    RH0 = 0.6; RH = min(0.7, (CB - CT - RH0) / max(1, len(rows)))
    hb = rrect(sl, M, CT, CW, RH0, BLUE, r=0.25); gradient(hb, [(0, "2F8DF8", None), (100, BLUE, None)], angle=0)
    tbl = sl.shapes.add_table(len(rows) + 1, n, Inches(M), Inches(CT), Inches(CW), Inches(RH0 + RH * len(rows))).table
    for j, w in enumerate(colw): tbl.columns[j].width = Inches(w)
    best = set(best)
    for r_ in range(len(rows) + 1):
        tbl.rows[r_].height = Inches(RH0 if r_ == 0 else RH)
        for c_ in range(n):
            cell = tbl.cell(r_, c_); val = header_row[c_] if r_ == 0 else str(rows[r_ - 1][c_])
            if r_ == 0: cell.fill.background()
            else:
                cell.fill.solid(); cell.fill.fore_color.rgb = rgb(GREENBG if (r_ - 1, c_) in best else (ROW if r_ % 2 == 1 else WHITE))
            cell.margin_left = cell.margin_right = Inches(0.15); cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]; p.text = ""
            run = p.add_run(); run.text = val; f = run.font
            f.size = Pt(BODYPT); f.name = FONT; f.bold = r_ == 0 or c_ == 0
            f.color.rgb = rgb(WHITE if r_ == 0 else (GREEN if (r_ - 1, c_) in best else INK))
    tp = tbl._tbl.tblPr; tp.set("firstRow", "1"); tp.set("bandRow", "0")
    return sl

# ---------------------------------------------------------------- 9 chart
def bar_chart(title, subtitle, categories, values, cards=(), number_format='#,##0', highlight=None, notes=""):
    """Horizontal bar chart (native, editable) with up to 3 stat cards on the right.
    highlight: set of category indexes drawn in accent blue (default: the largest values)."""
    sl = new(notes); header(sl, title, subtitle)
    cd = CategoryChartData(); cd.categories = list(categories); cd.add_series(title, list(values))
    cw_ = 7.9 if cards else CW
    ch = sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(M), Inches(CT), Inches(cw_), Inches(CB - CT), cd).chart
    ch.has_legend = False; ch.has_title = False
    ch.font.size = Pt(BODYPT); ch.font.name = FONT; ch.font.color.rgb = rgb(INK)
    pl = ch.plots[0]; pl.gap_width = 60; pl.has_data_labels = True
    dl = pl.data_labels; dl.number_format = number_format; dl.number_format_is_linked = False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(BODYPT); dl.font.bold = True; dl.font.color.rgb = rgb(INK)
    mx = max(values); highlight = set(highlight) if highlight is not None else {i for i, v in enumerate(values) if v == mx}
    for i, v in enumerate(values):
        pt = pl.series[0].points[i]; pt.format.fill.solid()
        pt.format.fill.fore_color.rgb = rgb(BLUE2 if i in highlight else "9EC6F7")
    va = ch.value_axis; va.maximum_scale = mx * 1.3; va.minimum_scale = 0; va.has_major_gridlines = False; va.visible = False
    ch.category_axis.format.line.color.rgb = rgb(LINE); ch.category_axis.tick_labels.font.size = Pt(BODYPT)
    if cards:
        rx = M + cw_ + G; rw = X1 - rx; chh = (CB - CT - 2 * G) / 3
        for j, c in enumerate(list(cards)[:3]):
            card(sl, rx, CT + j * (chh + G), rw, chh, c[0], c[1], c[2], c[3] if len(c) > 3 else None)
    return sl

# ---------------------------------------------------------------- 10 timeline / company
def timeline(title, subtitle, intro, events, band=(), strip_image=None, strip_label="Certifications", notes=""):
    """Company / history slide. intro: 1-2 lines. band: up to 3 (label, value) on a blue band.
    events: up to 9 (year, label, highlighted). strip_image: e.g. the certificates strip."""
    sl = new(notes); header(sl, title, subtitle)
    body(sl, M, CT, CW, 0.56, intro)
    if band:
        b = rect(sl, M, 3.0, CW, 0.62, BLUE, name="Band")
        gradient(b, [(0, "2F86F5", None), (70, "A9CDFB", None), (100, "EEF5FF", 0)], angle=0)
        for (x, w), (lab, v) in zip(cols(3, M + 0.3, M + 9.6), band):
            text(sl, x, 3.0, w, 0.62, [[(lab + "  ", {"size": H3}), (v, {"size": STAT, "bold": True})]], color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    ty = 4.6; x0, x1 = M + 0.7, X1 - 0.7
    hline(sl, x0, ty - 0.01, x1 - x0, color=BLUE, t=0.02)
    for i, (yr, lab, hi) in enumerate(events):
        x = x0 + i * (x1 - x0) / max(1, len(events) - 1)
        oval(sl, x, ty, 0.16, 0.16, fill=BLUE2 if hi else BLACK)
        up = i % 2 == 0; yy = ty - 0.72 if up else ty + 0.16
        if hi: rrect(sl, x - 0.68, yy - 0.04, 1.36, 0.6, CHIP, r=0.12)
        text(sl, x - 0.66, yy, 1.32, 0.52, [[(yr, {"bold": True, "color": BLUE2 if hi else INK})], [(lab, {"color": BLUE2 if hi else SLATE})]],
             size=CAP, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM if up else MSO_ANCHOR.TOP)
    if strip_image:
        h3(sl, M, 5.95, 2.2, strip_label)
        p = _resolve(strip_image); iw, ih = Image.open(p).size; w = min(X1 - M - 2.4, 1.2 * iw / ih)
        img(sl, p, M + 2.4 + w / 2, 6.1, w, 1.2, alt=strip_label)
    return sl

# ---------------------------------------------------------------- 11 process
def process(title, subtitle, steps, assurances=(), tag=None, notes=""):
    """3-5 numbered steps (heading, line) on a line; optional 3 (icon, heading, text) assurance panels below.
    Use only for real sequences: onboarding, ODM program, deployment, ordering."""
    sl = new(notes); header(sl, title, subtitle, tag)
    sc = cols(len(steps))
    hline(sl, sc[0][0] + 0.25, CT + 0.25, sc[-1][0] - sc[0][0], color=BLUE, t=0.02)
    for i, ((x, w), (h, d)) in enumerate(zip(sc, steps)):
        oval(sl, x + 0.25, CT + 0.25, 0.5, 0.5, fill=BLUE2)
        text(sl, x, CT, 0.5, 0.5, str(i + 1), size=H3, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        h3(sl, x, CT + 0.7, w, h)
        body(sl, x, CT + 1.05, w - 0.1, 0.62, d, color=SLATE)
    if assurances:
        h2(sl, M, CT + 1.95, 8, "Built-in assurances")
        y = CT + 2.5
        for (x, w), (ic, h, d) in zip(cols(len(assurances)), assurances):
            panel(sl, x, y, w, CB - y)
            rrect(sl, x + 0.3, y + 0.3, 0.56, 0.56, WHITE, r=0.25); icon(sl, ic, x + 0.58, y + 0.58, 0.3)
            h3(sl, x + 1.05, y + 0.43, w - 1.3, h)
            body(sl, x + 0.3, y + 1.05, w - 0.6, 0.9, d)
    return sl

# ---------------------------------------------------------------- 12 image grid / proof
def proof(title, subtitle, items, cards, photos, tag=None, notes=""):
    """Left: 3 (icon, heading, line) items and 3 stat cards. Right: 2x2 photos [(src, caption)].
    Use for manufacturing, case studies, deployments, events."""
    sl = new(notes); header(sl, title, subtitle, tag)
    LW = 6.3
    for i, (ic, h, d) in enumerate(items[:3]):
        y = CT + i * 0.95
        rrect(sl, M, y, 0.56, 0.56, CHIP, r=0.25); icon(sl, ic, M + 0.28, y + 0.28, 0.3)
        h3(sl, M + 0.8, y, LW - 0.8, h)
        body(sl, M + 0.8, y + 0.32, LW - 0.8, 0.3, d, color=SLATE)
    _cards_row(sl, M, M + LW, CB - 1.3, cards[:3])
    rx = M + LW + G
    (gx1, gw), (gx2, _) = cols(2, rx, X1, 0.2); gh = (CB - CT - 0.2) / 2
    slots = [(gx1, CT), (gx2, CT), (gx1, CT + gh + 0.2), (gx2, CT + gh + 0.2)]
    for (x, y), ph in zip(slots, list(photos) + [(None, "Photo")] * (4 - len(photos))):
        fill_photo(sl, ph[0], x, y, gw, gh, ph[1])
    return sl

# ---------------------------------------------------------------- 13 needs -> recommendation
def selector(title, subtitle, rows, headers=("If the customer says", "Recommend", "Why it wins"), tag="Sales Playbook", notes=""):
    """Up to 6 rows of (need in quotes, recommendation, reason, image src or None)."""
    sl = new(notes); header(sl, title, subtitle, tag)
    C1, C2, C3 = M + 0.3, M + 5.9, M + 9.2
    hb = rrect(sl, M, CT, CW, 0.55, BLUE, r=0.25); gradient(hb, [(0, "2F8DF8", None), (100, BLUE, None)], angle=0)
    for t, x in zip(headers, (C1, C2, C3)):
        text(sl, x, CT, min(3.3, X1 - x), 0.55, t, size=BODYPT, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    rh = (CB - CT - 0.6) / max(5, len(rows))
    for i, (q, m, why, im) in enumerate(rows[:6]):
        y = CT + 0.6 + i * rh
        if i % 2 == 1: rect(sl, M, y, CW, rh, ROW)
        body(sl, C1, y, C2 - C1 - 0.9, rh, q, anchor=MSO_ANCHOR.MIDDLE)
        p = _resolve(im)
        if p: img(sl, p, C2 - 0.45, y + rh / 2, 0.6, rh - 0.2)
        text(sl, C2, y, C3 - C2 - 0.2, rh, m, size=BODYPT, bold=True, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
        body(sl, C3, y, X1 - C3, rh, why, anchor=MSO_ANCHOR.MIDDLE)
    return sl

# ---------------------------------------------------------------- 14 market positioning
def positioning(title, subtitle, tiers, focus, competitors, differentiators, overview_note="", tag="Brand Positioning", notes=""):
    """4-tier market pyramid (top = enterprise). tiers: 4 (name, highlighted).
    focus: {tier_index: (heading, [2 bullets])}; a tier not highlighted may be summarised via key 'upper'.
    competitors: {tier_index: [up to 6 names]}. differentiators: 4 (icon, text) on the navy band."""
    sl = new(notes); header(sl, title, subtitle, tag)
    (c1x, c1w), (c2x, c2w), (c3x, c3w) = (M, 3.5), (M + 3.5 + G, 4.6), (M + 8.4 + 2 * G, X1 - (M + 8.4 + 2 * G))
    for x, w, lab in ((c1x, c1w, "MARKET SEGMENT"), (c2x, c2w, "FOCUS & VALUE"), (c3x, c3w, "KEY COMPETITORS")):
        cap(sl, x, CT, w, lab, color=NAVY, align=PP_ALIGN.CENTER)
    TY, TH, TG = 2.7, 0.8, 0.05; ty = lambda i: TY + i * (TH + TG)
    hues = [NAVY2, NAVY, "1A6BE8", BLUE]
    for i, (t, hi) in enumerate(tiers[:4]):
        top_w = c1w * (0.3 + 0.175 * i); bot_w = c1w * (0.3 + 0.175 * (i + 1)); x = c1x + (c1w - bot_w) / 2
        shape(sl, MSO_SHAPE.TRAPEZOID, x, ty(i), bot_w, TH, fill=hues[i] if hi else "C9D6EA", adj=((bot_w - top_w) / 2) / min(bot_w, TH))
        text(sl, x, ty(i), bot_w, TH, t, size=BODYPT if i else CAP, bold=True, color=WHITE if hi else SLATE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    for k, (h, items) in focus.items():
        if k == "upper":
            h3(sl, c2x, ty(0) + 0.05, c2w, h, color=SLATE); chev_list(sl, c2x, ty(0) + 0.45, c2w, items, size=CAP, color=SLATE)
        else:
            h3(sl, c2x, ty(k), c2w, h, color=NAVY); chev_list(sl, c2x, ty(k) + 0.3, c2w, items[:2], size=CAP)
    if overview_note: body(sl, c3x, ty(0) + 0.05, c3w, 1.4, overview_note, color=SLATE)
    for i, names in competitors.items():
        y = ty(i); rrect(sl, c3x, y, c3w, TH, ROW, r=0.1, line=LINE, lw=0.75)
        for j, nm in enumerate(names[:6]):
            cx, cw_ = cols(3, c3x + 0.12, c3x + c3w - 0.12, 0.08)[j % 3]; cy = y + 0.1 + (j // 3) * 0.32
            rrect(sl, cx, cy, cw_, 0.27, WHITE, r=0.4, line=LINE, lw=0.5)
            text(sl, cx, cy, cw_, 0.27, nm, size=CAP, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    by = 6.15; bh = CB - by
    b = rrect(sl, M, by, CW, bh, NAVY, r=0.2); gradient(b, [(0, NAVY, None), (100, NAVY2, None)], angle=0)
    for (x, w), (ic, t) in zip(cols(4, M + 0.3, X1 - 0.3), differentiators[:4]):
        icon(sl, ic, x + 0.15, by + bh / 2, 0.28, "white")
        text(sl, x + 0.42, by, w - 0.42, bh, t, size=BODYPT, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
    return sl

# ---------------------------------------------------------------- 15 closing
def closing(title, subtitle, blocks, impacts, ctas=(("file-text", "Request a quote"), ("handshake", "Find a partner")), notes=""):
    """3 blocks (heading, line, [3 bullets]) — the first is highlighted; 3 impact check rows; up to 3 CTA buttons."""
    sl = new(notes); header(sl, title, subtitle)
    BH = 2.3
    for i, ((x, w), (h, s, items)) in enumerate(zip(cols(3), blocks[:3])):
        hi = i == 0
        b = rrect(sl, x, CT, w, BH, PANEL, r=0.08)
        gradient(b, [(0, "2F8DF8", None), (100, "1D63D6", None)], angle=45) if hi else gradient(b, [(0, PANEL, None), (100, "F5FAFF", None)], angle=90)
        h2(sl, x + 0.3, CT + 0.25, w - 0.6, h, color=WHITE if hi else BLUE2)
        body(sl, x + 0.3, CT + 0.68, w - 0.6, 0.3, s, color="DCE8FB" if hi else SLATE)
        tb = chev_list(sl, x + 0.3, CT + 1.1, w - 0.6, items[:3], color=WHITE if hi else INK)
        if hi:
            for p in tb.text_frame.paragraphs:
                for r in p.runs: r.font.color.rgb = rgb(WHITE)
    iy = CT + BH + 0.4
    h2(sl, M, iy, 6, "Key business impact")
    for (x, w), t in zip(cols(3), impacts[:3]):
        check_row(sl, x, iy + 0.5, w, t)
    by_ = CB - 0.5
    for i, (ic, t) in enumerate(list(ctas)[:3]):
        x = M + i * (2.7 + G)
        rrect(sl, x, by_, 2.7, 0.5, BLUE2 if i == 0 else WHITE, r=0.5, line=None if i == 0 else BLUE2, lw=1.25)
        icon(sl, ic, x + 0.35, by_ + 0.25, 0.24, "white" if i == 0 else "blue")
        text(sl, x + 0.6, by_, 2.0, 0.5, t, size=BODYPT, bold=True, color=WHITE if i == 0 else BLUE2, anchor=MSO_ANCHOR.MIDDLE)
    return sl
