"""Worked example: a real product deck (Foredge Wi-Fi Routers & MiFi, 22 slides) built with the low-level components.
Run:  python examples/wireless-routers/wifi_routers_mifi.py out.pptx
Copy the slide patterns you need; every slide uses only foredge_deck components and tokens.
"""
import os, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", ".."))
from foredge_deck import *
OUT = sys.argv[1] if len(sys.argv) > 1 else "foredge_example.pptx"

# ================= PRODUCTS =================
P = {
 "fme-be5100-hm": dict(code="FME-BE5100-HM", name="Wi-Fi 7 Mesh Router", series="BE5100 Mesh",
   hook="Whole-home Wi-Fi 7. No dead zones, no lag.",
   cards=[("blue", "MAX WI-FI", "5011", "Mbps"), ("black", "WAN PORT", "2.5G", "multi-gig"), ("navy", "EASYMESH", "1+5", "units")],
   feats=["MLO dual-band for low-latency calls", "4K-QAM + 160 MHz for 4K video", "EasyMesh covers multi-floor homes", "4+1 high-gain 5 dBi antennas"],
   spec=["IEEE 802.11be, 688 + 4323 Mbps", "1x 2.5G WAN + 3x Gigabit LAN, 13.2 W", "Desktop tower, 112 x 108 x 213 mm"],
   best="Large homes and duplexes"),
 "fwr-be5100-sm": dict(code="FWR-BE5100-SM", name="Wi-Fi 7 Dual-Band Router", series="BE5100 Router",
   hook="Flagship Wi-Fi 7 in a slim, wall-mount body.",
   cards=[("blue", "MAX WI-FI", "5011", "Mbps"), ("black", "WAN PORT", "2.5G", "multi-gig"), ("navy", "CHANNEL", "160", "MHz")],
   feats=["Wi-Fi 7 MLO for lag-free gaming", "4K-QAM: 20% more data than Wi-Fi 6", "EasyMesh ready, add FME units later", "40 mm body, desk or wall-mount"],
   spec=["IEEE 802.11be, 688 + 4323 Mbps", "1x 2.5G WAN + 3x Gigabit LAN, 13.2 W", "4+1 x 5 dBi antennas, 218 x 153 x 40 mm"],
   best="Gamers, streamers, home offices"),
 "fme-ax3000-hm": dict(code="FME-AX3000-HM", name="Wi-Fi 6 Mesh Router", series="AX3000 Mesh",
   hook="Room-to-room mesh coverage at Wi-Fi 6 value.",
   cards=[("blue", "MAX WI-FI", "2976", "Mbps"), ("black", "SIGNAL", "+3", "dBi boost"), ("navy", "EASYMESH", "1+5", "units")],
   feats=["Extra 5 GHz antenna: +3 dBi signal", "160 MHz Wi-Fi 6 for many devices", "MU-MIMO and OFDMA efficiency", "EasyMesh up to 6 units, 3 levels"],
   spec=["IEEE 802.11ax, 574 + 2402 Mbps", "Gigabit WAN + 3x Gigabit LAN, 12 W", "Desktop tower, 112 x 108 x 213 mm"],
   best="Large homes on a budget"),
 "fwr-ax3000-sm": dict(code="FWR-AX3000-SM", name="Wi-Fi 6 Dual-Band Router", series="AX3000 Router",
   hook="Everyday Wi-Fi 6 that is easy to set up and secure.",
   cards=[("blue", "MAX WI-FI", "2976", "Mbps"), ("black", "ANTENNAS", "4+1", "5 dBi"), ("navy", "MANAGED", "Cloud", "or web")],
   feats=["Quick setup or cloud management", "Router / Bridge / WDS, PPTP & L2TP VPN", "Parental controls, DoS protection", "EasyMesh with 3-level cascading"],
   spec=["IEEE 802.11ax, 574 + 2402 Mbps, 160 MHz", "Gigabit WAN + 3x Gigabit LAN", "Desktop / wall-mount, 218 x 153 x 40 mm"],
   best="Apartments and small offices"),
 "fmr-ax3000-sm": dict(code="FMR-AX3000-SM", name="Wi-Fi 6 Router with 5G", series="AX3000 Router + 5G CPE",
   hook="A Wi-Fi 6 router on fibre, a 5G CPE anywhere else.",
   cards=[("blue", "MAX WI-FI", "2976", "Mbps"), ("black", "CELLULAR", "5G", "NR SA / NSA"), ("navy", "INTERNET", "2-in-1", "fibre or SIM")],
   feats=["Gigabit WAN: PPPoE, static or DHCP", "Nano-SIM 5G with 4G / 3G / 2G fallback", "Extra 5 GHz antenna: +3 dBi signal", "EasyMesh, 8 SSIDs, guest network"],
   spec=["IEEE 802.11ax, 574 + 2402 Mbps, 160 MHz", "1 WAN + 3 LAN Gigabit, 1x Nano-SIM, 11 W", "5G NR Sub-6 + FR2, desktop tower 213 mm"],
   best="Homes and offices on fibre or 5G"),
 "fmr-ax3000-sa": dict(code="FMR-AX3000-SA", name="Wi-Fi 6 Router with 4G", series="AX3000 Router + 4G CPE",
   hook="Fibre or 4G: one Wi-Fi 6 router for both.",
   cards=[("blue", "MAX WI-FI", "2976", "Mbps"), ("black", "CELLULAR", "4G", "LTE"), ("navy", "INTERNET", "2-in-1", "fibre or SIM")],
   feats=["Gigabit WAN: PPPoE, static or DHCP", "Nano-SIM 4G LTE, plug-and-play", "2 external + 3 internal antennas", "EasyMesh with 3-level cascading"],
   spec=["IEEE 802.11ax, 574 + 2402 Mbps, 160 MHz", "1 WAN + 3 LAN Gigabit, 1x Nano-SIM, 11 W", "Desktop, 218 x 153 x 40 mm"],
   best="Rural homes, shops, sites without fibre"),
 "fmf-ax150-hz": dict(code="FMF-AX150-HZ", name="4G MiFi Mobile Hotspot", series="AX150 MiFi",
   hook="Pocket-size Wi-Fi 6 for life on the move.",
   cards=[("blue", "WI-FI 6", "287", "Mbps"), ("black", "CLIENTS", "16", "users"), ("navy", "BATTERY", "3000", "mAh")],
   feats=["Insert a Nano-SIM, connect instantly", "2.4-inch status screen", "Omnidirectional high-gain antennas", "108 x 68 x 22 mm, fits any pocket"],
   spec=["IEEE 802.11b/g/n/ax, 4G LTE", "Up to 16 simultaneous clients", "3000 mAh battery, portable"],
   best="Travel, field teams, events"),
}
ORDER = ["fme-be5100-hm", "fwr-be5100-sm", "fme-ax3000-hm", "fwr-ax3000-sm", "fmr-ax3000-sm", "fmr-ax3000-sa", "fmf-ax150-hz"]
IMGS = {k: [f"{k}-1", f"{k}-2"] for k in P}; IMGS["fmf-ax150-hz"].append("fmf-ax150-hz-3")
VIEW = {"fmf-ax150-hz-2": "Front", "fmf-ax150-hz-3": "Angle"}

# ================= 1. COVER =================
sl = new("Open with the promise: one Foredge family covers every way a customer connects, at home, at work or on the move, with Wi-Fi 6 and Wi-Fi 7 mesh to fill every room.", foot=False)
CX = 0.9
logo(sl, CX, 0.85, 0.62)
text(sl, CX, 1.6, 5.5, 0.3, "Shenzhen Foredge Technology Co., Ltd", size=BODYPT, color=INK)
text(sl, CX, 2.35, 5.6, 2.3, ["Wi-Fi Routers", "& MiFi", "Introduction"], size=DISP, bold=True, color=BLACK, line_spacing=0.95, name="Title")
text(sl, CX, 4.8, 5.6, 0.3, "World-Class Supplier of ICT Infrastructure Network Equipment", size=BODYPT, color=INK)
text(sl, CX, 5.45, 5.6, 0.8, ["Wi-Fi 7. Mesh. Mobile.", "From the home to the office and beyond"], size=H2, bold=True, color=SLATE)
icon(sl, "globe", CX + 0.1, 6.72, 0.2)
text(sl, CX + 0.28, 6.59, 2.5, 0.26, "www.foredgetech.com", size=BODYPT, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
tiles = [(6.55, 1.0, "fme-be5100-hm-1", 1.35, 2.6, "Wi-Fi 7 Mesh", 5.95),
         (8.15, 1.55, "fwr-be5100-sm-1", 2.1, 1.75, "Wi-Fi 7 / 6 Routers", 6.5),
         (9.75, 1.0, "fmr-ax3000-sm-2", 1.35, 2.6, "4G / 5G SIM Routers", 5.95),
         (11.35, 1.55, "fmf-ax150-hz-1", 1.15, 1.75, "4G MiFi", 6.5)]
for x, y, im, bw, bh, lab, ly in tiles:
    t = shape(sl, MSO_SHAPE.PARALLELOGRAM, x, y, 1.95, 4.1, fill=BLUE, adj=0.22, name="Tile")
    gradient(t, [(0, "3C93FA", None), (100, "CFE3FD", 0.6)], angle=90)
    img(sl, pimg(im), x + 0.98, y + 2.0, bw, bh, alt=im.upper())
    lx = x + 0.55
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(lx + 0.12), Inches(y + 4.2), Inches(lx), Inches(ly - 0.06))
    c.line.color.rgb = rgb("9CC3F5"); c.line.width = Pt(1)
    text(sl, lx - 0.35, ly, 2.2, 0.3, lab, size=BODYPT, color=BLUE2)

# ================= 2. WHO WE ARE =================
sl = new("Company credentials first. The wireless AP/CPE line has been part of Foredge since 2015 and became a complete product line in 2024.")
header(sl, "Who we are", "The international brand of Shenzhen Fengrunda Technology Co., Ltd., founded in 2011")
body(sl, M, CT, CW, 0.56, "A Shenzhen-based ICT infrastructure provider focused on high-performance networking, data center and SMB solutions, combining in-house R&D, manufacturing and delivery, with products deployed in over 50 countries.", color=INK)
band = rect(sl, M, 3.0, CW, 0.62, BLUE, name="Patent band")
gradient(band, [(0, "2F86F5", None), (70, "A9CDFB", None), (100, "EEF5FF", 0)], angle=0)
for (x, w), (lab, v) in zip(cols(3, M + 0.3, M + 9.6), [("Patent inventions", "40+"), ("SW patents", "100+"), ("Other patents", "60+")]):
    text(sl, x, 3.0, w, 0.62, [[(lab + "  ", {"size": H3}), (v, {"size": STAT, "bold": True})]], color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
tl = [("2011", "Foredge founded", False), ("2012", "Switch line", False), ("2015", "AP / CPE line", True),
      ("2016", "High-tech award", False), ("2019", "Smart AIOT", False), ("2020", "Cloud AIOT", False),
      ("2021", "SZ new enterprise", False), ("2022", "Little Giant", False), ("2024", "Complete wireless line", True)]
ty = 4.6; x0, x1 = M + 0.7, X1 - 0.7
hline(sl, x0, ty - 0.01, x1 - x0, color=BLUE, t=0.02)
for i, (yr, lab, hi) in enumerate(tl):
    x = x0 + i * (x1 - x0) / (len(tl) - 1)
    oval(sl, x, ty, 0.16, 0.16, fill=BLUE2 if hi else BLACK)
    up = i % 2 == 0
    yy = ty - 0.72 if up else ty + 0.16
    if hi: rrect(sl, x - 0.68, yy - 0.04, 1.36, 0.6, CHIP, r=0.12)
    text(sl, x - 0.66, yy, 1.32, 0.52, [[(yr, {"bold": True, "color": BLUE2 if hi else INK})], [(lab, {"color": BLUE2 if hi else SLATE})]],
         size=CAP, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.BOTTOM if up else MSO_ANCHOR.TOP)
h3(sl, M, 5.95, 2.2, "Certifications")
img(sl, CERTS, M + 2.4 + 1.2 * 1366 / 210 / 2, 6.1, X1 - M - 2.4, 1.2, alt="Foredge certifications: ISO9001, ISO14001, ISO45001, CE, FCC, RoHS, ANATEL, WPC, CQC")

# ================= 3. BRAND POSITIONING =================
sl = new("Our positioning for the wireless line: SOHO and small commercial, where buyers want simple, smart and affordable. Upper tiers are covered by Foredge switching, servers and ceiling APs, so partners can sell one brand across every segment.")
header(sl, "Brand positioning: wireless for home & SMB", "Manufacturer-built Wi-Fi 7, mesh and mobile Wi-Fi, easy to deploy and competitively priced", tag="Brand Positioning")
(c1x, c1w), (c2x, c2w), (c3x, c3w) = [(M, 3.5), (M + 3.5 + G, 4.6), (M + 3.5 + G + 4.6 + G, X1 - (M + 8.7))]
for x, w, lab in [(c1x, c1w, "MARKET SEGMENT"), (c2x, c2w, "FOREDGE WIRELESS FOCUS & VALUE"), (c3x, c3w, "KEY COMPETITORS")]:
    cap(sl, x, CT, w, lab, color=NAVY, align=PP_ALIGN.CENTER)
TY, TH, TG = 2.7, 0.8, 0.05
tiers = [("Enterprise & DC", False), ("SMB commercial", False), ("Small commercial", True), ("SOHO", True)]
for i, (t, hi) in enumerate(tiers):
    top_w = c1w * (0.3 + 0.175 * i); bot_w = c1w * (0.3 + 0.175 * (i + 1))
    y = TY + i * (TH + TG); x = c1x + (c1w - bot_w) / 2
    adj = ((bot_w - top_w) / 2) / min(bot_w, TH)
    shape(sl, MSO_SHAPE.TRAPEZOID, x, y, bot_w, TH, fill=["", "", "1A6BE8", BLUE][i] if hi else "C9D6EA", adj=adj)
    text(sl, x, y, bot_w, TH, t, size=BODYPT if i else CAP, bold=True, color=WHITE if hi else SLATE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
ty = lambda i: TY + i * (TH + TG)
# focus column
h3(sl, c2x, ty(0) + 0.05, c2w, "Covered by the wider Foredge range", color=SLATE)
chev_list(sl, c2x, ty(0) + 0.45, c2w, ["S6700 switching, servers and optics", "Managed PoE switches, Wi-Fi 7 ceiling APs"], size=CAP, color=SLATE)
for i, h, items in [(2, "Simple, smart and affordable", ["Wi-Fi 7 / 6 mesh for shops and offices", "4G / 5G SIM routers where fibre is missing"]),
                    (3, "Easy to use, cost effective", ["Plug-and-play setup, Wi-Fi 7 routers", "Low-power 11 to 13.2 W designs"])]:
    h3(sl, c2x, ty(i), c2w, h, color=NAVY)
    chev_list(sl, c2x, ty(i) + 0.3, c2w, items, size=CAP, color=INK)
# competitors column
body(sl, c3x, ty(0) + 0.05, c3w, 1.4, "Enterprise and SMB: Cisco, Huawei, Arista, H3C, Ruijie and others, addressed by Foredge switching and AP lines.", color=SLATE)
for i, names in [(2, ["MikroTik", "NETGEAR", "D-Link", "Tenda", "IP-COM", "Cudy"]), (3, ["TP-Link", "Tenda", "Mercusys", "D-Link", "Netis", "Cudy"])]:
    y = ty(i)
    rrect(sl, c3x, y, c3w, TH, ROW, r=0.1, line=LINE, lw=0.75)
    for j, n in enumerate(names):
        (cx, cw_) = cols(3, c3x + 0.12, c3x + c3w - 0.12, 0.08)[j % 3]
        cy = y + 0.1 + (j // 3) * 0.32
        rrect(sl, cx, cy, cw_, 0.27, WHITE, r=0.4, line=LINE, lw=0.5)
        text(sl, cx, cy, cw_, 0.27, n, size=CAP, bold=True, color=INK, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
# differentiators band
by = 6.15; bh = CB - by
b1 = rrect(sl, M, by, CW, bh, NAVY, r=0.2); gradient(b1, [(0, NAVY, None), (100, NAVY2, None)], angle=0)
for (x, w), (ic, t) in zip(cols(4, M + 0.3, X1 - 0.3), [("factory", "Own factory, 3 SMT lines"), ("award", "200+ patents"), ("globe", "50+ countries"), ("handshake", "600+ channel partners")]):
    icon(sl, ic, x + 0.15, by + bh / 2, 0.28, "white")
    text(sl, x + 0.42, by, w - 0.42, bh, t, size=BODYPT, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)

# ================= 4. PORTFOLIO =================
sl = new("Four families, seven products. Lead with Wi-Fi 7 for premium buyers, Wi-Fi 6 for value, the 4G / 5G SIM routers where fibre is missing, MiFi for mobility.")
header(sl, "Wireless portfolio", "Connecting a home or a business? We cover every way to get online.")
LW = 4.4
fam = [("Wi-Fi 7 routers", "FME-BE5100-HM, FWR-BE5100-SM", "5011 Mbps, MLO, 2.5G WAN"),
       ("Wi-Fi 6 routers", "FME-AX3000-HM, FWR-AX3000-SM", "2976 Mbps, 160 MHz, EasyMesh"),
       ("Wi-Fi 6 routers with 4G / 5G", "FMR-AX3000-SM, FMR-AX3000-SA", "Fibre on the WAN port or a Nano-SIM"),
       ("Mobile MiFi", "FMF-AX150-HZ", "16 users, 3000 mAh, 2.4-inch screen")]
for i, (h, m, d) in enumerate(fam):
    y = CT + i * 1.12
    h2(sl, M, y, LW, h)
    body(sl, M, y + 0.45, LW, 0.3, m, color=INK, bold=True)
    body(sl, M, y + 0.78, LW, 0.3, d, color=SLATE)
px = M + LW + G; pw = X1 - px
panel(sl, px, CT, pw, CB - CT)
r1 = cols(3, px + 0.2, X1 - 0.2, 0.2); r2 = cols(4, px + 0.2, X1 - 0.2, 0.15)
for (x, w), (im, lab, bw, bh) in zip(r1, [("fme-be5100-hm-1", "Wi-Fi 7 Mesh", 1.1, 1.55), ("fwr-be5100-sm-1", "Wi-Fi 7 Router", 1.9, 1.35), ("fme-ax3000-hm-2", "Wi-Fi 6 Mesh", 1.1, 1.55)]):
    pill(sl, x + w / 2 - (0.092 * len(lab) + 0.36) / 2, CT + 0.2, lab, fill=WHITE, bold=False)
    prod(sl, im, x + w / 2, CT + 1.55, bw, bh)
for (x, w), (im, lab, bw, bh) in zip(r2, [("fwr-ax3000-sm-1", "Wi-Fi 6 Router", 1.45, 1.1), ("fmr-ax3000-sm-1", "5G Router", 0.8, 1.45), ("fmr-ax3000-sa-1", "4G Router", 1.45, 1.1), ("fmf-ax150-hz-1", "4G MiFi", 0.75, 1.15)]):
    pill(sl, x + w / 2 - (0.092 * len(lab) + 0.36) / 2, CT + 2.45, lab, fill=WHITE, bold=False)
    prod(sl, im, x + w / 2, CT + 3.65, bw, bh)

# ================= 5. WHY FOREDGE =================
sl = new("The six selling points. Wi-Fi 7 is the headline; the real differentiator is breadth: one mesh standard, mobility, low power, all from the manufacturer.")
header(sl, "Why Foredge wireless", "Six reasons customers choose Foredge")
usps = [("wifi", "Wi-Fi 7 available today", "MLO, 4K-QAM and 160 MHz on two BE5100 models"),
        ("zap", "Multi-gig 2.5G WAN", "No gigabit bottleneck on fast fibre plans"),
        ("network", "One EasyMesh family", "Every router meshes, up to 6 units, 3 levels"),
        ("antenna", "+3 dBi stronger signal", "4+1 antenna design with 5 dBi antennas"),
        ("radio-tower", "Any internet source", "Fibre, a 4G / 5G Nano-SIM, or the pocket MiFi"),
        ("leaf", "Efficient and compact", "11 to 13.2 W, tower or 40 mm low-profile body")]
LW = 6.6
for i, (ic, h, d) in enumerate(usps):
    y = CT + i * 0.74
    icon(sl, ic, M + 0.22, y + 0.3, 0.44)
    h3(sl, M + 0.65, y, LW - 0.65, h)
    body(sl, M + 0.65, y + 0.32, LW - 0.65, 0.3, d, color=SLATE)
rx = M + LW + G; rw = X1 - rx
(ax, aw), (bx, bw_) = cols(2, rx, X1)
card(sl, ax, CT, aw, 1.3, "blue", "WI-FI 7 SPEED", "5011", "Mbps aggregate")
card(sl, bx, CT, bw_, 1.3, "black", "EASYMESH", "1+5", "units, 3 levels")
panel(sl, rx, CT + 1.3 + G, rw, CB - CT - 1.3 - G)
for (x, w), (im, bw2, bh2) in zip(cols(3, rx + 0.2, X1 - 0.2, 0.2), [("fme-be5100-hm-1", 1.0, 1.9), ("fwr-ax3000-sm-1", 1.5, 1.2), ("fmf-ax150-hz-1", 0.75, 1.1)]):
    prod(sl, im, x + w / 2, CT + 1.6 + (CB - CT - 1.6) / 2, bw2, bh2)

# ================= 6. KEY TECHNOLOGY =================
sl = new("Translate specs into benefits. Customers do not buy 4K-QAM; they buy smoother video calls and fewer buffering complaints.")
header(sl, "Built for the Wi-Fi 7 era", "Homes and small offices run dozens of devices at once. Three technologies define the experience.")
tc = cols(3)
heads = [("Wi-Fi 7 speed", "MLO joins 2.4 and 5 GHz into one link; 4K-QAM packs 20% more data than Wi-Fi 6.", ["MLO", "4K-QAM", "160 MHz"]),
         ("EasyMesh coverage", "Up to 6 units, 3 levels deep, one Wi-Fi name across every Foredge router.", ["1+5 units", "3 levels"]),
         ("Fibre or SIM", "FMR routers take fibre or a 4G / 5G Nano-SIM; the MiFi fits in a pocket.", ["5G NR", "4G LTE", "Nano-SIM"])]
VY, VH = 3.45, 2.65
for (x, w), (h, d, pills) in zip(tc, heads):
    h2(sl, x, CT, w, h)
    body(sl, x, CT + 0.45, w, 0.65, d)
    panel(sl, x, VY, w, VH)
    px_ = x + 0.2
    for t in pills:
        px_ += pill(sl, px_, CB - 0.5, t, fill=WHITE) + 0.1
(x, w) = tc[0]; prod(sl, "fwr-be5100-sm-1", x + w / 2, VY + 1.05, 2.4, 1.5)
(x, w) = tc[2]; prod(sl, "fmr-ax3000-sm-2", x + w / 2 - 0.55, VY + 1.05, 0.9, 1.55); prod(sl, "fmf-ax150-hz-3", x + w / 2 + 0.75, VY + 1.25, 1.05, 0.95)
(x, w) = tc[1]; mx = x + w / 2
img(sl, pimg("fme-be5100-hm-1"), mx, VY + 0.5, 0.35, 0.62)
for nx in [mx - 1.1, mx, mx + 1.1]:
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(mx), Inches(VY + 0.85), Inches(nx), Inches(VY + 1.3))
    c.line.color.rgb = rgb(BLUE); c.line.width = Pt(1.25)
    img(sl, pimg("fme-be5100-hm-1"), nx, VY + 1.62, 0.33, 0.6)

# ================= 7. SPEED =================
sl = new("Use the +68% headline when upselling from Wi-Fi 6 to Wi-Fi 7. The 2.5G WAN matters for customers on, or moving to, multi-gig fibre.")
header(sl, "Wi-Fi 7 delivers 68% more wireless capacity", "Maximum aggregate Wi-Fi speed by model, Mbps")
cd = CategoryChartData()
order = [("FMF-AX150-HZ", 287), ("FMR-AX3000-SA", 2976), ("FMR-AX3000-SM", 2976), ("FWR-AX3000-SM", 2976), ("FME-AX3000-HM", 2976), ("FWR-BE5100-SM", 5011), ("FME-BE5100-HM", 5011)]
cd.categories = [o[0] for o in order]; cd.add_series("Max Wi-Fi speed (Mbps)", [o[1] for o in order])
CWID = 7.9
gf = sl.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(M), Inches(CT), Inches(CWID), Inches(CB - CT), cd)
ch = gf.chart; ch.has_legend = False; ch.has_title = False
ch.font.size = Pt(BODYPT); ch.font.name = FONT; ch.font.color.rgb = rgb(INK)
pl = ch.plots[0]; pl.gap_width = 60; pl.has_data_labels = True
dl = pl.data_labels; dl.number_format = '#,##0" Mbps"'; dl.number_format_is_linked = False
dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(BODYPT); dl.font.bold = True; dl.font.color.rgb = rgb(INK)
ser = pl.series[0]
for i, (n_, v) in enumerate(order):
    pt = ser.points[i]; pt.format.fill.solid()
    pt.format.fill.fore_color.rgb = rgb(BLUE2 if v > 3000 else ("9EC6F7" if v > 1000 else "CFE0F7"))
va = ch.value_axis; va.maximum_scale = 6500; va.minimum_scale = 0; va.has_major_gridlines = False; va.visible = False
ca = ch.category_axis; ca.format.line.color.rgb = rgb(LINE); ca.tick_labels.font.size = Pt(BODYPT)
rx = M + CWID + G; rw = X1 - rx; chh = (CB - CT - 2 * G) / 3
for j, (k, l, v, u) in enumerate([("grey", "WI-FI 6 AX3000", "2976", "Mbps"), ("blue", "WI-FI 7 BE5100", "5011", "Mbps"), ("green", "CAPACITY GAIN", "+68%", "Wi-Fi 7 vs Wi-Fi 6")]):
    card(sl, rx, CT + j * (chh + G), rw, chh, k, l, v, u)

# ================= PRODUCTS =================
pnotes = {
 "fme-be5100-hm": "Hero product. Wi-Fi 7 plus mesh in one tower. Sell in 2- or 3-packs for large homes. Ask: how many floors, how many rooms with weak signal?",
 "fwr-be5100-sm": "Performance router for gamers, streamers and home offices. Upsell an FME mesh unit later for coverage.",
 "fme-ax3000-hm": "Value mesh. Same tower and 6-unit EasyMesh as the Wi-Fi 7 model, at Wi-Fi 6 price. The +3 dBi antenna story is the hook.",
 "fwr-ax3000-sm": "Volume product. Easy setup and cloud management suit ISPs and installers; security features reassure families.",
 "fmr-ax3000-sm": "Two products in one: a Wi-Fi 6 router on the Gigabit WAN port and a 5G CPE with a Nano-SIM. Sell it where fibre is coming later or patchy: set up on 5G today, keep the same router when the line arrives.",
 "fmr-ax3000-sa": "The 4G version of the 2-in-1 router: Gigabit WAN for fibre or cable, Nano-SIM 4G LTE where there is no line. Cost-effective choice for rural homes, shops and temporary sites.",
 "fmf-ax150-hz": "Add-on sale. Pair with any router for travel and backup internet; sell to field teams and event organisers.",
}
PW = 6.9
for key in ORDER:
    d = P[key]; ims = IMGS[key]
    sl = new(pnotes[key] + " Specs: " + "; ".join(d["spec"]))
    header(sl, d["name"], d["code"] + "  ·  " + d["hook"])
    panel(sl, M, CT, PW, CB - CT)
    extra = ims[1:]
    iy = CT + 1.3
    if len(extra) == 1:
        prod(sl, ims[0], M + 2.1, iy, 2.6, 2.0)
        prod(sl, extra[0], M + 4.7, iy, 1.5, 1.8)
        vline(sl, M + 5.75, iy - 0.75, 1.5); cap(sl, M + 5.9, iy - 0.75, 0.9, "Rear view", color=BLUE2, bold=False)
    else:
        prod(sl, ims[0], M + 1.5, iy, 1.4, 2.0)
        for j, im in enumerate(extra):
            prod(sl, im, M + 3.35 + j * 1.85, iy, 1.4, 1.6)
            cap(sl, M + 2.85 + j * 1.85, CT + 0.2, 1.0, VIEW[im], color=BLUE2, bold=False, align=PP_ALIGN.CENTER)
    h2(sl, M + 0.35, CT + 2.75, PW - 0.7, d["code"] + "  ·  " + d["series"])
    chev_list(sl, M + 0.35, CT + 3.25, PW - 0.7, d["spec"])
    rx = M + PW + G; rw = X1 - rx
    for (x, w), (kind, lab, val, unit) in zip(cols(3, rx, X1, 0.2), d["cards"]):
        card(sl, x, CT, w, 1.3, kind, lab, val, unit)
    h3(sl, rx, CT + 1.6, rw, "Highlights")
    for j, t in enumerate(d["feats"]):
        check_row(sl, rx, CT + 2.0 + j * 0.44, rw, t)
    rrect(sl, rx, CB - 0.5, rw, 0.5, CHIP, r=0.3)
    text(sl, rx + 0.2, CB - 0.5, rw - 0.4, 0.5, [[("Best for  ", {"bold": True, "color": NAVY}), (d["best"], {"color": INK})]], size=BODYPT, anchor=MSO_ANCHOR.MIDDLE)

# ================= MESH TOPOLOGY =================
sl = new("Mesh is the upsell engine. Every router sale can become a 2- or 3-unit sale. The main unit can be any FWR, FME or FMR model (FMR adds 4G / 5G); FME towers make the best satellites.")
header(sl, "EasyMesh: start with one, grow to six", "One main unit, up to 5 mesh units, up to 3 cascade levels")
DW = 7.0; dx1 = M + DW; dcx = M + DW / 2
panel(sl, M, CT, DW, CB - CT)
def band(y, h, lab, x0, x1, main=False):
    rrect(sl, x0, y, x1 - x0, h, CHIP if main else WHITE, r=0.15, line=None if main else "BFD8FA", lw=0.75)
    cap(sl, x0 + 0.15, y + 0.06, 1.5, lab, color=BLUE2)
def ln(x1, y1, x2, y2):
    c = sl.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    c.line.color.rgb = rgb(BLUE); c.line.width = Pt(1.25)
pw_ = pill(sl, dcx - 0.85, CT + 0.15, "Fibre, cable or SIM", fill=WHITE)
bx0, bx1 = M + 0.3, dx1 - 0.3
Y = [CT + 0.7, CT + 1.75, CT + 2.65, CT + 3.55]; Hh = [0.85, 0.75, 0.75, 0.75]
band(Y[0], Hh[0], "Main unit", dcx - 1.5, dcx + 1.5, True)
for i, lab in enumerate(["Level 1", "Level 2", "Level 3"], 1): band(Y[i], Hh[i], lab, bx0, bx1)
lx, rx_ = dcx - 1.6, dcx + 1.6
ln(dcx, CT + 0.49, dcx, Y[0])
ln(dcx, Y[0] + Hh[0], lx, Y[1] + 0.12); ln(dcx, Y[0] + Hh[0], rx_, Y[1] + 0.12)
ln(lx, Y[1] + Hh[1] - 0.1, lx, Y[2] + 0.1); ln(rx_, Y[1] + Hh[1] - 0.1, rx_, Y[2] + 0.1); ln(rx_, Y[2] + Hh[2] - 0.1, rx_, Y[3] + 0.1)
img(sl, pimg("fme-be5100-hm-1"), dcx - 0.45, Y[0] + 0.45, 0.4, 0.66)
img(sl, pimg("fwr-be5100-sm-1"), dcx + 0.45, Y[0] + 0.47, 0.8, 0.55)
for x, i in [(lx, 1), (rx_, 1), (lx, 2), (rx_, 2), (rx_, 3)]:
    img(sl, pimg("fme-be5100-hm-1"), x, Y[i] + Hh[i] / 2, 0.33, 0.58)
sx = dx1 + G + 0.2; sw = X1 - sx
steps = [("Connect the main unit", "Any FWR, FME or FMR router, on fibre, cable or a 4G / 5G SIM."),
         ("Add up to 5 mesh units", "FME-BE5100-HM or FME-AX3000-HM, up to 3 levels deep."),
         ("One network, every room", "A single Wi-Fi name across floors, wings and offices.")]
for i, (h, b) in enumerate(steps):
    y = CT + i * 1.45
    oval(sl, sx + 0.22, y + 0.22, 0.44, 0.44, fill=BLUE2)
    text(sl, sx, y, 0.44, 0.44, str(i + 1), size=H3, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    h2(sl, sx + 0.65, y + 0.04, sw - 0.65, h)
    body(sl, sx + 0.65, y + 0.5, sw - 0.65, 0.65, b)

# ================= SOLUTIONS =================
def scenarios(t, sub, items, notes):
    sl = new(notes)
    header(sl, t, sub)
    for (x, w), (ic, scen, pain, model, im, why) in zip(cols(4), items):
        PH = 1.95
        panel(sl, x, CT, w, PH)
        if isinstance(im, list):
            prod(sl, im[0], x + w * 0.34, CT + 1.15, w * 0.38, 1.25)
            prod(sl, im[1], x + w * 0.7, CT + 1.2, w * 0.42, 1.1)
        else:
            prod(sl, im, x + w / 2, CT + 1.15, w * 0.6, 1.25)
        pw2 = 0.092 * len(scen) + 0.75
        s = rrect(sl, x + 0.15, CT + 0.15, pw2, 0.34, WHITE, r=0.5); shadow(s, blur=0.1, dist=0.03, alpha=0.15)
        icon(sl, ic, x + 0.36, CT + 0.32, 0.2)
        text(sl, x + 0.54, CT + 0.15, pw2 - 0.6, 0.34, scen, size=CAP, bold=True, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
        body(sl, x, CT + PH + 0.2, w, 0.62, pain, color=SLATE, italic=True)
        cap(sl, x, CT + PH + 0.9, w, "RECOMMENDED")
        h3(sl, x, CT + PH + 1.15, w, model, color=BLUE2)
        chev_list(sl, x, CT + PH + 1.52, w, why)

scenarios("Home solutions", "Match the household to the right setup",
  [("house", "Apartment", "“I need Wi-Fi that works everywhere.”", "FWR-AX3000-SM", "fwr-ax3000-sm-2",
    ["Wi-Fi 6, 160 MHz", "Quick setup wizard", "Parental controls"]),
   ("building-2", "Large home", "“Upstairs bedrooms have no signal.”", "FME-BE5100-HM x 2-3", ["fme-be5100-hm-1", "fme-be5100-hm-2"],
    ["Wi-Fi 7 mesh, 3 levels", "2.5G WAN for fibre", "One Wi-Fi name"]),
   ("gamepad-2", "Gamer", "“Lag ruins my matches and movies.”", "FWR-BE5100-SM", "fwr-be5100-sm-2",
    ["MLO low latency", "4K-QAM, 160 MHz", "2.5G WAN for fibre"]),
   ("radio-tower", "No fibre yet", "“There is no fixed line where I live.”", "FMR-AX3000-SM / SA", ["fmr-ax3000-sm-1", "fmr-ax3000-sa-1"],
    ["5G or 4G Nano-SIM", "Same router on fibre later", "Extend with FME mesh"])],
  "Walk the customer through their situation and land on one recommendation. Mesh packs raise basket size in large homes.")

scenarios("Office & business solutions", "Small offices to field teams. For full floors, add Foredge Wi-Fi 7 ceiling APs.",
  [("store", "Retail & SMB", "“Wi-Fi for staff, guests and POS.”", "FME-AX3000-HM mesh", "fme-ax3000-hm-1",
    ["3 GbE LAN ports", "Mesh up to 6 units", "+3 dBi signal boost"]),
   ("briefcase", "Multi-room office", "“Meeting rooms keep dropping calls.”", "FME-BE5100-HM mesh", ["fme-be5100-hm-1", "fwr-be5100-sm-1"],
    ["Wi-Fi 7 MLO for calls", "2.5G WAN for fibre", "3-level cascading"]),
   ("map-pin", "Branch site", "“The new site has no fibre yet.”", "FMR-AX3000-SM (5G)", "fmr-ax3000-sm-1",
    ["Live on day one with 5G", "PPTP / L2TP VPN to HQ", "Gigabit WAN for fibre later"]),
   ("plane", "Field teams", "“We work from vans and pop-ups.”", "FMF-AX150-HZ", ["fmf-ax150-hz-3", "fmf-ax150-hz-2"],
    ["16 users per hotspot", "3000 mAh battery", "Status on screen"])],
  "For business buyers lead with uptime and day-one connectivity. Mention ceiling APs (W818AP, W718AP) from the wider Foredge range for larger floors.")

# ================= SPEC TABLE =================
sl = new("Reference table for partners and pre-sales. All figures from Foredge product pages. Green cells mark the strongest value in each column.")
header(sl, "Wireless specifications at a glance", "Seven products, side by side", tag="Quick Reference")
hdr = ["Model", "Category", "Wi-Fi", "Max Wi-Fi", "Internet / WAN", "LAN", "Mesh", "Power"]
data = [["FME-BE5100-HM", "Mesh router", "Wi-Fi 7", "5011 Mbps", "2.5G WAN", "3x GbE", "EasyMesh 1+5", "13.2 W"],
        ["FWR-BE5100-SM", "Router", "Wi-Fi 7", "5011 Mbps", "2.5G WAN", "3x GbE", "EasyMesh", "13.2 W"],
        ["FME-AX3000-HM", "Mesh router", "Wi-Fi 6", "2976 Mbps", "GbE WAN", "3x GbE", "EasyMesh 1+5", "12 W"],
        ["FWR-AX3000-SM", "Router", "Wi-Fi 6", "2976 Mbps", "GbE WAN", "3x GbE", "EasyMesh", "12 W"],
        ["FMR-AX3000-SM", "Router + 5G", "Wi-Fi 6", "2976 Mbps", "GbE WAN or 5G SIM", "3x GbE", "EasyMesh", "11 W"],
        ["FMR-AX3000-SA", "Router + 4G", "Wi-Fi 6", "2976 Mbps", "GbE WAN or 4G SIM", "3x GbE", "EasyMesh", "11 W"],
        ["FMF-AX150-HZ", "4G MiFi", "Wi-Fi 6", "287 Mbps", "4G LTE SIM", "—", "16 clients", "3000 mAh"]]
colw = [2.05, 1.5, 1.05, 1.45, 1.95, 1.05, 1.75]; colw.append(CW - sum(colw))
RH0, RH = 0.6, (CB - CT - 0.6) / len(data)
hdr_bg = rrect(sl, M, CT, CW, RH0, BLUE, r=0.25); gradient(hdr_bg, [(0, "2F8DF8", None), (100, BLUE, None)], angle=0)
tbl = sl.shapes.add_table(len(data) + 1, len(hdr), Inches(M), Inches(CT), Inches(CW), Inches(RH0 + RH * len(data))).table
for j, w in enumerate(colw): tbl.columns[j].width = Inches(w)
best = {(0, 3), (1, 3), (0, 4), (1, 4), (4, 4), (0, 6), (2, 6)}
for r_ in range(len(data) + 1):
    tbl.rows[r_].height = Inches(RH0 if r_ == 0 else RH)
    for c_ in range(len(hdr)):
        cell = tbl.cell(r_, c_)
        val = hdr[c_] if r_ == 0 else data[r_ - 1][c_]
        if r_ == 0: cell.fill.background()
        else:
            cell.fill.solid()
            cell.fill.fore_color.rgb = rgb(GREENBG if (r_ - 1, c_) in best else (ROW if r_ % 2 == 1 else WHITE))
        cell.margin_left = cell.margin_right = Inches(0.15); cell.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = cell.text_frame.paragraphs[0]; p.text = ""
        run = p.add_run(); run.text = val; f = run.font
        f.size = Pt(BODYPT); f.name = FONT; f.bold = r_ == 0 or c_ == 0
        f.color.rgb = rgb(WHITE if r_ == 0 else (GREEN if (r_ - 1, c_) in best else INK))
tblpr = tbl._tbl.tblPr; tblpr.set("firstRow", "1"); tblpr.set("bandRow", "0")

# ================= SELECTOR =================
sl = new("A quick qualifying tool for the sales team: listen for the customer's words and map them to one product.")
header(sl, "Customer says, you recommend", "Listen for the need, recommend one product", tag="Sales Playbook")
C1, C2, C3 = M + 0.3, M + 5.9, M + 9.2
hb = rrect(sl, M, CT, CW, 0.55, BLUE, r=0.25); gradient(hb, [(0, "2F8DF8", None), (100, BLUE, None)], angle=0)
for t, x in [("If the customer says", C1), ("Recommend", C2), ("Why it wins", C3)]:
    text(sl, x, CT, min(3.3, X1 - x), 0.55, t, size=BODYPT, bold=True, color=WHITE, anchor=MSO_ANCHOR.MIDDLE)
rows = [("“My Wi-Fi doesn't reach the bedrooms.”", "FME-BE5100-HM", "Wi-Fi 7 mesh, up to 6 units", "fme-be5100-hm-1"),
        ("“I want the fastest Wi-Fi for gaming.”", "FWR-BE5100-SM", "Wi-Fi 7, MLO, 2.5G WAN", "fwr-be5100-sm-1"),
        ("“I need reliable, affordable Wi-Fi.”", "FWR-AX3000-SM", "Wi-Fi 6, cloud-ready, secure", "fwr-ax3000-sm-1"),
        ("“I want mesh on a tight budget.”", "FME-AX3000-HM", "Wi-Fi 6 mesh, +3 dBi signal", "fme-ax3000-hm-1"),
        ("“There's no fibre at my home or site.”", "FMR-AX3000-SM / SA", "Wi-Fi 6 router + 5G / 4G SIM", "fmr-ax3000-sa-1"),
        ("“I need internet on the road.”", "FMF-AX150-HZ", "Pocket 4G MiFi, 16 users", "fmf-ax150-hz-1")]
rh = (CB - CT - 0.55 - 0.05) / len(rows)
for i, (q, m, why, im) in enumerate(rows):
    y = CT + 0.6 + i * rh
    if i % 2 == 1: rect(sl, M, y, CW, rh, ROW)
    body(sl, C1, y, C2 - C1 - 0.9, rh, q, anchor=MSO_ANCHOR.MIDDLE)
    img(sl, pimg(im), C2 - 0.45, y + rh / 2, 0.6, rh - 0.2)
    text(sl, C2, y, C3 - C2 - 0.2, rh, m, size=BODYPT, bold=True, color=BLUE2, anchor=MSO_ANCHOR.MIDDLE)
    body(sl, C3, y, X1 - C3, rh, why, anchor=MSO_ANCHOR.MIDDLE)

# ================= ODM OPPORTUNITIES =================
sl = new("ODM is a second revenue line: partners sell Foredge-built routers and MiFi under their own brand. Facts from foredgetech.com/oem-odm. Qualify with three questions: target spec, volume, timeline.")
header(sl, "ODM opportunities", "Your brand, our factory floor: private-label Wi-Fi routers and MiFi built to your spec", tag="OEM / ODM")
LW = 6.3
opps = [("radio-tower", "ISPs and telcos", "Branded Wi-Fi 7 / 6 routers for broadband plans"),
        ("store", "Distributors and retailers", "Private-label routers and MiFi under your own brand"),
        ("briefcase", "Solution integrators", "Spec-tuned units for hospitality and SMB projects")]
for i, (ic, h, d) in enumerate(opps):
    y = CT + i * 0.95
    rrect(sl, M, y, 0.56, 0.56, CHIP, r=0.25); icon(sl, ic, M + 0.28, y + 0.28, 0.3)
    h3(sl, M + 0.8, y, LW - 0.8, h)
    body(sl, M + 0.8, y + 0.32, LW - 0.8, 0.3, d, color=SLATE)
for (x, w), (k, l, v, u) in zip(cols(3, M, M + LW, 0.2), [("blue", "MOQ FROM", "500", "units"), ("black", "LEAD TIME", "6–8", "weeks"), ("navy", "CAPACITY", "2M", "units per year")]):
    card(sl, x, CB - 1.3, w, 1.3, k, l, v, u)
rx = M + LW + G; rw = X1 - rx
(gx1, gw), (gx2, _) = cols(2, rx, X1, 0.2)
gh = (CB - CT - 0.2) / 2
photo(sl, "smt-placement", gx1, CT, gw, gh, "SMT placement")
photo(sl, "production-line", gx2, CT, gw, gh, "Production line")
photo(sl, "assembly-testing-atp", gx1, CT + gh + 0.2, gw, gh, "Assembly & testing")
photo(sl, "quality-testing", gx2, CT + gh + 0.2, gw, gh, "Quality testing")

# ================= ODM PROCESS =================
sl = new("Walk partners through the program so they know what to expect: DFM, gated validation, certified mass production, then shipping under their brand.")
header(sl, "ODM: from spec to shelf", "180,000 sq ft facility, 3 SMT lines, a dedicated NPI engineer per program", tag="OEM / ODM")
steps = [("Share your spec", "Target spec, volume and timeline"),
         ("DFM review", "Design-for-manufacturing sign-off"),
         ("EVT / DVT / PVT", "Gated validation with your NPI engineer"),
         ("Mass production", "3 SMT lines, certified processes"),
         ("Ship your brand", "6–8 weeks after PO and DFM sign-off")]
sc = cols(5)
hline(sl, sc[0][0] + 0.25, CT + 0.25, sc[-1][0] - sc[0][0], color=BLUE, t=0.02)
for i, ((x, w), (h, d)) in enumerate(zip(sc, steps)):
    oval(sl, x + 0.25, CT + 0.25, 0.5, 0.5, fill=BLUE2)
    text(sl, x, CT, 0.5, 0.5, str(i + 1), size=H3, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    h3(sl, x, CT + 0.7, w, h)
    body(sl, x, CT + 1.05, w - 0.1, 0.62, d, color=SLATE)
h2(sl, M, CT + 1.95, 6, "Built-in assurances")
for (x, w), (ic, h, d) in zip(cols(3), [("shield-check", "IP protection", "NDA-first engagement, segregated tooling per client, no shared design reuse."),
                                        ("award", "Certifications", "ISO 9001, ISO 14001, CE, FCC and RoHS documentation, transferable to your brand."),
                                        ("factory", "Proven programs", "12 own-brand switch and optics programs shipped across 3 regions since 2021.")]):
    y = CT + 2.5
    panel(sl, x, y, w, CB - y)
    rrect(sl, x + 0.3, y + 0.3, 0.56, 0.56, WHITE, r=0.25); icon(sl, ic, x + 0.58, y + 0.58, 0.3)
    h3(sl, x + 1.05, y + 0.43, w - 1.3, h)
    body(sl, x + 0.3, y + 1.05, w - 0.6, 0.9, d)

# ================= CLOSE =================
sl = new("Close with one manufacturer for every connection, then the call to action: request a quote, find a partner or start an ODM enquiry.")
header(sl, "One manufacturer for every connection", "The right fit for homes, small businesses and sites without fibre")
blocks = [("Homes", "Wi-Fi 7 or Wi-Fi 6 mesh in packs", ["FME-BE5100-HM Wi-Fi 7 mesh", "FME-AX3000-HM Wi-Fi 6 mesh", "FWR routers for smaller homes"], True),
          ("Small business", "Routers with business features", ["VPN, cloud and web management", "3x GbE LAN for wired devices", "Wi-Fi 7 ceiling APs for floors"], False),
          ("No fibre or on the move", "SIM-powered Wi-Fi", ["FMR-AX3000-SM router + 5G", "FMR-AX3000-SA router + 4G", "FMF-AX150-HZ pocket MiFi"], False)]
BH = 2.3
for (x, w), (h, s, items, hi) in zip(cols(3), blocks):
    b = rrect(sl, x, CT, w, BH, PANEL, r=0.08)
    if hi: gradient(b, [(0, "2F8DF8", None), (100, "1D63D6", None)], angle=45)
    else: gradient(b, [(0, PANEL, None), (100, "F5FAFF", None)], angle=90)
    h2(sl, x + 0.3, CT + 0.25, w - 0.6, h, color=WHITE if hi else BLUE2)
    body(sl, x + 0.3, CT + 0.68, w - 0.6, 0.3, s, color="DCE8FB" if hi else SLATE)
    tb = chev_list(sl, x + 0.3, CT + 1.1, w - 0.6, items, color=WHITE if hi else INK)
    if hi:
        for p in tb.text_frame.paragraphs:
            for r in p.runs: r.font.color.rgb = rgb(WHITE)
iy = CT + BH + 0.4
h2(sl, M, iy, 6, "Key business impact")
for (x, w), t in zip(cols(3), ["Bigger baskets with mesh packs", "Sites live on day one with 4G / 5G", "ODM: your brand, our factory"]):
    check_row(sl, x, iy + 0.5, w, t)
by_ = CB - 0.5
for i, (ic, t) in enumerate([("file-text", "Request a quote"), ("handshake", "Find a partner"), ("factory", "Start an ODM enquiry")]):
    x = M + i * (2.7 + G)
    rrect(sl, x, by_, 2.7, 0.5, BLUE2 if i == 0 else WHITE, r=0.5, line=None if i == 0 else BLUE2, lw=1.25)
    icon(sl, ic, x + 0.35, by_ + 0.25, 0.24, "white" if i == 0 else "blue")
    text(sl, x + 0.6, by_, 2.0, 0.5, t, size=BODYPT, bold=True, color=WHITE if i == 0 else BLUE2, anchor=MSO_ANCHOR.MIDDLE)

save(OUT, "Foredge Wi-Fi Routers and MiFi Introduction")
