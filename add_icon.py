"""Add a Lucide icon to assets/icons in the four deck colours (blue, white, navy, green).

Usage:  python add_icon.py <lucide-name> [<lucide-name> ...]     e.g.  python add_icon.py rocket shield
Needs macOS (qlmanage renders the SVG) and network access to cdn.jsdelivr.net.
"""
import os, sys, subprocess, tempfile, urllib.request
from PIL import Image, ImageOps

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.join(HERE, "assets", "icons"); SVGS = os.path.join(HERE, "assets", "icons-svg")
COLOURS = {"blue": (31, 135, 246), "white": (255, 255, 255), "navy": (11, 63, 191), "green": (46, 160, 90)}
VERSION = "0.460.0"

for name in sys.argv[1:]:
    url = f"https://cdn.jsdelivr.net/npm/lucide-static@{VERSION}/icons/{name}.svg"
    svg = urllib.request.urlopen(url, timeout=20).read().decode()
    open(os.path.join(SVGS, name + ".svg"), "w").write(svg)
    svg = (svg.replace("currentColor", "#2767C1").replace('stroke-width="2"', 'stroke-width="1.75"')
              .replace('width="24"', 'width="512"').replace('height="24"', 'height="512"'))
    tmp = tempfile.mkdtemp()
    src = os.path.join(tmp, name + ".svg"); open(src, "w").write(svg)
    subprocess.run(["qlmanage", "-t", "-s", "512", "-o", tmp, src], check=True, capture_output=True)
    g = ImageOps.grayscale(Image.open(src + ".png").convert("RGB"))
    alpha = g.point(lambda v: max(0, min(255, int((255 - v) * 255 / 145))))
    for cname, rgbv in COLOURS.items():
        im = Image.new("RGBA", alpha.size, rgbv + (0,)); im.putalpha(alpha)
        im.save(os.path.join(OUT, f"{name}_{cname}.png"))
    print("added", name)
