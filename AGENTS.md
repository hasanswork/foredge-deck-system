# Instructions for AI agents: building Foredge decks

You are making a PowerPoint deck for Foredge (foredgetech.com), an ICT network-equipment manufacturer. The topic can be anything: data center, enterprise, wireless, optics, servers, company, partners or ODM. Follow this design system exactly. These rules and `BRAND_BOOK.md` override your own design defaults.

## 1. Build with the pattern library

```bash
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt    # once, in this folder
.venv/bin/python my_deck.py out.pptx
```

```python
import sys; sys.path.insert(0, "/absolute/path/to/Foredge-Deck-System")
from foredge_patterns import *          # also imports every foredge_deck component and token

cover(["Data Center", "Switching", "Introduction"], ["Full-stack. AI-ready.", "From data center to edge"],
      tiles=[("path/to/switch.png", "Spine-leaf switches"), (None, "Servers")])
agenda([("Who we are", "Company and credentials"), ("Portfolio", "Product families")])
features("Why Foredge", "Six reasons customers choose us",
         [("factory", "Own manufacturing", "SMT lines, NPI and certified production"), ...])
spotlight("S6700-32QF 100G switch", "S6700-32QF  ·  Leaf or spine for 100G fabrics", ["path/main.png", "path/rear.png"],
          "S6700-32QF  ·  100G Leaf / Spine", ["32x 100G QSFP28 + 2x 10G", "6.4 Tbps switching", "SONiC, no licence fees"],
          [("blue", "PORTS", "32", "x 100G"), ("black", "CAPACITY", "6.4", "Tbps"), ("navy", "NOS", "SONiC", "open")],
          ["Benefit one", "Benefit two", "Benefit three", "Benefit four"], "Data center leaf and spine")
closing("One manufacturer for the full stack", "...", blocks, impacts)
save(OUT, "Deck title")
```

These 15 patterns cover almost every slide; see the table in `BRAND_BOOK.md` §7:
`cover`, `agenda`, `section`, `timeline`, `positioning`, `features`, `stats`, `spotlight`, `columns`, `bar_chart`, `table`, `selector`, `process`, `proof`, `closing`.

- **Images:** pass a file path, a product key from `assets/products`, or `None` for a labelled placeholder.
- **Reference:** `examples/template.py` builds one slide of each pattern (`examples/Foredge_Deck_Template.pptx`).
- **Custom layouts:** for a layout that isn't a pattern, compose it from the components in `foredge_deck.py` (`new`, `header`, `panel`, `card`, `h2`, `h3`, `body`, `chev_list`, `check_row`, `pill`, `icon`, `picture`, `fill_photo`, `cols`) inside the frame (content y 2.3–6.7 in, x 0.6–12.733 in).
- **Without Python:** build the deck in your own tool using the exact values below and in `tokens/tokens.json`.

## 2. Non-negotiable rules

**Slide:** 16:9, 13.333 × 7.5 in. Background is a vertical gradient: #EAF2FF at the top, #F6FAFF at 55%, #FFFFFF at the bottom. No dark slides.

**Font:** Arial only. Use exactly seven sizes: 12, 14, 16, 20, 28, 36, 44 pt. Never go below 12. Body text is 14.

**Colours:**
- Titles: black #000000.
- Body: #111827.
- Secondary text: #374151.
- Accent: #267CE1.
- Bars: #1F87F6.
- Navy: #0B3FBF and #0A2A7A.
- Chips: #D3E5FD.
- Green #2E9F5A only for gains or best values.

**Grid:**
- Margins 0.6 in. Gaps 0.3 in.
- Logo at (0.6, 0.45) in, 0.34 in tall.
- Title at y 0.92 in, 36 pt bold black.
- Subtitle at y 1.66 in, 16 pt.
- Content from y 2.3 in to 6.7 in.
- Footer bottom-right: globe icon plus www.foredgetech.com.

**Components:**
- Stat cards: 1.3 in tall, in the order blue, black, navy.
- Images sit on light-blue panels; cut-outs get a blue floor glow.
- Lists use a "›" marker; highlights use a check-circle icon.
- Tags, captions and buttons are pill-shaped.

**Copy:**
- One message per slide. The title states the point, in 44 characters or fewer; the library prints a warning if it's longer.
- Sentence case. UPPERCASE only for card labels and column captions.

**Facts:**
- Use only Foredge sources: product pages, datasheets at `db.foredgetech.com/downloads/<model>.pdf`, and Foredge decks. Check every model's page before describing it.
- Never invent specs, prices, customers or certifications.
- Sources still conflict on these company figures; ask the user which to use:
  - factory: 10,000 m² vs 180,000 sq ft;
  - patents: 200+ vs 400+;
  - countries: 50+ vs 100+.

## 3. Assets

| Path | What |
|---|---|
| `assets/logo/logo.png`, `logo_white.png` | Logo. The white version is for blue or navy grounds only. Never redraw or recolour it. |
| `assets/certs.png` | Certifications strip (ISO9001 to CQC) |
| `assets/icons/<lucide-name>_<blue\|white\|navy\|green>.png` | 72 icons; add more with `add_icon.py` (macOS) |
| `assets/factory/*.jpg` | Factory photos for manufacturing and ODM slides |
| `assets/products/*.png` | Product cut-outs (currently the wireless line). Add new products as transparent PNGs cropped to their edges. |

## 4. QA before you hand the deck over

1. The build printed no WARNING lines.
2. Every run is Arial, at one of 12, 14, 16, 20, 28, 36 or 44 pt.
3. On content slides, nothing crosses x = 0.6 in or x = 12.733 in.
4. Every slide title sits at (0.6, 0.92) in.
5. No placeholder text or placeholder images are left.
6. Render the slides and check that no text overflows and nothing overlaps.
7. Every product fact matches its Foredge product page.
