---
name: foredge-deck
description: Build any Foredge (foredgetech.com) PowerPoint deck in the house design system — data center, enterprise, wireless, optics, servers, company, partner, ODM or event decks. Light blue-to-white slides, Foredge logo, black Arial titles, royal-blue accents, 15 ready-made slide patterns. Use whenever the user asks for a Foredge presentation, deck, slides or "a ppt".
---

# Foredge deck system (universal)

Every Foredge deck is built with this folder's Python library, on any topic. The rules are in `BRAND_BOOK.md`; the agent workflow and QA checklist are in `AGENTS.md`. Read both before building.

## Run

Work in the folder that contains this SKILL.md (call it `$FD`).

```bash
cd "$FD" && [ -d .venv ] || (python3 -m venv .venv && .venv/bin/pip install -r requirements.txt)
"$FD/.venv/bin/python" my_deck.py out.pptx
```

```python
import sys; sys.path.insert(0, "<$FD>")
from foredge_patterns import *       # patterns + all tokens and components
...
save(OUT, "Deck title")
```

## Patterns (foredge_patterns.py)

`cover` · `agenda` · `section` · `timeline` · `positioning` · `features` · `stats` · `spotlight` · `columns` · `bar_chart` ·
`table` · `selector` · `process` · `proof` · `closing`. Each docstring lists its arguments.

- `examples/template.py` builds one slide of each pattern; copy calls from it.
- Images: pass a path, a key from `assets/products`, or `None` for a placeholder.
- Custom slides: compose from `foredge_deck.py` components inside the frame.
- `examples/wireless-routers/` is a real 22-slide deck for reference.

## Hard rules

- **Type:** Arial only, sizes 12, 14, 16, 20, 28, 36 or 44 pt.
- **Grid:** 0.6 in margins, 0.3 in gaps, content from y 2.3 in to 6.7 in, the same title position on every slide, footer on every slide except the cover.
- **Copy:** titles of 44 characters or fewer. Fix every WARNING line the build prints.
- **Facts:** only from Foredge product pages, datasheets (`db.foredgetech.com/downloads/<model>.pdf`) or the user's decks. Flag conflicting company figures to the user.
- **Images:** replace every placeholder before handing over.
- **Output:** save decks to the user's working folder.
- **QA:** run the checklist in `AGENTS.md` §4 before handing over.
