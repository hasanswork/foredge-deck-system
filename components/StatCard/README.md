# StatCard

A gradient card with an uppercase label, one big number and a unit. In python-pptx: `card(sl, x, y, w, h, kind, LABEL, value, unit)`.

**You provide:** `kind` (blue, black, navy, green, grey), a short UPPERCASE label, a value of six characters or fewer (5011, 2.5G, 1+5, +68%) and a short unit (Mbps, units, weeks).
**Sizes:** height `space-card-height` (1.3 in); the label and unit are `caption` in `on-dark-muted`; the value is `stat` 28 pt in white; corners `radius-card`; shadow `shadow-card`.

- Do use three in a row in the order blue, black, navy, split with `cols(3, gap=0.2)`.
- Do use green only for a gain or best figure, and grey only for a baseline in a comparison.
- Don't put sentences in a card, or more than one number.
