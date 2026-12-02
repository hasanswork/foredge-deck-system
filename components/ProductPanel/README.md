# ProductPanel

A light-blue gradient panel holding product cut-outs with a blue floor glow. In python-pptx: `panel(sl, x, y, w, h)` then `prod(sl, key, cx, cy, w, h)` for each photo.

**You provide:** the panel box (on product slides: x 0.6, y 2.3, w 6.9, h 4.4 in), product keys from the Products group, and their centre points.
**Provides:** the `panel` → white gradient, `radius-panel`, and a radial `blue-500` glow under each product.

- Do show the `-1` main view large, with the `-2` / `-3` views beside it marked by a 1.5 in blue vertical rule and a `caption` label ("Rear view").
- Do put the series line (`section`, `blue-600`: "FME-BE5100-HM · BE5100 Mesh") and up to three "›" spec lines in the lower part of the panel.
- Don't put products on the bare background, and don't add borders or shadows to panels.
