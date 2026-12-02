# SlideFrame

The standard content-slide frame every Foredge slide except the cover uses. In python-pptx: `sl = new(notes)` then `header(sl, title, subtitle, tag=None)`.

**Provides:** gradient background, logo at (0.6, 0.45 in), optional tag pill, 36 pt `title` at y 0.92 in, 16 pt `slate` subtitle at y 1.66 in, and the footer (globe + www.foredgetech.com, 12 pt `blue-600`) bottom-right.
**You provide:** the title (one message, sentence case), a one-line subtitle, and content placed between `space-content-top` (2.3 in) and `space-content-bottom` (6.7 in) inside the 0.6 in margins.

- Do keep the title on one line. Shorten it rather than shrinking it.
- Do use the tag only for deck sections that recur: Brand Positioning, OEM / ODM, Quick Reference, Sales Playbook.
- Don't move the title, logo or footer, and don't add a second title style.
