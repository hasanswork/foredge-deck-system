# Lists

Chevron lists for specs and bullets, and check rows for highlights and benefits. In python-pptx: `chev_list(sl, x, y, w, items)` and `check_row(sl, x, y, w, text)`.

**You provide:** short items that each fit on one line (aim for 40 characters or fewer at 14 pt in a 4.9 in column).
**Provides:** a "›" marker in `blue-600` bold, `body` 14 pt `ink` text and 0.3 in line pitch; check rows use the `circle-check` icon, 0.24 in, with rows 0.44 in apart.

- Do use "›" lists for specs and plain facts, and check rows for benefits under a "Highlights" `item` heading.
- Don't use typed bullet characters, and don't nest lists.
