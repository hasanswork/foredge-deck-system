# SpecTable

A comparison table with a blue rounded header bar, zebra rows and green best-value cells. In python-pptx: a `blue-500` `radius-pill` bar 0.6 in tall behind a native table whose header cells have no fill; the table spans the full content width (12.133 in).

**You provide:** columns in order of importance with the model first, short values, and which cells are best in their column.
**Provides:** white bold `body` header text; rows alternating `row` and `white`; the model column in bold; best cells `green-50` with `green-600` text; row height filling the space down to 6.7 in.

- Do keep to 8 columns or fewer and 7 rows or fewer per slide.
- Don't use vertical rules or borders inside the table.
