# Foredge Deck System: brand book

The Foredge deck system covers every Foredge presentation, whatever the topic: data center switching, servers, optics, enterprise networking, wireless, company introductions, partner programs, OEM/ODM and events. It follows the Foredge DC Product Introduction and Brand Positioning decks and foredgetech.com: light blue-to-white slides, the Foredge logo top-left, big black titles, royal-blue accents, and photography on soft blue panels.

Decks are 16:9 PowerPoint files (13.333 × 7.5 in). Sizes are in inches and points, as PowerPoint uses them. `tokens/tokens.json` holds the same values with px equivalents for a 1280 × 720 px slide.

## 1. Content fundamentals

- **One message per slide.** The title states the point ("Wi-Fi 7 delivers 68% more wireless capacity"), not the topic ("Speed comparison"). Titles are 44 characters or fewer.
- **Sentence case** for titles and headings. UPPERCASE only for card labels ("MAX SPEED"), column captions ("MARKET SEGMENT") and "RECOMMENDED".
- **Plain language,** written the way a product specialist talks to a buyer. Customer needs go in quotes: "My site has no fibre yet."
- **Facts only from Foredge sources:** product pages, datasheets and company decks. When two sources disagree, use one figure across the whole deck and flag the conflict. Never invent specs, prices or customer names.
- **One line per item.** Shorten the copy before shrinking anything. Nothing goes below 12 pt.
- **Exact names.** Write model codes and product names exactly as Foredge publishes them.
- **No emoji.** Use icons from `assets/icons`.

## 2. Colour

| Token | Hex | Use |
|---|---|---|
| bg-top → bg-mid → white | #EAF2FF → #F6FAFF → #FFFFFF | Slide background, top to bottom, on every slide. No dark slides. |
| black | #000000 | Slide titles and the cover title |
| ink | #111827 | Body text, lists, tables |
| slate | #374151 | Subtitles, secondary text, captions |
| blue-600 | #267CE1 | Accent: section headings, names, tags, footer URL, primary button |
| blue-500 | #1F87F6 | Bars, connectors, chart highlights, table header |
| navy-700 / navy-900 | #0B3FBF / #0A2A7A | Third stat card, differentiator band, emphasis labels |
| chip | #D3E5FD | Tags, the "Best for" bar, highlighted timeline items |
| panel | #E3F0FF → white | Image and content panels |
| row | #EEF5FF | Zebra rows, light boxes |
| line | #D5DEEB | Hairlines and borders |
| green-600 / green-50 | #2E9F5A / #E6F5EA | Gain cards and best-value table cells only |
| grey-600 | #4B5568 | The baseline card in a comparison |

Stat cards come in a fixed order: blue, black, navy. Green is only for a gain; grey is only for a baseline.

## 3. Type

Arial only, so decks render the same on every PC and Mac. Use only these seven sizes:

| Style | pt | Use |
|---|---|---|
| display | 44 bold | Cover title only |
| title | 36 bold, black | Slide title |
| stat | 28 bold, white | Numbers in stat cards |
| section | 20 bold, blue-600 | Section headings |
| item | 16 bold, ink | Item headings. The subtitle is 16 regular in slate. |
| body | 14 | Body text, lists, tables (the default) |
| caption | 12 | Labels, captions, pills, footer. The minimum size. |

## 4. Layout grid

- **Margins** 0.6 in left and right. **Gaps** 0.3 in between columns and blocks; use 0.2 in for a row of cards inside a column.
- **The frame** on every content slide:
  - Logo at (0.6, 0.45) in, 0.34 in tall, with an optional tag pill 0.3 in to its right.
  - Title at y 0.92 in.
  - Subtitle at y 1.66 in.
  - Content from y 2.3 in to 6.7 in.
  - Footer bottom-right: a globe icon and www.foredgetech.com.
- **Columns:** split them evenly with `cols(n)`.
- **Cover:** no frame. A 44 pt title, the company line, a tagline and up to four slanted blue tiles.

## 5. Surfaces

- **Panels:** the panel → white gradient, about 6% corner radius, no border, no shadow. They hold images, diagrams and grouped content.
- **Stat cards:** 1.3 in tall, 12 px radius and a soft shadow. A 12 pt label in on-dark-muted, a 28 pt value in white and a 12 pt unit.
- **Pills:** fully rounded, used for tags, photo captions, the "Best for" bar and buttons.
- **Avoid:** left-border accent cards, gradient text, dark slides and drop shadows on panels.

## 6. Imagery

- **Product photos:** transparent PNG cut-outs on a panel, each with a soft blue floor glow. Name them `<model>-1` (main view), `-2` (rear or alternate view) and `-3` (angle view).
- **Photos** (factory, sites, events): cropped to fill their box, with a white caption pill bottom-left.
- **Brand assets:** the logo (colour; the white version is for blue or navy only) and the certifications strip.
- **Empty image slots** in templates are labelled placeholders. Replace every one before sharing a deck.

## 7. Slide patterns

Each pattern is a function in `foredge_patterns.py`. `examples/Foredge_Deck_Template.pptx` shows each one.

| Pattern | Use for |
|---|---|
| `cover` | Title slide with up to 4 image tiles |
| `agenda` | Up to 8 numbered sections |
| `section` | Divider between parts of a long deck |
| `timeline` | Company, history and credentials: headline figures, milestones, certificates |
| `positioning` | Market tiers, focus, competitors and differentiators |
| `features` | 3 or 6 reasons, benefits or capabilities with icons |
| `stats` | 2–4 headline numbers, supporting points and an image |
| `spotlight` | One product, solution or service: images, specs, 3 cards, highlights, "Best for" |
| `columns` | 3–4 use cases, segments or bundles |
| `bar_chart` | One comparison as a native chart, with up to 3 cards |
| `table` | Specifications or a comparison, with best values in green |
| `selector` | Customer need → recommendation (sales playbook) |
| `process` | A real sequence of 3–5 steps, plus assurances |
| `proof` | Manufacturing, a case study or a rollout: points, cards and 4 photos |
| `closing` | 3 offers, impacts and up to 3 call-to-action buttons |

Need something these don't cover, such as a topology diagram? Compose it from the same components (`panel`, `card`, `h2`, `body`, `chev_list`, connectors) inside the frame. `examples/wireless-routers` has a mesh diagram built this way.

## 8. Iconography

Icons are Lucide line icons (stroke 1.75) as PNGs in four inks: blue (default), white (on blue or navy), navy and green. `assets/icons` holds 72; add more with `add_icon.py <lucide-name>`.
- Use `circle-check` for highlight rows and `globe` in the footer.
- Use one icon per idea, always beside text.

## 9. Accessibility

`ink` and `slate` pass WCAG AA on every background in the system. Three pairs from the source decks fall short and are kept: `blue-600` at 12–14 pt (4.2:1), `green-600` on `green-50` (3.0:1), and the card labels at the light corner of the blue card. Make them bold or larger where you can.
