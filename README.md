# Foredge Deck System

The universal design system for Foredge PowerPoint decks on any topic: data center, enterprise, wireless, optics, servers, company introductions, partner programs, OEM/ODM and events. Give this folder to any AI agent or designer and its decks will match the approved Foredge style.

## Start here

| If you are… | Read |
|---|---|
| Any AI agent (Claude, ChatGPT, Codex, Cursor, Gemini…) | `AGENTS.md`, then `BRAND_BOOK.md` |
| Claude Code / Claude Desktop | Copy this folder to `~/.claude/skills/foredge-deck/`; it loads as a skill (`SKILL.md`) |
| A designer working in PowerPoint | `BRAND_BOOK.md` and `examples/Foredge_Deck_Template.pptx` |

## What's inside

| Path | What |
|---|---|
| `AGENTS.md` | Instructions for AI agents: how to build, the rules and the QA checklist |
| `BRAND_BOOK.md` | Writing rules, colour, type, grid, surfaces, imagery, the 15 slide patterns, icons, accessibility |
| `SKILL.md` | The same rules in Claude skill format |
| `foredge_patterns.py` | 15 ready-made slide patterns (cover, agenda, section, timeline, positioning, features, stats, spotlight, columns, bar_chart, table, selector, process, proof, closing) |
| `foredge_deck.py` | The tokens, the layout grid and the low-level components the patterns are built from |
| `tokens/tokens.json`, `tokens/tokens.css` | Every colour, type style, spacing, radius and shadow, with usage notes |
| `examples/Foredge_Deck_Template.pptx` | Universal template: one slide per pattern, with instructions in place of content |
| `examples/template.py` | The script that builds the template; copy calls from it |
| `examples/wireless-routers/` | A real 22-slide product deck built with the system, with its product notes |
| `components/` | Guidelines and visual previews per component; open `components/index.html` |
| `assets/` | Logos, the certifications strip, 72 icons in 4 colours, factory photos, product cut-outs |
| `add_icon.py` | Adds any Lucide icon in the 4 colours (macOS) |

## Quick start

```bash
cd Foredge-Deck-System
python3 -m venv .venv && .venv/bin/pip install -r requirements.txt
.venv/bin/python examples/template.py my_template.pptx
```

Online reference page: https://claude.ai/artifact/Ni4EeXkoyU7z22zvyDFY6h (private unless shared from its Share menu).
