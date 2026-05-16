# Beautiful Decks with Claude Code CLI

A self-contained, **re-skinnable** PowerPoint generator. The deck teaches anyone
how to set up Claude Code to produce polished `.pptx` files — and the project
itself is the worked example: a config-driven build with a McKinsey/consultative
visual style.

The core idea: **the entire design system lives in `design-config.json`.**
`build.js` reads it at runtime, so you re-theme the whole deck by editing the
config alone — no code changes.

---

## Files

| File | Role |
|------|------|
| `design-config.json` | The editable theme — colors, fonts, layout, footer. **Edit this to re-skin.** |
| `build.js` | Reads the config and generates the 9-slide `.pptx`. Never needs editing to re-theme. |
| `build-summary.js` | Generates the one-page workflow summary (also reads the same config). |
| `beautiful-decks-guide.pptx` | The final 9-slide deck. |
| `claude-code-deck-workflow.png` | One-page visual summary of the whole setup workflow. |
| `README.md` | This file. |

> `beautiful-decks-guide.pdf` and `slide-*.jpg` are QA artifacts (see
> [Visual QA](#visual-qa)). They can be deleted; they regenerate on demand.

---

## Prerequisites

Installed once, reused by every future deck:

```bash
# 1. The pptx skill (in Claude Code, not the terminal)
/plugin marketplace add anthropics/skills
/plugin install document-skills@anthropic-agent-skills

# 2. Rendering tools — power the visual QA loop
brew install --cask libreoffice
brew install poppler

# 3. The layout engine
npm install -g pptxgenjs
```

`build.js` uses `pptxgenjs`. Because it is installed **globally**, the build
command points Node at the global module path (see below). To make the folder
fully standalone instead, run `npm install pptxgenjs` here and you can drop the
`NODE_PATH` prefix.

---

## Build

```bash
# Generate the 9-slide deck
NODE_PATH="$(npm root -g)" node build.js

# Generate the one-page PNG summary
NODE_PATH="$(npm root -g)" node build-summary.js
```

`build.js` writes `beautiful-decks-guide.pptx`. `build-summary.js` writes
`_summary.pptx`, which is rendered to `claude-code-deck-workflow.png` (see below).

---

## Re-skinning — edit `design-config.json` only

Open `design-config.json`, change values, re-run `build.js`. Nothing else.

### `colorPalette`

One dominant color carries 60–70% of the visual weight; one accent handles
emphasis. The current theme is **Midnight Executive**.

| Key | Default | Used for |
|-----|---------|----------|
| `primary` | `1E2761` (navy) | Titles, numbered circles, summary row cards |
| `secondary` | `CADCFC` (ice blue) | Code text, subtitles, connectors |
| `accent1` | `FFFFFF` (white) | Card backgrounds, light text on dark slides |
| `accent2` | `C7A24B` (gold) | Mini-labels, card top-borders, emphasis |
| `dark` | `12173A` (deep navy) | Cover/closing backgrounds, code panels, body text |
| `light` | `FFFFFF` | Content-slide backgrounds |
| `muted` | `8A93A6` (cool gray) | Footers, captions, hairlines |

To re-theme, swap all seven hex codes (no `#` prefix). Example — a forest theme:
set `primary` to `2C5F2D`, `secondary` to `97BC62`, `accent2` to a complementary
tone, and keep `light`/`accent1` white.

### `typography`

- `headerFont` — serif title font (default `Georgia`)
- `bodyFont` — sans body font (default `Calibri`)
- `sizes` — `title`, `sectionLabel`, `body`, `caption`, `footer` (points).
  Cover/closing titles scale up automatically from `sizes.title`.

### `layout`

- `slideWidth` / `slideHeight` — `13.333 × 7.5` (16:9 widescreen)
- `margins` — outer margin in inches
- `cardRadius` — corner rounding of cards
- `cardBorderWidth` — thickness of the thin colored top-border on cards

### `footer`

- `text` — deck name shown on every content slide
- `showPageNumbers` — `true`/`false` for the `PAGE X / N` marker

---

## Slide outline

| # | Slide | Type |
|---|-------|------|
| 1 | Cover | Dark |
| 2 | Why most AI-generated decks look generic | Light — 3 cards |
| 3 | A repeatable workflow, not a one-off prompt | Light — 4-step process flow |
| 4 | Step 01 — Install the pptx skill | Light — code panel + "why" card |
| 5 | Step 02 — Install LibreOffice and Poppler | Light — code panel + "why" card |
| 6 | Step 03 — Install the pptxgenjs library | Light — code panel + "why" card |
| 7 | Step 04 — How to prompt for a beautiful deck | Light — 2×2 grid |
| 8 | What separates polished from generic | Light — side-by-side comparison |
| 9 | Build your first deck | Dark |

**Visual system:** dark cover + closing with light content slides between
("sandwich"); a small uppercase mini-label above each content title; numbered
colored circles as the recurring motif; thin colored top-border cards; a footer
with deck name + page number on every content slide.

---

## Visual QA

Always inspect the render before trusting it:

```bash
# 1. pptx -> PDF
python3 <pptx-skill>/scripts/office/soffice.py --headless --convert-to pdf beautiful-decks-guide.pptx

# 2. PDF -> one JPG per slide
pdftoppm -jpeg -r 130 beautiful-decks-guide.pdf slide

# 3. Inspect slide-1.jpg ... slide-9.jpg for overflow, overlap, misalignment
```

Fix any issues found and re-render. One QA cycle is enough — don't loop on minor
polish.

The one-page PNG summary is produced the same way:

```bash
python3 <pptx-skill>/scripts/office/soffice.py --headless --convert-to pdf _summary.pptx
pdftoppm -png -r 200 _summary.pdf _summary_render
mv _summary_render-1.png claude-code-deck-workflow.png
```

---

## Making your own deck

1. Write a structured, slide-by-slide outline (not free prose).
2. Copy `design-config.json` and adjust the theme.
3. Reuse the helpers in `build.js` (`card`, `numCircle`, `header`, `footer`).
4. Build, then run the visual QA pass before sharing.