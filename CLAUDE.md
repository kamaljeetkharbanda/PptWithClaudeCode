# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A config-driven PowerPoint generator. It produces "Beautiful Decks with Claude Code CLI" — a 9-slide `.pptx` that itself teaches the workflow it demonstrates. Two Node scripts render slides via `pptxgenjs`; both read their entire design system from `design-config.json`.

## Build commands

```bash
# 9-slide deck -> beautiful-decks-guide.pptx
NODE_PATH="$(npm root -g)" node build.js

# one-page summary -> _summary.pptx
NODE_PATH="$(npm root -g)" node build-summary.js
```

`pptxgenjs` is installed **globally**, so the `NODE_PATH` prefix is required. To make the folder standalone, run `npm install pptxgenjs` here and the prefix can be dropped.

There is no test suite, lint, or `package.json`. Correctness is verified visually (see Visual QA).

## Visual QA

After any build, render and inspect before trusting the output:

```bash
# pptx -> PDF (soffice.py ships with the document-skills pptx skill)
python3 <pptx-skill>/scripts/office/soffice.py --headless --convert-to pdf beautiful-decks-guide.pptx
# PDF -> one JPG per slide
pdftoppm -jpeg -r 130 beautiful-decks-guide.pdf slide
```

Then read `slide-1.jpg` … `slide-9.jpg` for overflow, overlap, and misalignment. Fix and re-render once — do not loop on minor polish. The `*.jpg` and `.pdf` files are regenerable QA artifacts.

## Architecture

The central principle: **all design lives in `design-config.json`; the build scripts contain only layout logic.** Re-skinning is a config edit, never a code change.

- `design-config.json` — `colorPalette` (7 hex codes, no `#`), `typography` (fonts + point sizes), `layout` (16:9 at 13.333×7.5 in, margins, card radii), `footer`. The active theme is "Midnight Executive."
- `build.js` — loads the config into short aliases (`C`, `T`, `L`, `FT`), then emits 9 slides imperatively. Defines reusable components that encode the visual motif: `numCircle` (numbered circle), `card` (colored top-border + white body), `header` (mini-label + title), `footer`, `circleIndex` (9-dot bookend on dark slides). Slides 4–6 share the `stepSlide()` factory (code panel + "why" card).
- `build-summary.js` — standalone single-slide variant; reads the same config so the summary always matches the deck theme. Does not import from `build.js`.

### Visual system (keep consistent when editing)

Dark cover + dark closing sandwiching light content slides; an uppercase gold mini-label above each content title; numbered circles as the recurring motif; cards with a thin colored top-border; footer with deck name + page number on every content slide.

### pptxgenjs gotchas

- Coordinates and sizes are in **inches**, positioned absolutely.
- PptxGenJS **mutates option objects in place** — `shadow()` is a factory that returns a fresh object per call for this reason. Do not pass a shared object as `shadow`.
- `TOTAL = 9` in `build.js` is hardcoded for the page-number footer; update it if the slide count changes.
- The monospace font (`Consolas`) is hardcoded in both scripts, not in the config.

## Adding or changing slides

Reuse the existing component helpers rather than adding raw shapes — this keeps the motif consistent. New step-style slides should go through `stepSlide()`. When changing slide count, update `TOTAL` and `circleIndex` (currently fixed at 9 dots).