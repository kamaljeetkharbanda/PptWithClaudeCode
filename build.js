/*
 * build.js — generates "Beautiful Decks with Claude Code CLI".
 *
 * The entire design system lives in design-config.json. This script reads
 * that file at runtime, so the deck can be re-skinned by editing the config
 * alone — no changes to this file are required.
 *
 * Run:  NODE_PATH="$(npm root -g)" node build.js
 */

const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

// ---------------------------------------------------------------------------
// Load the externalized design system
// ---------------------------------------------------------------------------
const CFG = JSON.parse(
  fs.readFileSync(path.join(__dirname, "design-config.json"), "utf8")
);
const C = CFG.colorPalette;
const T = CFG.typography;
const L = CFG.layout;
const FT = CFG.footer;

const HEAD = T.headerFont;
const BODY = T.bodyFont;
const MONO = "Consolas";
const SZ = T.sizes;

const PW = L.slideWidth;
const PH = L.slideHeight;
const M = L.margins;
const CW = PW - 2 * M; // usable content width
const TOTAL = 9;

// ---------------------------------------------------------------------------
// Presentation setup
// ---------------------------------------------------------------------------
const pres = new pptxgen();
pres.defineLayout({ name: "GUIDE", width: PW, height: PH });
pres.layout = "GUIDE";
pres.author = "Claude Code";
pres.title = FT.text;

// Fresh shadow object per call — PptxGenJS mutates option objects in place.
const shadow = () => ({
  type: "outer", color: C.dark, blur: 9, offset: 3, angle: 135, opacity: 0.16,
});

// ---------------------------------------------------------------------------
// Reusable components — the visual motif
// ---------------------------------------------------------------------------

// Numbered colored circle (01, 02, 03 ...) — the recurring step motif.
function numCircle(slide, x, y, d, num, fill, txtColor, fontSize) {
  slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill } });
  slide.addText(String(num).padStart(2, "0"), {
    x, y, w: d, h: d, fontFace: HEAD, fontSize, color: txtColor,
    bold: true, align: "center", valign: "middle", margin: 0,
  });
}

// Thin colored top-border card with a soft shadow.
function card(slide, x, y, w, h, accent) {
  const bw = L.cardBorderWidth;
  // Colored accent strip sits behind; only its top `bw` inches stay visible.
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y, w, h: 0.3, rectRadius: L.cardRadius, fill: { color: accent },
  });
  // White card body covers everything below the strip.
  slide.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x, y: y + bw, w, h: h - bw, rectRadius: L.cardRadius,
    fill: { color: C.accent1 },
    line: { color: C.muted, width: 0.5, transparency: 65 },
    shadow: shadow(),
  });
}

// Mini-label + title block for content slides.
function header(slide, mini, title, titleW) {
  slide.addText(mini.toUpperCase(), {
    x: M, y: 0.58, w: CW, h: 0.3, fontFace: BODY, fontSize: SZ.sectionLabel,
    color: C.accent2, bold: true, charSpacing: 3, margin: 0, valign: "middle",
  });
  slide.addText(title, {
    x: M, y: 0.92, w: titleW || CW, h: 0.95, fontFace: HEAD,
    fontSize: SZ.title, color: C.primary, bold: true, margin: 0, valign: "top",
  });
}

// Deck-name + page-number footer on every content slide.
function footer(slide, page) {
  slide.addShape(pres.shapes.LINE, {
    x: M, y: 6.92, w: CW, h: 0,
    line: { color: C.muted, width: 0.75, transparency: 55 },
  });
  slide.addText(FT.text.toUpperCase(), {
    x: M, y: 6.98, w: 8, h: 0.32, fontFace: BODY, fontSize: SZ.footer,
    color: C.muted, charSpacing: 1.5, margin: 0, valign: "middle",
  });
  if (FT.showPageNumbers) {
    slide.addText(
      `PAGE ${String(page).padStart(2, "0")} / ${String(TOTAL).padStart(2, "0")}`,
      {
        x: PW - M - 4, y: 6.98, w: 4, h: 0.32, fontFace: BODY,
        fontSize: SZ.footer, color: C.muted, align: "right",
        charSpacing: 1.5, margin: 0, valign: "middle",
      }
    );
  }
}

// Vertical index of 9 circles — bookend motif for the dark slides.
function circleIndex(slide, allFilled) {
  const d = 0.2;
  const gap = 0.42;
  const x = PW - M - d;
  const y0 = (PH - (8 * gap + d)) / 2;
  for (let i = 0; i < 9; i++) {
    const y = y0 + i * gap;
    if (allFilled || i === 0) {
      slide.addShape(pres.shapes.OVAL, {
        x, y, w: d, h: d, fill: { color: C.accent2 },
      });
    } else {
      slide.addShape(pres.shapes.OVAL, {
        x, y, w: d, h: d, fill: { color: C.dark },
        line: { color: C.secondary, width: 1, transparency: 35 },
      });
    }
  }
}

// ===========================================================================
// SLIDE 1 — Cover (dark)
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.dark };
  circleIndex(s, false);

  s.addText("GUIDE  ·  2026", {
    x: M, y: 2.0, w: 9, h: 0.35, fontFace: BODY, fontSize: SZ.sectionLabel + 1,
    color: C.accent2, bold: true, charSpacing: 4, margin: 0,
  });
  s.addText("Beautiful Decks with\nClaude Code CLI", {
    x: M, y: 2.46, w: 10.6, h: 2.0, fontFace: HEAD, fontSize: SZ.title + 16,
    color: C.accent1, bold: true, margin: 0, lineSpacingMultiple: 1.04,
  });
  s.addText("From terminal to polished presentation in one workflow", {
    x: M, y: 4.62, w: 10.0, h: 0.5, fontFace: BODY, fontSize: SZ.body + 4,
    color: C.secondary, margin: 0,
  });
  s.addText("A step-by-step setup and prompting guide", {
    x: M, y: 5.18, w: 10.0, h: 0.4, fontFace: BODY, fontSize: SZ.body,
    color: C.muted, italic: true, margin: 0,
  });

  s.addShape(pres.shapes.LINE, {
    x: M, y: 6.42, w: 2.1, h: 0, line: { color: C.accent2, width: 2 },
  });
  s.addText("CLAUDE CODE   ·   DOCUMENT SKILLS   ·   PPTXGENJS", {
    x: M, y: 6.56, w: 10, h: 0.35, fontFace: BODY, fontSize: SZ.footer + 1,
    color: C.muted, charSpacing: 2, margin: 0,
  });
}

// ===========================================================================
// SLIDE 2 — Why this matters (the problem)
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.light };
  header(s, "The Problem", "Why most AI-generated decks look generic");

  const items = [
    {
      h: "No design system",
      b: "With no explicit palette, type scale, or layout rules, the model falls back to white slides, bulleted lists, and Arial.",
    },
    {
      h: "No visual QA",
      b: "The model never sees what it rendered, so overflow, overlap, and misalignment ship straight to your audience.",
    },
    {
      h: "No reusable scaffold",
      b: "Every deck starts from a blank prompt. Nothing is captured, so quality never compounds from one deck to the next.",
    },
  ];
  const gap = 0.4;
  const cw = (CW - 2 * gap) / 3;
  const cy = 2.3;
  const ch = 3.5;
  items.forEach((it, i) => {
    const x = M + i * (cw + gap);
    card(s, x, cy, cw, ch, C.accent2);
    const pad = 0.34;
    numCircle(s, x + pad, cy + 0.42, 0.62, i + 1, C.primary, C.accent1, 15);
    s.addText(it.h, {
      x: x + pad, y: cy + 1.22, w: cw - 2 * pad, h: 0.6, fontFace: HEAD,
      fontSize: SZ.body + 6, color: C.primary, bold: true, margin: 0, valign: "top",
    });
    s.addText(it.b, {
      x: x + pad, y: cy + 1.92, w: cw - 2 * pad, h: ch - 2.2, fontFace: BODY,
      fontSize: SZ.body, color: C.dark, margin: 0, valign: "top",
      lineSpacingMultiple: 1.16,
    });
  });
  footer(s, 2);
}

// ===========================================================================
// SLIDE 3 — What we're building toward
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.light };
  header(s, "The Approach", "A repeatable workflow, not a one-off prompt");

  s.addText(
    "Install the right skill and tools once. After that, any future deck is one prompt away — the same scaffold, design system, and quality checks apply every single time.",
    {
      x: M, y: 1.98, w: 9.6, h: 0.95, fontFace: BODY, fontSize: SZ.body + 3,
      color: C.dark, margin: 0, lineSpacingMultiple: 1.22,
    }
  );

  s.addText("THE FOUR PIECES", {
    x: M, y: 3.32, w: CW, h: 0.3, fontFace: BODY, fontSize: SZ.sectionLabel,
    color: C.accent2, bold: true, charSpacing: 3, margin: 0,
  });

  const flow = [
    { t: "Skill", c: "The pptx design rulebook" },
    { t: "Renderers", c: "LibreOffice + Poppler" },
    { t: "Library", c: "pptxgenjs layout engine" },
    { t: "QA Loop", c: "Render, inspect, fix" },
  ];
  const fY = 3.95;
  const dia = 1.0;
  const cell = CW / 4;
  // Connecting line drawn first, hidden behind the circles.
  s.addShape(pres.shapes.LINE, {
    x: M + cell / 2, y: fY + dia / 2, w: cell * 3, h: 0,
    line: { color: C.secondary, width: 2 },
  });
  flow.forEach((it, i) => {
    const cx = M + cell * i + cell / 2;
    numCircle(s, cx - dia / 2, fY, dia, i + 1, C.primary, C.accent1, 22);
    s.addText(it.t, {
      x: M + cell * i, y: fY + dia + 0.14, w: cell, h: 0.4, fontFace: HEAD,
      fontSize: SZ.body + 5, color: C.primary, bold: true, align: "center", margin: 0,
    });
    s.addText(it.c, {
      x: M + cell * i, y: fY + dia + 0.58, w: cell, h: 0.4, fontFace: BODY,
      fontSize: SZ.caption, color: C.muted, align: "center", margin: 0,
    });
  });
  footer(s, 3);
}

// ===========================================================================
// SLIDES 4–6 — Step slides (code panel + "why" card)
// ===========================================================================
function stepSlide(stepNum, mini, title, panelLabel, commands, whyBody, page) {
  const s = pres.addSlide();
  s.background = { color: C.light };

  // Mini-label + title (kept clear of the big circle on the right).
  s.addText(mini.toUpperCase(), {
    x: M, y: 0.58, w: 8, h: 0.3, fontFace: BODY, fontSize: SZ.sectionLabel,
    color: C.accent2, bold: true, charSpacing: 3, margin: 0, valign: "middle",
  });
  s.addText(title, {
    x: M, y: 0.92, w: CW - 2.0, h: 0.95, fontFace: HEAD, fontSize: SZ.title,
    color: C.primary, bold: true, margin: 0, valign: "top",
  });

  // Big numbered circle — the step motif.
  const bd = 1.4;
  numCircle(s, PW - M - bd, 0.6, bd, stepNum, C.primary, C.accent1, 34);

  // Code panel (left).
  const panX = M;
  const panY = 2.35;
  const panW = 7.0;
  const panH = 3.7;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: panX, y: panY, w: panW, h: panH, rectRadius: L.cardRadius,
    fill: { color: C.dark }, shadow: shadow(),
  });
  s.addText(panelLabel.toUpperCase(), {
    x: panX + 0.42, y: panY + 0.3, w: panW - 0.84, h: 0.3, fontFace: BODY,
    fontSize: SZ.caption, color: C.accent2, bold: true, charSpacing: 2.5, margin: 0,
  });
  s.addShape(pres.shapes.LINE, {
    x: panX + 0.42, y: panY + 0.72, w: panW - 0.84, h: 0,
    line: { color: C.secondary, width: 0.75, transparency: 75 },
  });

  const runs = [];
  commands.forEach((cmd, ci) => {
    runs.push({
      text: cmd.prompt + "  ",
      options: { color: C.accent2, fontFace: MONO, bold: true },
    });
    runs.push({
      text: cmd.text,
      options: { color: C.secondary, fontFace: MONO, breakLine: true },
    });
    if (cmd.comment) {
      runs.push({
        text: "# " + cmd.comment,
        options: { color: C.muted, fontFace: MONO, italic: true, breakLine: true },
      });
    }
    if (ci < commands.length - 1) {
      runs.push({ text: "", options: { fontFace: MONO, fontSize: 9, breakLine: true } });
    }
  });
  s.addText(runs, {
    x: panX + 0.42, y: panY + 0.98, w: panW - 0.84, h: panH - 1.35,
    fontFace: MONO, fontSize: 12.5, margin: 0, valign: "top",
    lineSpacingMultiple: 1.3,
  });

  // "Why" card (right).
  const whyX = panX + panW + 0.45;
  const whyW = PW - M - whyX;
  card(s, whyX, panY, whyW, panH, C.accent2);
  const wp = 0.34;
  s.addText("WHY IT MATTERS", {
    x: whyX + wp, y: panY + 0.4, w: whyW - 2 * wp, h: 0.3, fontFace: BODY,
    fontSize: SZ.sectionLabel, color: C.accent2, bold: true, charSpacing: 2.5,
    margin: 0,
  });
  s.addText(whyBody, {
    x: whyX + wp, y: panY + 0.88, w: whyW - 2 * wp, h: panH - 1.25, fontFace: BODY,
    fontSize: SZ.body + 1, color: C.dark, margin: 0, valign: "top",
    lineSpacingMultiple: 1.24,
  });

  footer(s, page);
}

stepSlide(
  1, "Step 01", "Install the pptx skill", "In Claude Code",
  [
    { prompt: "›", text: "/plugin marketplace add anthropics/skills" },
    { prompt: "›", text: "/plugin install document-skills@anthropic-agent-skills" },
  ],
  "This hands Claude a design rulebook for slides, the pptxgenjs rendering engine, and a built-in visual QA loop — the foundation every later step builds on.",
  4
);

stepSlide(
  2, "Step 02", "Install LibreOffice and Poppler", "In your terminal",
  [
    { prompt: "$", text: "brew install --cask libreoffice" },
    { prompt: "$", text: "brew install poppler" },
  ],
  "These power the visual QA loop. Claude renders the deck to images and inspects every slide for overflow, overlap, and misalignment before handing the file to you.",
  5
);

stepSlide(
  3, "Step 03", "Install the pptxgenjs library", "In your terminal",
  [
    {
      prompt: "$",
      text: "npm install -g pptxgenjs",
      comment: "available to every future deck",
    },
  ],
  "pptxgenjs gives Claude finer layout control than python-pptx — cleaner cards, precise grids, and custom shapes — so each slide looks deliberately designed.",
  6
);

// ===========================================================================
// SLIDE 7 — Prompting strategy (2x2 grid)
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.light };
  header(s, "Step 04", "How to prompt for a beautiful deck");

  const items = [
    {
      h: "Write a structured outline",
      b: "Give Claude an explicit slide-by-slide outline, not free prose. Name each slide's role, title, and content.",
    },
    {
      h: "Externalize the design system",
      b: "Put colors, fonts, and layout in a config file. Re-skinning becomes a config edit, not a code rewrite.",
    },
    {
      h: "Specify the visual motif",
      b: "Name the recurring elements — numbered circles, top-border cards, a dark-light sandwich structure.",
    },
    {
      h: "Ask for the QA pass",
      b: "Tell Claude to render the deck to images and inspect every slide before delivering the final file.",
    },
  ];
  const gx = 0.4;
  const gy = 0.4;
  const cw = (CW - gx) / 2;
  const gy0 = 2.2;
  const ch = (6.55 - gy0 - gy) / 2;
  items.forEach((it, i) => {
    const col = i % 2;
    const row = Math.floor(i / 2);
    const x = M + col * (cw + gx);
    const y = gy0 + row * (ch + gy);
    card(s, x, y, cw, ch, C.accent2);
    const pad = 0.34;
    numCircle(s, x + pad, y + 0.34, 0.56, i + 1, C.primary, C.accent1, 13);
    s.addText(it.h, {
      x: x + pad + 0.78, y: y + 0.34, w: cw - 2 * pad - 0.78, h: 0.56,
      fontFace: HEAD, fontSize: SZ.body + 6, color: C.primary, bold: true,
      margin: 0, valign: "middle",
    });
    s.addText(it.b, {
      x: x + pad, y: y + 1.06, w: cw - 2 * pad, h: ch - 1.3, fontFace: BODY,
      fontSize: SZ.body, color: C.dark, margin: 0, valign: "top",
      lineSpacingMultiple: 1.16,
    });
  });
  footer(s, 7);
}

// ===========================================================================
// SLIDE 8 — Pitfalls to avoid (side-by-side comparison)
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.light };
  header(s, "Watch Out", "What separates polished from generic");

  const colY = 2.2;
  const colH = 4.3;
  const gap = 0.4;
  const colW = (CW - gap) / 2;

  function compareCol(x, sym, symFill, headTxt, items, border) {
    card(s, x, colY, colW, colH, border);
    const pad = 0.4;
    s.addShape(pres.shapes.OVAL, {
      x: x + pad, y: colY + 0.42, w: 0.5, h: 0.5, fill: { color: symFill },
    });
    s.addText(sym, {
      x: x + pad, y: colY + 0.42, w: 0.5, h: 0.5, fontFace: BODY, fontSize: 16,
      color: C.accent1, bold: true, align: "center", valign: "middle", margin: 0,
    });
    s.addText(headTxt, {
      x: x + pad + 0.68, y: colY + 0.42, w: colW - 2 * pad - 0.68, h: 0.5,
      fontFace: HEAD, fontSize: SZ.body + 9, color: C.primary, bold: true,
      valign: "middle", margin: 0,
    });
    const runs = items.map((t) => ({
      text: t,
      options: {
        bullet: { code: "2022" }, breakLine: true, paraSpaceAfter: 10,
        color: C.dark,
      },
    }));
    s.addText(runs, {
      x: x + pad, y: colY + 1.2, w: colW - 2 * pad, h: colH - 1.45,
      fontFace: BODY, fontSize: SZ.body + 1, margin: 0, valign: "top",
      indentLevel: 0,
    });
  }

  compareCol(
    M, "×", C.muted, "Avoid",
    [
      "Accent lines underneath titles",
      "Cream or beige backgrounds",
      "Full-width colored bars",
      "Centered body text",
      "Plain title-and-bullet slides",
      "Every color at equal weight",
    ],
    C.muted
  );
  compareCol(
    M + colW + gap, "✓", C.accent2, "Instead",
    [
      "Whitespace to separate ideas",
      "White or branded backgrounds",
      "One dominant color, one accent",
      "Left-aligned body copy",
      "A visual element on every slide",
      "A motif repeated across slides",
    ],
    C.accent2
  );
  footer(s, 8);
}

// ===========================================================================
// SLIDE 9 — Closing (dark)
// ===========================================================================
{
  const s = pres.addSlide();
  s.background = { color: C.dark };
  circleIndex(s, true);

  s.addText("NEXT", {
    x: M, y: 1.95, w: 9, h: 0.35, fontFace: BODY, fontSize: SZ.sectionLabel + 1,
    color: C.accent2, bold: true, charSpacing: 4, margin: 0,
  });
  s.addText("Build your first deck", {
    x: M, y: 2.4, w: 10.6, h: 1.0, fontFace: HEAD, fontSize: SZ.title + 14,
    color: C.accent1, bold: true, margin: 0,
  });
  s.addText("One prompt away", {
    x: M, y: 3.55, w: 10, h: 0.5, fontFace: HEAD, fontSize: SZ.body + 10,
    color: C.secondary, italic: true, margin: 0,
  });
  s.addText(
    "Drop an outline. Reference your design-config.json. Let Claude render, inspect, and fix. Then edit the config to re-skin the entire deck — without touching a line of code.",
    {
      x: M, y: 4.4, w: 8.7, h: 1.3, fontFace: BODY, fontSize: SZ.body + 3,
      color: C.muted, margin: 0, lineSpacingMultiple: 1.3,
    }
  );

  s.addShape(pres.shapes.LINE, {
    x: M, y: 6.42, w: 2.1, h: 0, line: { color: C.accent2, width: 2 },
  });
  s.addText("BEAUTIFUL DECKS WITH CLAUDE CODE CLI", {
    x: M, y: 6.56, w: 10, h: 0.35, fontFace: BODY, fontSize: SZ.footer + 1,
    color: C.muted, charSpacing: 2, margin: 0,
  });
}

// ---------------------------------------------------------------------------
pres
  .writeFile({ fileName: path.join(__dirname, "beautiful-decks-guide.pptx") })
  .then((f) => console.log("Created " + f))
  .catch((e) => {
    console.error(e);
    process.exit(1);
  });