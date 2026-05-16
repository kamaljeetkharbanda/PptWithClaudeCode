/*
 * build-summary.js — generates a single-slide "one-page workflow" summary
 * of every step needed to produce beautiful .pptx decks with Claude Code.
 *
 * Reuses design-config.json so the summary always matches the deck theme.
 * Run:  NODE_PATH="$(npm root -g)" node build-summary.js
 */

const fs = require("fs");
const path = require("path");
const pptxgen = require("pptxgenjs");

const CFG = JSON.parse(
  fs.readFileSync(path.join(__dirname, "design-config.json"), "utf8")
);
const C = CFG.colorPalette;
const T = CFG.typography;
const L = CFG.layout;
const SZ = T.sizes;

const HEAD = T.headerFont;
const BODY = T.bodyFont;
const MONO = "Consolas";
const PW = L.slideWidth;
const PH = L.slideHeight;
const M = L.margins;
const CW = PW - 2 * M;

const pres = new pptxgen();
pres.defineLayout({ name: "SUMMARY", width: PW, height: PH });
pres.layout = "SUMMARY";
pres.title = "Beautiful Decks with Claude Code CLI — Workflow";

const shadow = () => ({
  type: "outer", color: "000000", blur: 8, offset: 3, angle: 135, opacity: 0.3,
});

const s = pres.addSlide();
s.background = { color: C.dark };

// --- Header --------------------------------------------------------------
s.addText("ONE-PAGE WORKFLOW", {
  x: M, y: 0.5, w: CW, h: 0.3, fontFace: BODY, fontSize: SZ.sectionLabel,
  color: C.accent2, bold: true, charSpacing: 4, margin: 0,
});
s.addText("Beautiful Decks with Claude Code CLI", {
  x: M, y: 0.86, w: CW, h: 0.72, fontFace: HEAD, fontSize: SZ.title + 4,
  color: C.accent1, bold: true, margin: 0,
});
s.addText(
  "Five steps from a terminal to a polished, re-skinnable .pptx — set up once, then every future deck is one prompt away.",
  {
    x: M, y: 1.6, w: CW - 0.2, h: 0.4, fontFace: BODY, fontSize: SZ.body,
    color: C.secondary, margin: 0,
  }
);

// --- Step rows -----------------------------------------------------------
const rows = [
  {
    t: "Install the pptx skill",
    kind: "cmd", prompt: "›",
    lines: [
      "/plugin marketplace add anthropics/skills",
      "/plugin install document-skills@anthropic-agent-skills",
    ],
  },
  {
    t: "Install LibreOffice + Poppler",
    kind: "cmd", prompt: "$",
    lines: [
      "brew install --cask libreoffice",
      "brew install poppler",
    ],
  },
  {
    t: "Install pptxgenjs globally",
    kind: "cmd", prompt: "$",
    lines: ["npm install -g pptxgenjs"],
  },
  {
    t: "Prompt Claude with structure",
    kind: "desc",
    lines: [
      "Give a slide-by-slide outline, externalize the design system as",
      "design-config.json, and name the visual motif up front.",
    ],
  },
  {
    t: "Run the visual QA pass",
    kind: "desc",
    lines: [
      "Render with soffice, split to images with pdftoppm, inspect every",
      "slide for overflow and overlap, fix, then re-render once.",
    ],
  },
];

const y0 = 2.18;
const rh = 0.82;
const gap = 0.13;

rows.forEach((r, i) => {
  const y = y0 + i * (rh + gap);

  // Row card
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, {
    x: M, y, w: CW, h: rh, rectRadius: L.cardRadius,
    fill: { color: C.primary }, shadow: shadow(),
  });

  // Numbered gold circle — the recurring motif
  const d = 0.52;
  const cx = M + 0.26;
  const cyc = y + (rh - d) / 2;
  s.addShape(pres.shapes.OVAL, {
    x: cx, y: cyc, w: d, h: d, fill: { color: C.accent2 },
  });
  s.addText(String(i + 1).padStart(2, "0"), {
    x: cx, y: cyc, w: d, h: d, fontFace: HEAD, fontSize: 13, color: C.dark,
    bold: true, align: "center", valign: "middle", margin: 0,
  });

  // Step title
  const tx = cx + d + 0.3;
  const tw = 3.2;
  s.addText(r.t, {
    x: tx, y, w: tw, h: rh, fontFace: HEAD, fontSize: SZ.body + 1,
    color: C.accent1, bold: true, valign: "middle", margin: 0,
  });

  // Command / description content
  const conx = tx + tw + 0.3;
  const conw = PW - M - conx - 0.1;
  if (r.kind === "cmd") {
    const runs = [];
    r.lines.forEach((ln, li) => {
      runs.push({
        text: r.prompt + "  ",
        options: { color: C.accent2, fontFace: MONO, bold: true },
      });
      runs.push({
        text: ln,
        options: {
          color: C.secondary, fontFace: MONO,
          breakLine: li < r.lines.length - 1,
        },
      });
    });
    s.addText(runs, {
      x: conx, y, w: conw, h: rh, fontFace: MONO, fontSize: 10.5,
      valign: "middle", margin: 0, lineSpacingMultiple: 1.3,
    });
  } else {
    const runs = r.lines.map((ln, li) => ({
      text: ln, options: { breakLine: li < r.lines.length - 1 },
    }));
    s.addText(runs, {
      x: conx, y, w: conw, h: rh, fontFace: BODY, fontSize: SZ.body,
      color: C.secondary, valign: "middle", margin: 0,
      lineSpacingMultiple: 1.22,
    });
  }
});

// --- Footer --------------------------------------------------------------
s.addShape(pres.shapes.LINE, {
  x: M, y: 7.0, w: 2.0, h: 0, line: { color: C.accent2, width: 2 },
});
s.addText(
  "SET UP ONCE   ·   RE-SKIN BY EDITING DESIGN-CONFIG.JSON   ·   NO CODE CHANGES",
  {
    x: M, y: 7.12, w: CW, h: 0.3, fontFace: BODY, fontSize: SZ.footer,
    color: C.muted, charSpacing: 1.5, margin: 0,
  }
);

pres
  .writeFile({ fileName: path.join(__dirname, "_summary.pptx") })
  .then((f) => console.log("Created " + f))
  .catch((e) => { console.error(e); process.exit(1); });