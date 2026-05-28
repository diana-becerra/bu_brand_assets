/**
 * BlossomUp Reference Deck
 * ─────────────────────────────────────────────────────────────────────────────
 * This file is the single source of truth for the BlossomUp brand system.
 * Claude reads this before generating any deck and copies it as a starting point.
 *
 * DO NOT change colors, font names, font sizes, coordinates, or helper functions.
 * Only change: slide content (text strings, bullet points, table rows, cover copy).
 *
 * Slide dimensions: 13.33" × 7.5" (LAYOUT_WIDE)
 * ─────────────────────────────────────────────────────────────────────────────
 */

const pptxgen = require("pptxgenjs");
const fs = require("fs");

// ── Brand tokens ──────────────────────────────────────────────────────────────
const C = {
  bg:       "FFF7F5",  // warm off-white — cover, key insight, closing slides
  white:    "FFFFFF",  // content slides
  green:    "09593A",  // primary brand green — titles, accents
  salmon:   "F2D6CE",  // light salmon — left bar, rules, card borders
  salmonDk: "CCADA4",  // darker salmon — numbers, counters, muted rules
  dark:     "333333",  // primary dark text
  body:     "595959",  // body copy
  muted:    "8C8C8C",  // captions, labels, metadata
};

// ── Asset paths ───────────────────────────────────────────────────────────────
// These paths assume assets are installed at runtime via the SKILL.md setup step.
const ASSETS = {
  icon:        "/mnt/skills/user/blossom-deck-skill/assets/icon.svg",
  logo:        "/mnt/skills/user/blossom-deck-skill/assets/logo.svg",
  bigFlower:   "/mnt/skills/user/blossom-deck-skill/assets/big-flower.svg",
  smallFlower: "/mnt/skills/user/blossom-deck-skill/assets/small-flower.svg",
};

// ── Slide count — update TOTAL when adding/removing slides ───────────────────
const TOTAL = 6;

// ── Helper: pagination (bottom-right, every content slide) ───────────────────
function pgn(slide, n) {
  slide.addText(`${n} / ${TOTAL}`, {
    x: 12.6, y: 7.1, w: 0.6, h: 0.25,
    fontSize: 9, color: C.muted, align: "right",
    fontFace: "Lato", margin: 0,
  });
}

// ── Helper: thin salmon rule (do NOT place as the last element before pgn) ───
function rule(slide, x, y, w) {
  slide.addShape("line", {
    x, y, w, h: 0,
    line: { color: C.salmon, width: 0.65 },
  });
}

// ── Helper: brand icon top-right (content slides only) ───────────────────────
function ico(slide) {
  if (fs.existsSync(ASSETS.icon)) {
    slide.addImage({ path: ASSETS.icon, x: 12.6, y: 0.22, w: 0.5, h: 0.5 });
  }
}

// ── Helper: two-line title pattern ───────────────────────────────────────────
// line1 in dark (#333333), line2 in green (#09593A), tight gap between them.
function twoLine(slide, line1, line2, x, y, w) {
  slide.addText(line1, {
    x, y, w, h: 0.65,
    fontSize: 36, bold: false, color: C.dark,
    fontFace: "DM Serif Display", margin: 0,
  });
  slide.addText(line2, {
    x, y: y + 0.6, w, h: 0.65,
    fontSize: 36, bold: false, color: C.green,
    fontFace: "DM Serif Display", margin: 0,
  });
}

// ─────────────────────────────────────────────────────────────────────────────
async function buildDeck() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.33" × 7.5"

  // ── SLIDE 1: Cover ─────────────────────────────────────────────────────────
  // Background: FFF7F5 (bg). Salmon vertical bar on left edge.
  // Logo top-left. Big flower top-right at transparency 88.
  // Two-line title. Rule. Subtitle. Date bottom-left.
  // NO page number on cover.
  {
    const s = pres.addSlide();
    s.background = { color: C.bg };

    // Salmon left bar
    s.addShape("rect", {
      x: 0, y: 0, w: 0.18, h: 7.5,
      fill: { color: C.salmon }, line: { color: C.salmon },
    });

    // Logo top-left
    if (fs.existsSync(ASSETS.logo)) {
      s.addImage({ path: ASSETS.logo, x: 0.4, y: 0.3, w: 1.8, h: 0.55 });
    } else {
      s.addText("BlossomUp", {
        x: 0.4, y: 0.3, w: 3, h: 0.55,
        fontSize: 16, bold: true, color: C.green,
        fontFace: "DM Serif Display", margin: 0,
      });
    }

    // Big flower — top-right, transparency 88, corner-cropped feel
    if (fs.existsSync(ASSETS.bigFlower)) {
      s.addImage({
        path: ASSETS.bigFlower,
        x: 9.8, y: -1.2, w: 4.5, h: 4.5,
        transparency: 88,
      });
    }

    // Two-line title — edit these strings for each deck
    twoLine(s, "Presentation Title", "Goes on Line Two", 0.5, 1.9, 9);

    // Rule below title
    rule(s, 0.5, 3.05, 5.5);

    // Subtitle
    s.addText("Subtitle or context line goes here", {
      x: 0.5, y: 3.2, w: 8, h: 0.5,
      fontSize: 14, color: C.body, fontFace: "Lato", italic: true, margin: 0,
    });

    // Date / metadata bottom-left
    s.addText("Month YYYY", {
      x: 0.5, y: 7.0, w: 4, h: 0.3,
      fontSize: 10, color: C.muted, fontFace: "Lato", margin: 0,
    });
  }

  // ── SLIDE 2: Content — text + bullets ──────────────────────────────────────
  // Background: FFFFFF (white). Icon top-right. Single-line green title.
  // Rule after title. Body copy + bullets. Page number bottom-right.
  {
    const s = pres.addSlide();
    s.background = { color: C.white };
    ico(s);

    // Single-line title (green, DM Serif Display)
    s.addText("Section or Slide Title", {
      x: 0.5, y: 0.35, w: 11.8, h: 0.6,
      fontSize: 28, color: C.green, fontFace: "DM Serif Display", margin: 0,
    });

    rule(s, 0.5, 1.05, 12.3);

    // Body copy
    s.addText("Opening paragraph or context sentence goes here. Keep it to 2–3 lines maximum so the slide breathes.", {
      x: 0.5, y: 1.2, w: 12.3, h: 0.7,
      fontSize: 13, color: C.body, fontFace: "Lato",
    });

    // Bullets
    s.addText([
      { text: "First bullet point with supporting detail", options: { bullet: true, breakLine: true } },
      { text: "Second bullet point with supporting detail", options: { bullet: true, breakLine: true } },
      { text: "Third bullet point with supporting detail", options: { bullet: true, breakLine: true } },
      { text: "Fourth bullet point with supporting detail", options: { bullet: true } },
    ], {
      x: 0.5, y: 2.1, w: 12.3, h: 2.5,
      fontSize: 13, color: C.body, fontFace: "Lato",
      paraSpaceAfter: 6,
    });

    // Counter / label in salmonDk
    s.addText("01", {
      x: 12.3, y: 1.2, w: 0.6, h: 0.5,
      fontSize: 22, color: C.salmonDk, fontFace: "DM Serif Display",
      align: "right", margin: 0,
    });

    pgn(s, 2);
  }

  // ── SLIDE 3: Content — two columns ─────────────────────────────────────────
  // Background: FFFFFF. Icon top-right. Two-line title. Two equal columns.
  {
    const s = pres.addSlide();
    s.background = { color: C.white };
    ico(s);

    twoLine(s, "Two-Column", "Layout Slide", 0.5, 0.3, 9);
    rule(s, 0.5, 1.65, 12.3);

    // Left column
    s.addText("Left Column Heading", {
      x: 0.5, y: 1.85, w: 5.8, h: 0.4,
      fontSize: 14, bold: true, color: C.dark, fontFace: "Lato", margin: 0,
    });
    s.addText("Left column body copy goes here. Write 3–5 sentences of supporting content for this column.", {
      x: 0.5, y: 2.35, w: 5.8, h: 2.5,
      fontSize: 12, color: C.body, fontFace: "Lato",
    });

    // Vertical divider
    s.addShape("line", {
      x: 6.67, y: 1.85, w: 0, h: 4.5,
      line: { color: C.salmon, width: 0.65 },
    });

    // Right column
    s.addText("Right Column Heading", {
      x: 7.0, y: 1.85, w: 5.8, h: 0.4,
      fontSize: 14, bold: true, color: C.dark, fontFace: "Lato", margin: 0,
    });
    s.addText("Right column body copy goes here. Write 3–5 sentences of supporting content for this column.", {
      x: 7.0, y: 2.35, w: 5.8, h: 2.5,
      fontSize: 12, color: C.body, fontFace: "Lato",
    });

    pgn(s, 3);
  }

  // ── SLIDE 4: Content — data / stat callouts ─────────────────────────────────
  // Background: FFFFFF. Icon top-right. Single-line title. 3 stat cards.
  {
    const s = pres.addSlide();
    s.background = { color: C.white };
    ico(s);

    s.addText("Key Metrics or Stats", {
      x: 0.5, y: 0.35, w: 11.8, h: 0.6,
      fontSize: 28, color: C.green, fontFace: "DM Serif Display", margin: 0,
    });
    rule(s, 0.5, 1.05, 12.3);

    const stats = [
      { value: "00%",   label: "Stat Label One",   desc: "One sentence of context for this number." },
      { value: "$00M",  label: "Stat Label Two",   desc: "One sentence of context for this number." },
      { value: "00×",   label: "Stat Label Three", desc: "One sentence of context for this number." },
    ];

    stats.forEach((st, i) => {
      const x = 0.5 + i * 4.28;
      // Card background
      s.addShape("rect", {
        x, y: 1.4, w: 4.0, h: 4.8,
        fill: { color: C.bg },
        line: { color: C.salmon, width: 0.65 },
      });
      // Left accent bar
      s.addShape("rect", {
        x, y: 1.4, w: 0.07, h: 4.8,
        fill: { color: C.green }, line: { color: C.green },
      });
      // Big number
      s.addText(st.value, {
        x: x + 0.2, y: 1.6, w: 3.6, h: 1.2,
        fontSize: 52, color: C.green, fontFace: "DM Serif Display", margin: 0,
      });
      // Label
      s.addText(st.label.toUpperCase(), {
        x: x + 0.2, y: 2.85, w: 3.6, h: 0.35,
        fontSize: 9, bold: true, color: C.salmonDk,
        fontFace: "Lato", charSpacing: 1.5, margin: 0,
      });
      rule(s, x + 0.2, 3.3, 3.5);
      // Description
      s.addText(st.desc, {
        x: x + 0.2, y: 3.45, w: 3.6, h: 1.8,
        fontSize: 11, color: C.body, fontFace: "Lato",
      });
    });

    pgn(s, 4);
  }

  // ── SLIDE 5: Key Insight ───────────────────────────────────────────────────
  // Background: FFF7F5 (bg). Salmon left bar. Small flower top-right.
  // "KEY INSIGHT" label. Large pull-quote. Rule. Supporting copy.
  // NO icon (closing/insight slides use wordmark or nothing top-right).
  {
    const s = pres.addSlide();
    s.background = { color: C.bg };

    // Salmon left bar
    s.addShape("rect", {
      x: 0, y: 0, w: 0.18, h: 7.5,
      fill: { color: C.salmon }, line: { color: C.salmon },
    });

    // Small flower top-right, transparency 88
    if (fs.existsSync(ASSETS.smallFlower)) {
      s.addImage({
        path: ASSETS.smallFlower,
        x: 11.0, y: 0.1, w: 2.1, h: 2.1,
        transparency: 88,
      });
    }

    // "KEY INSIGHT" label
    s.addText("KEY INSIGHT", {
      x: 0.5, y: 0.9, w: 5, h: 0.3,
      fontSize: 10, bold: true, color: C.salmonDk,
      fontFace: "Lato", charSpacing: 3, margin: 0,
    });

    // Pull-quote — line 1 dark, line 2 green (same two-line pattern)
    s.addText("The insight headline", {
      x: 0.5, y: 1.4, w: 10.5, h: 0.85,
      fontSize: 44, color: C.dark, fontFace: "DM Serif Display", margin: 0,
    });
    s.addText("goes on this line.", {
      x: 0.5, y: 2.2, w: 10.5, h: 0.85,
      fontSize: 44, color: C.green, fontFace: "DM Serif Display", margin: 0,
    });

    rule(s, 0.5, 3.2, 5.5);

    // Supporting copy
    s.addText("Two to three sentences of supporting explanation. Keep it tight — this slide should land on the quote, not the copy. The copy is for the reader who wants evidence.", {
      x: 0.5, y: 3.4, w: 9.5, h: 2.0,
      fontSize: 14, color: C.body, fontFace: "Lato",
      lineSpacingMultiple: 1.4,
    });

    pgn(s, 5);
  }

  // ── SLIDE 6: Closing ───────────────────────────────────────────────────────
  // Background: FFF7F5 (bg). Salmon left bar. Big flower top-right.
  // Full wordmark top-RIGHT (not top-left like cover).
  // Closing headline. Rule. Action list or tagline. NO page number.
  {
    const s = pres.addSlide();
    s.background = { color: C.bg };

    // Salmon left bar
    s.addShape("rect", {
      x: 0, y: 0, w: 0.18, h: 7.5,
      fill: { color: C.salmon }, line: { color: C.salmon },
    });

    // Big flower top-right, transparency 88
    if (fs.existsSync(ASSETS.bigFlower)) {
      s.addImage({
        path: ASSETS.bigFlower,
        x: 10.5, y: -1.0, w: 4.0, h: 4.0,
        transparency: 88,
      });
    }

    // Full wordmark top-RIGHT on closing slide
    if (fs.existsSync(ASSETS.logo)) {
      s.addImage({ path: ASSETS.logo, x: 11.0, y: 0.3, w: 1.8, h: 0.55 });
    } else {
      s.addText("BlossomUp", {
        x: 10.5, y: 0.3, w: 2.6, h: 0.55,
        fontSize: 16, bold: true, color: C.green,
        fontFace: "DM Serif Display", align: "right", margin: 0,
      });
    }

    // Closing headline
    twoLine(s, "Closing line one", "closing line two.", 0.5, 1.5, 9.5);

    rule(s, 0.5, 2.85, 5.5);

    // Tagline or action list
    s.addText("Supporting closing sentence or next-step summary goes here.", {
      x: 0.5, y: 3.05, w: 9, h: 0.55,
      fontSize: 15, color: C.body, fontFace: "Lato", italic: true, margin: 0,
    });

    // Optional: numbered action list
    const actions = [
      "First action or takeaway",
      "Second action or takeaway",
      "Third action or takeaway",
    ];
    actions.forEach((a, i) => {
      s.addText([
        { text: `${i + 1}.  `, options: { bold: true, color: C.green } },
        { text: a, options: { color: C.body } },
      ], {
        x: 0.5, y: 3.85 + i * 0.62, w: 9, h: 0.55,
        fontSize: 14, fontFace: "Lato",
      });
    });

    // Footer metadata bottom-left
    s.addText("Month YYYY  ·  BlossomUp", {
      x: 0.5, y: 7.05, w: 5, h: 0.28,
      fontSize: 9, color: C.muted, fontFace: "Lato", margin: 0,
    });
  }

  await pres.writeFile({ fileName: "example-deck.pptx" });
  console.log("Reference deck written: example-deck.pptx");
}

buildDeck().catch(console.error);
