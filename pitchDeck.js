"use strict";
const path = require("path");
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");

// ── PALETTE ──────────────────────────────────────────────────────────────────
const BLACK      = "0A0A0A";
const DEEP       = "110D1E";   // very dark purple-black for content bg
const GOLD       = "C9A84C";
const GOLD_LIGHT = "E8D5A3";
const GOLD_DARK  = "8B6914";
const PURPLE     = "7B52AB";
const PURPLE_LT  = "A882D4";
const WHITE      = "FFFFFF";
const OFFWHITE   = "F0EBE1";
const GREY       = "888888";

// ── ICON HELPER ──────────────────────────────────────────────────────────────
const { FaRecycle, FaLeaf, FaUsers, FaChartLine, FaGem, FaStar,
        FaGlobe, FaHandshake, FaMoneyBillWave, FaBullseye } = require("react-icons/fa");

async function icon(IconComp, color = WHITE, size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComp, { color: `#${color}`, size: String(size) })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// ── SLIDE HELPERS ─────────────────────────────────────────────────────────────
function darkBg(slide) { slide.background = { color: DEEP }; }
function blackBg(slide) { slide.background = { color: BLACK }; }

// Gold horizontal rule
function goldRule(slide, x, y, w) {
  slide.addShape("rect", { x, y, w, h: 0.03, fill: { color: GOLD } });
}

// Section label (small caps-style uppercase label)
function sectionLabel(slide, text, x, y) {
  slide.addText(text.toUpperCase(), {
    x, y, w: 9, h: 0.3,
    fontSize: 9, fontFace: "Trebuchet MS", color: GOLD,
    charSpacing: 4, bold: true, margin: 0
  });
}

// Slide title
function slideTitle(slide, text, x, y, w = 9) {
  slide.addText(text, {
    x, y, w, h: 0.8,
    fontSize: 30, fontFace: "Georgia", color: WHITE,
    bold: true, margin: 0
  });
}

// Stat callout box
function statBox(slide, number, label, x, y, w = 2.1) {
  slide.addShape("rect", { x, y, w, h: 1.5,
    fill: { color: PURPLE, transparency: 15 },
    line: { color: GOLD, width: 1.2 }
  });
  slide.addText(number, { x, y: y + 0.15, w, h: 0.75,
    fontSize: 34, fontFace: "Georgia", color: GOLD,
    bold: true, align: "center", margin: 0
  });
  slide.addText(label, { x, y: y + 0.9, w, h: 0.5,
    fontSize: 10, fontFace: "Trebuchet MS", color: OFFWHITE,
    align: "center", margin: 0
  });
}

// Body bullet
function addBullets(slide, items, x, y, w, h) {
  const runs = items.map((item, i) => ({
    text: item,
    options: { bullet: true, breakLine: i < items.length - 1 }
  }));
  slide.addText(runs, {
    x, y, w, h,
    fontSize: 13, fontFace: "Trebuchet MS", color: OFFWHITE,
    paraSpaceAfter: 5, lineSpacingMultiple: 1.2
  });
}

// Small caption
function caption(slide, text, x, y, w) {
  slide.addText(text, { x, y, w, h: 0.25,
    fontSize: 9, fontFace: "Trebuchet MS", color: GREY, align: "center", margin: 0 });
}

// Photo placeholder frame (for MVP slide)
function photoFrame(slide, x, y, w, h, label, sub) {
  // Outer gold border
  slide.addShape("rect", { x, y, w, h,
    fill: { color: "1E1530" },
    line: { color: GOLD, width: 1.5 }
  });
  // Inner gold corner accents (top-left)
  slide.addShape("rect", { x: x, y: y, w: 0.18, h: 0.025, fill: { color: GOLD } });
  slide.addShape("rect", { x: x, y: y, w: 0.025, h: 0.18, fill: { color: GOLD } });
  // top-right
  slide.addShape("rect", { x: x + w - 0.18, y: y, w: 0.18, h: 0.025, fill: { color: GOLD } });
  slide.addShape("rect", { x: x + w - 0.025, y: y, w: 0.025, h: 0.18, fill: { color: GOLD } });
  // bottom-left
  slide.addShape("rect", { x: x, y: y + h - 0.025, w: 0.18, h: 0.025, fill: { color: GOLD } });
  slide.addShape("rect", { x: x, y: y + h - 0.18, w: 0.025, h: 0.18, fill: { color: GOLD } });
  // bottom-right
  slide.addShape("rect", { x: x + w - 0.18, y: y + h - 0.025, w: 0.18, h: 0.025, fill: { color: GOLD } });
  slide.addShape("rect", { x: x + w - 0.025, y: y + h - 0.18, w: 0.025, h: 0.18, fill: { color: GOLD } });

  // Placeholder icon area
  slide.addText("[ Photo ]", { x, y: y + h * 0.35, w, h: 0.3,
    fontSize: 9, fontFace: "Trebuchet MS", color: GOLD_DARK,
    align: "center", italic: true, margin: 0
  });
  // Label
  slide.addText(label, { x, y: y + h - 0.55, w, h: 0.3,
    fontSize: 11, fontFace: "Georgia", color: GOLD,
    align: "center", bold: true, margin: 0
  });
  if (sub) {
    slide.addText(sub, { x, y: y + h - 0.28, w, h: 0.22,
      fontSize: 9, fontFace: "Trebuchet MS", color: OFFWHITE,
      align: "center", margin: 0
    });
  }
}

// ── MAIN ─────────────────────────────────────────────────────────────────────
(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title  = "Reformed Creations — Investor Pitch Deck";
  pres.author = "Samaa Shariff";

  // Pre-render icons
  const icRecycle = await icon(FaRecycle, GOLD);
  const icLeaf    = await icon(FaLeaf, GOLD);
  const icUsers   = await icon(FaUsers, GOLD);
  const icChart   = await icon(FaChartLine, GOLD);
  const icGem     = await icon(FaGem, GOLD);
  const icGlobe   = await icon(FaGlobe, GOLD);
  const icHand    = await icon(FaHandshake, GOLD);
  const icMoney   = await icon(FaMoneyBillWave, GOLD);
  const icBull    = await icon(FaBullseye, GOLD);
  const icStar    = await icon(FaStar, GOLD);

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 1 — COVER
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    blackBg(s);

    // Left accent bar
    s.addShape("rect", { x: 0, y: 0, w: 0.1, h: 5.625, fill: { color: GOLD } });

    // Background subtle circle decoration top-right
    s.addShape("oval", { x: 7.2, y: -1.5, w: 4, h: 4,
      fill: { color: PURPLE, transparency: 75 }, line: { color: PURPLE, width: 0 }
    });
    s.addShape("oval", { x: 7.8, y: -0.8, w: 2.5, h: 2.5,
      fill: { color: GOLD, transparency: 88 }, line: { color: GOLD, width: 0 }
    });

    // Eyebrow
    s.addText("INVESTOR PITCH DECK  ·  2026", {
      x: 0.45, y: 0.7, w: 9, h: 0.3,
      fontSize: 9, fontFace: "Trebuchet MS", color: GOLD,
      charSpacing: 5, bold: true, margin: 0
    });

    // Company name
    s.addText("Reformed", {
      x: 0.45, y: 1.15, w: 9, h: 1.05,
      fontSize: 72, fontFace: "Georgia", color: WHITE,
      bold: true, margin: 0
    });
    s.addText("Creations", {
      x: 0.45, y: 2.1, w: 9, h: 1.05,
      fontSize: 72, fontFace: "Georgia", color: GOLD,
      bold: true, margin: 0
    });

    // Tagline
    s.addText("From Waste to Wonder — Jewellery with a Story", {
      x: 0.45, y: 3.3, w: 7.5, h: 0.4,
      fontSize: 16, fontFace: "Trebuchet MS", color: OFFWHITE,
      italic: true, margin: 0
    });

    goldRule(s, 0.45, 3.85, 4.5);

    // Bottom info row
    s.addText("Samaa Shariff  ·  Co-Founder & CEO", {
      x: 0.45, y: 4.15, w: 5, h: 0.3,
      fontSize: 11, fontFace: "Trebuchet MS", color: GREY, margin: 0
    });
    s.addText("Kilifi, Kenya  ·  samaa@reformedcreations.co.ke", {
      x: 0.45, y: 4.48, w: 6, h: 0.3,
      fontSize: 11, fontFace: "Trebuchet MS", color: GREY, margin: 0
    });

    // Diamond decorations
    for (let i = 0; i < 5; i++) {
      s.addShape("rect", { x: 0.45 + i * 0.35, y: 4.05, w: 0.07, h: 0.07,
        fill: { color: GOLD, transparency: 60 }, rotate: 45
      });
    }
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 2 — THE PROBLEM
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "The Problem", 0.5, 0.3);
    slideTitle(s, "Kenya's Coast Has a Plastic Crisis", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    // Two columns
    // Left: stats
    const stats = [
      ["8M+", "tonnes of plastic enter oceans globally each year"],
      ["80%", "of marine plastic pollution originates on land"],
      ["Kilifi", "a coastal community with no formal plastic recycling solution"],
    ];

    let sy = 1.65;
    for (const [num, lbl] of stats) {
      s.addShape("rect", { x: 0.5, y: sy, w: 4.2, h: 0.82,
        fill: { color: PURPLE, transparency: 80 },
        line: { color: GOLD, width: 1 }
      });
      s.addText(num, { x: 0.65, y: sy + 0.08, w: 1.2, h: 0.5,
        fontSize: 26, fontFace: "Georgia", color: GOLD, bold: true, margin: 0 });
      s.addText(lbl, { x: 1.9, y: sy + 0.16, w: 2.7, h: 0.5,
        fontSize: 12, fontFace: "Trebuchet MS", color: OFFWHITE, valign: "middle", margin: 0 });
      sy += 0.98;
    }

    // Right: context text
    s.addText("Meanwhile, the fashion accessories\nmarket keeps growing — but the gap\nbetween eco-values and eco-products\nremains wide open.", {
      x: 5.3, y: 1.65, w: 4.2, h: 1.6,
      fontSize: 14.5, fontFace: "Georgia", color: OFFWHITE,
      italic: true, valign: "middle", margin: 0, lineSpacingMultiple: 1.5
    });

    goldRule(s, 5.3, 3.35, 4.2);
    s.addText("No business in the Kilifi–Mombasa region currently\naddresses plastic waste through eco-fashion.", {
      x: 5.3, y: 3.5, w: 4.2, h: 0.8,
      fontSize: 12, fontFace: "Trebuchet MS", color: GOLD_LIGHT, margin: 0, lineSpacingMultiple: 1.4
    });

    // Decorative
    s.addImage({ data: icRecycle, x: 5.05, y: 1.55, w: 0.35, h: 0.35 });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 3 — OUR SOLUTION
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Our Solution", 0.5, 0.3);
    slideTitle(s, "Recycled Plastic, Transformed into Jewellery", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    const items = [
      [icRecycle, "Collect", "Plastic waste sourced at zero cost from the Kilifi coastal community by our local collector team."],
      [icGem,     "Craft",   "Handcrafted into unique jewellery, key holders and charms using artisanal techniques."],
      [icHand,    "Connect", "Sold direct-to-consumer via social media and to boutique retail partners across the Kenyan coast."],
      [icLeaf,    "Impact",  "Every piece sold = plastic diverted from the ocean + income for local youth in Kilifi."],
    ];

    items.forEach(([ic, title, desc], i) => {
      const x = 0.45 + i * 2.35;
      s.addShape("rect", { x, y: 1.65, w: 2.15, h: 3.3,
        fill: { color: "1E1530", transparency: 0 },
        line: { color: GOLD, width: 1 }
      });
      s.addImage({ data: ic, x: x + 0.83, y: 1.85, w: 0.5, h: 0.5 });
      s.addShape("rect", { x: x + 0.9, y: 2.45, w: 0.35, h: 0.03, fill: { color: GOLD } });
      s.addText(title, { x, y: 2.6, w: 2.15, h: 0.4,
        fontSize: 14, fontFace: "Georgia", color: GOLD,
        bold: true, align: "center", margin: 0
      });
      s.addText(desc, { x: x + 0.12, y: 3.1, w: 1.9, h: 1.7,
        fontSize: 10.5, fontFace: "Trebuchet MS", color: OFFWHITE,
        align: "center", margin: 0, lineSpacingMultiple: 1.35
      });
      // Step number
      s.addShape("oval", { x: x + 0.83, y: 4.62, w: 0.5, h: 0.5,
        fill: { color: GOLD_DARK }, line: { color: GOLD, width: 1 }
      });
      s.addText(String(i + 1), { x: x + 0.83, y: 4.62, w: 0.5, h: 0.5,
        fontSize: 13, fontFace: "Georgia", color: WHITE,
        bold: true, align: "center", valign: "middle", margin: 0
      });
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 4 — MVP: PRODUCT SHOWCASE (6 earring photos)
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    blackBg(s);

    // Full-width gold rule at top
    s.addShape("rect", { x: 0, y: 0, w: 10, h: 0.07, fill: { color: GOLD } });

    sectionLabel(s, "Minimum Viable Product  ·  Earring Collection", 0.5, 0.2);
    slideTitle(s, "Handcrafted. Recycled. Ready for Market.", 0.5, 0.5);

    // Subtitle
    s.addText("Every earring below is made from 100% recovered coastal plastic — zero virgin material.", {
      x: 0.5, y: 1.28, w: 9, h: 0.3,
      fontSize: 12, fontFace: "Trebuchet MS", color: PURPLE_LT, italic: true, margin: 0
    });

    // 6 photo frames: 3 columns × 2 rows
    const cols = [0.38, 3.6, 6.82];
    const rows = [1.72, 3.42];
    const fw = 2.8, fh = 1.58;

    const labels = [
      ["Ocean Hoops", "Teal & Blue tones"],
      ["Sunset Drops", "Warm amber tones"],
      ["Forest Studs", "Green & natural"],
      ["Coral Dangles", "Pink & coral tones"],
      ["Midnight Ovals", "Deep indigo & black"],
      ["Gold Coast Rounds", "Gold & cream tones"],
    ];

    labels.forEach(([title, sub], i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      photoFrame(s, cols[col], rows[row], fw, fh, title, sub);
    });

    // Bottom strip
    s.addShape("rect", { x: 0, y: 5.35, w: 10, h: 0.275, fill: { color: GOLD_DARK, transparency: 30 } });
    s.addText("Retail KES 200  ·  Wholesale KES 150  ·  Materials: 100% Recycled Coastal Plastic", {
      x: 0.5, y: 5.37, w: 9, h: 0.24,
      fontSize: 10, fontFace: "Trebuchet MS", color: GOLD_LIGHT,
      align: "center", margin: 0, charSpacing: 1
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 5 — BUSINESS MODEL
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Business Model", 0.5, 0.3);
    slideTitle(s, "How We Generate Revenue", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    // Products table
    const products = [
      ["Jewellery",    "KES 200", "KES 150", "200 pcs/month"],
      ["Key Holders",  "KES 150", "KES 110", "65 pcs/month"],
      ["Charms",       "KES 120", "KES 90",  "45 pcs/month"],
      ["Custom Orders","KES 220+","KES 175", "On request"],
    ];
    const colW = [2.6, 1.8, 1.8, 2.0];
    const headers = ["Product", "Retail Price", "Wholesale", "Volume"];
    const tableData = [
      headers.map(h => ({ text: h, options: { bold: true, color: WHITE, fill: { color: PURPLE }, fontSize: 11, fontFace: "Trebuchet MS" }})),
      ...products.map((row, ri) => row.map((cell, ci) => ({
        text: cell,
        options: { color: ci === 0 ? GOLD_LIGHT : OFFWHITE, fill: { color: ri % 2 === 0 ? "1A1030" : "140D25" }, fontSize: 11, fontFace: "Trebuchet MS" }
      })))
    ];
    s.addTable(tableData, { x: 0.5, y: 1.6, w: 8.2, colW,
      border: { pt: 0.5, color: GOLD_DARK }
    });

    // Channel & margin callouts
    s.addText("Sales Channels", {
      x: 0.5, y: 3.25, w: 3.8, h: 0.3,
      fontSize: 11, fontFace: "Trebuchet MS", color: GOLD, bold: true, margin: 0
    });
    addBullets(s, [
      "Direct B2C — Instagram, Facebook, WhatsApp",
      "Boutique B2B2C — 2 partners, growing to 7 by Dec 2026",
      "E-Commerce — website launching Q3 2026",
    ], 0.5, 3.55, 4.1, 1.5);

    // Margin box
    s.addShape("rect", { x: 5.2, y: 3.2, w: 4.3, h: 2.0,
      fill: { color: PURPLE, transparency: 75 },
      line: { color: GOLD, width: 1.5 }
    });
    s.addText("~50%", { x: 5.2, y: 3.35, w: 4.3, h: 0.75,
      fontSize: 50, fontFace: "Georgia", color: GOLD,
      bold: true, align: "center", margin: 0
    });
    s.addText("Gross Margin", { x: 5.2, y: 4.1, w: 4.3, h: 0.3,
      fontSize: 12, fontFace: "Trebuchet MS", color: OFFWHITE,
      align: "center", margin: 0
    });
    s.addText("Raw material is FREE — plastic waste\ncollected at zero cost from the community", {
      x: 5.2, y: 4.42, w: 4.3, h: 0.6,
      fontSize: 9.5, fontFace: "Trebuchet MS", color: GREY,
      align: "center", italic: true, margin: 0
    });
    s.addImage({ data: icMoney, x: 5.05, y: 3.22, w: 0.3, h: 0.3 });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 6 — MARKET OPPORTUNITY
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Market Opportunity", 0.5, 0.3);
    slideTitle(s, "A Large Market, Underserved Niche", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    const stats2 = [
      ["KES 50B+", "Kenya fashion\naccessories market"],
      ["1.5M+",    "Coastal visitors\nper year"],
      ["Zero",     "Direct competitors\nin our niche"],
      ["USD 15B",  "Global eco-fashion\nby 2030"],
    ];
    stats2.forEach(([num, lbl], i) => {
      statBox(s, num, lbl, 0.4 + i * 2.35, 1.6, 2.1);
    });

    s.addText("Target Segments", {
      x: 0.5, y: 3.35, w: 4, h: 0.35,
      fontSize: 13, fontFace: "Georgia", color: GOLD, bold: true, margin: 0
    });
    addBullets(s, [
      "Women 18–35, eco-conscious, middle-income Kenyan coast",
      "Boutique retailers seeking differentiated eco-stock",
      "Coastal tourism (hotels, gift shops, souvenir markets)",
      "Corporate gifting & NGO promotional merchandise",
    ], 0.5, 3.72, 4.4, 1.7);

    s.addShape("rect", { x: 5.3, y: 3.35, w: 4.2, h: 2.1,
      fill: { color: "1E1530" }, line: { color: GOLD_DARK, width: 1 }
    });
    s.addImage({ data: icGlobe, x: 5.5, y: 3.5, w: 0.4, h: 0.4 });
    s.addText("First-Mover Advantage", {
      x: 5.95, y: 3.5, w: 3.3, h: 0.4,
      fontSize: 13, fontFace: "Georgia", color: GOLD, bold: true, margin: 0
    });
    s.addText("Reformed Creations is the only business in\nthe Kilifi–Mombasa region producing jewellery\nfrom recycled coastal plastic. We own this\nniche — and we intend to build it.", {
      x: 5.5, y: 4.0, w: 3.8, h: 1.3,
      fontSize: 11.5, fontFace: "Trebuchet MS", color: OFFWHITE,
      margin: 0, lineSpacingMultiple: 1.4
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 7 — TRACTION
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Traction", 0.5, 0.3);
    slideTitle(s, "Real Revenue. Zero External Funding.", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    const tractionStats = [
      ["Nov 2024", "First sale made"],
      [">50%",     "Revenue growth in first 18 months"],
      ["KES 150K", "Monthly revenue target — Dec 2026"],
      ["5",        "Full-time & part-time jobs created"],
      ["310+",     "Pieces produced per month"],
      ["100%",     "Self-funded — no debt, no grants"],
    ];

    tractionStats.forEach(([num, lbl], i) => {
      const col = i % 3;
      const row = Math.floor(i / 3);
      const x = 0.4 + col * 3.1;
      const y = 1.65 + row * 1.6;
      s.addShape("rect", { x, y, w: 2.85, h: 1.35,
        fill: { color: "1A1030" },
        line: { color: i < 3 ? GOLD : PURPLE_LT, width: 1.2 }
      });
      s.addText(num, { x, y: y + 0.12, w: 2.85, h: 0.7,
        fontSize: 26, fontFace: "Georgia", color: i < 3 ? GOLD : PURPLE_LT,
        bold: true, align: "center", margin: 0
      });
      s.addText(lbl, { x, y: y + 0.82, w: 2.85, h: 0.42,
        fontSize: 10, fontFace: "Trebuchet MS", color: OFFWHITE,
        align: "center", margin: 0
      });
    });

    s.addText("Bootstrapped from Day 1. Every shilling of growth has been earned.", {
      x: 0.5, y: 5.1, w: 9, h: 0.28,
      fontSize: 11.5, fontFace: "Georgia", color: GOLD_LIGHT,
      italic: true, align: "center", margin: 0
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 8 — FINANCIAL PROJECTIONS
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Financial Projections", 0.5, 0.3);
    slideTitle(s, "Profitable from Year 1", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    // Bar chart — Revenue & Net Income Y1-Y5
    s.addChart(pres.charts.BAR, [
      {
        name: "Revenue (KES '000)",
        labels: ["Y1 2026", "Y2 2027", "Y3 2028", "Y4 2029", "Y5 2030"],
        values: [879, 1140, 1479, 1900, 2409]
      },
      {
        name: "Net Income (KES '000)",
        labels: ["Y1 2026", "Y2 2027", "Y3 2028", "Y4 2029", "Y5 2030"],
        values: [156, 351, 544, 872, 1271]
      }
    ], {
      x: 0.4, y: 1.6, w: 5.8, h: 3.6,
      barDir: "col",
      chartColors: [GOLD, PURPLE],
      chartArea: { fill: { color: "15102A" } },
      plotArea: { fill: { color: "15102A" } },
      catAxisLabelColor: GREY,
      valAxisLabelColor: GREY,
      catAxisLineShow: false,
      valGridLine: { color: "2A2040", size: 0.5 },
      catGridLine: { style: "none" },
      showValue: false,
      showLegend: true,
      legendPos: "b",
      legendFontColor: OFFWHITE,
      legendFontSize: 10,
      showTitle: false,
    });

    // Key metrics on right
    const metrics = [
      ["KES 879K", "Revenue Year 1"],
      ["KES 156K", "Net Income Year 1"],
      ["~50%",     "Gross Margin"],
      ["KES 6.3M", "Revenue Year 10"],
    ];
    metrics.forEach(([val, lbl], i) => {
      const y = 1.6 + i * 0.93;
      s.addShape("rect", { x: 6.5, y, w: 3.0, h: 0.8,
        fill: { color: i % 2 === 0 ? "1E1530" : "150E28" },
        line: { color: i < 2 ? GOLD : PURPLE_LT, width: 0.8 }
      });
      s.addText(val, { x: 6.5, y: y + 0.04, w: 3.0, h: 0.42,
        fontSize: 22, fontFace: "Georgia", color: i < 2 ? GOLD : PURPLE_LT,
        bold: true, align: "center", margin: 0
      });
      s.addText(lbl, { x: 6.5, y: y + 0.48, w: 3.0, h: 0.26,
        fontSize: 9.5, fontFace: "Trebuchet MS", color: OFFWHITE,
        align: "center", margin: 0
      });
    });

    s.addText("All KES '000  ·  Financed 100% from equity & retained profits  ·  No debt required", {
      x: 0.4, y: 5.28, w: 9.2, h: 0.24,
      fontSize: 9, fontFace: "Trebuchet MS", color: GREY, align: "center", margin: 0
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 9 — TEAM
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    darkBg(s);
    sectionLabel(s, "Team", 0.5, 0.3);
    slideTitle(s, "Mission-Driven. Complementary. Committed.", 0.5, 0.6);
    goldRule(s, 0.5, 1.42, 9);

    const team = [
      {
        name: "Samaa Shariff",
        role: "Co-Founder & CEO",
        desc: "Leads sales, marketing, strategy and finance. Responsible for boutique partner growth and national expansion."
      },
      {
        name: "Fridah Santa",
        role: "Co-Founder & Operations Lead",
        desc: "Manages all production, plastic collection, quality control and logistics operations."
      },
      {
        name: "Gilbert Ashivaka",
        role: "Delivery & Fulfilment",
        desc: "Full-time. Handles all order delivery, boutique runs and collection logistics."
      },
      {
        name: "Collectors × 2",
        role: "Plastic Sourcing",
        desc: "Agness Kananu & Fahad Hadi. Part-time. Source, sort and deliver raw plastic from community collection points."
      },
    ];

    team.forEach((m, i) => {
      const col = i % 2;
      const row = Math.floor(i / 2);
      const x = 0.4 + col * 4.75;
      const y = 1.65 + row * 1.7;
      s.addShape("rect", { x, y, w: 4.4, h: 1.55,
        fill: { color: "1A1030" },
        line: { color: col === 0 ? GOLD : PURPLE_LT, width: 1 }
      });
      // Colour side bar
      s.addShape("rect", { x, y, w: 0.07, h: 1.55,
        fill: { color: col === 0 ? GOLD : PURPLE_LT }
      });
      // Avatar circle
      s.addShape("oval", { x: x + 0.18, y: y + 0.42, w: 0.65, h: 0.65,
        fill: { color: col === 0 ? GOLD_DARK : "4A2880" },
        line: { color: col === 0 ? GOLD : PURPLE_LT, width: 1 }
      });
      s.addText(m.name[0], { x: x + 0.18, y: y + 0.42, w: 0.65, h: 0.65,
        fontSize: 18, fontFace: "Georgia", color: WHITE,
        bold: true, align: "center", valign: "middle", margin: 0
      });
      // Name & role
      s.addText(m.name, { x: x + 0.95, y: y + 0.14, w: 3.3, h: 0.35,
        fontSize: 13, fontFace: "Georgia", color: col === 0 ? GOLD : PURPLE_LT,
        bold: true, margin: 0
      });
      s.addText(m.role, { x: x + 0.95, y: y + 0.49, w: 3.3, h: 0.28,
        fontSize: 9.5, fontFace: "Trebuchet MS", color: GOLD_LIGHT,
        italic: true, margin: 0
      });
      s.addText(m.desc, { x: x + 0.95, y: y + 0.8, w: 3.3, h: 0.62,
        fontSize: 9.5, fontFace: "Trebuchet MS", color: OFFWHITE,
        margin: 0, lineSpacingMultiple: 1.3
      });
    });
  }

  // ───────────────────────────────────────────────────────────────────────────
  // SLIDE 10 — THE ASK / CLOSING
  // ───────────────────────────────────────────────────────────────────────────
  {
    const s = pres.addSlide();
    blackBg(s);

    // Right accent bar
    s.addShape("rect", { x: 9.9, y: 0, w: 0.1, h: 5.625, fill: { color: GOLD } });

    // BG decoration
    s.addShape("oval", { x: -1.5, y: 3.0, w: 4, h: 4,
      fill: { color: PURPLE, transparency: 80 }, line: { color: PURPLE, width: 0 }
    });

    sectionLabel(s, "The Opportunity", 0.5, 0.3);
    s.addText("Join Us in Building", {
      x: 0.5, y: 0.62, w: 9, h: 0.7,
      fontSize: 44, fontFace: "Georgia", color: WHITE, bold: true, margin: 0
    });
    s.addText("East Africa's Leading Eco-Jewellery Brand", {
      x: 0.5, y: 1.32, w: 9, h: 0.7,
      fontSize: 44, fontFace: "Georgia", color: GOLD, bold: true, margin: 0
    });

    goldRule(s, 0.5, 2.12, 6);

    // Use of funds
    const uses = [
      [icGlobe, "KES 91K", "E-Commerce Website + M-PESA Integration"],
      [icUsers, "KES 50K", "Expand Collector & Production Team"],
      [icChart, "KES 30K", "National Marketing Campaign"],
      [icBull,  "KES 20K", "Business Registration + Accounting Setup"],
    ];
    uses.forEach(([ic, amt, lbl], i) => {
      const y = 2.35 + i * 0.68;
      s.addImage({ data: ic, x: 0.5, y: y + 0.05, w: 0.28, h: 0.28 });
      s.addText(amt, { x: 0.9, y, w: 1.2, h: 0.38,
        fontSize: 14, fontFace: "Georgia", color: GOLD, bold: true, margin: 0
      });
      s.addText(lbl, { x: 2.1, y: y + 0.04, w: 5.0, h: 0.32,
        fontSize: 12, fontFace: "Trebuchet MS", color: OFFWHITE, margin: 0
      });
    });

    // Right CTA box
    s.addShape("rect", { x: 6.5, y: 2.25, w: 3.1, h: 2.85,
      fill: { color: PURPLE, transparency: 20 },
      line: { color: GOLD, width: 2 }
    });
    s.addText("KES 191K", {
      x: 6.5, y: 2.45, w: 3.1, h: 0.75,
      fontSize: 34, fontFace: "Georgia", color: GOLD,
      bold: true, align: "center", margin: 0
    });
    s.addText("Seed Ask", {
      x: 6.5, y: 3.2, w: 3.1, h: 0.32,
      fontSize: 13, fontFace: "Trebuchet MS", color: OFFWHITE,
      align: "center", margin: 0
    });
    goldRule(s, 6.75, 3.62, 2.6);
    s.addText("~USD 1,470", {
      x: 6.5, y: 3.72, w: 3.1, h: 0.32,
      fontSize: 12, fontFace: "Trebuchet MS", color: GOLD_LIGHT,
      align: "center", margin: 0
    });
    s.addText("100% funded from personal\nsavings — demonstrating\ncomplete founder commitment.", {
      x: 6.5, y: 4.12, w: 3.1, h: 0.82,
      fontSize: 10, fontFace: "Trebuchet MS", color: GREY,
      align: "center", italic: true, margin: 0, lineSpacingMultiple: 1.3
    });

    // Footer
    goldRule(s, 0.5, 5.05, 9);
    s.addText("samaa@reformedcreations.co.ke  ·  Kilifi, Kenya  ·  \"From Waste to Wonder\"", {
      x: 0.5, y: 5.2, w: 9, h: 0.28,
      fontSize: 10.5, fontFace: "Trebuchet MS", color: GREY,
      align: "center", margin: 0
    });
  }

  await pres.writeFile({ fileName: path.join(process.cwd(), "Reformed_Creations_Pitch_Deck.pptx") });
  console.log("Done ✓");
})().catch(e => { console.error(e); process.exit(1); });