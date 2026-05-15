const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageBreak, LevelFormat, VerticalAlign, PageNumber, Header, Footer,
  TabStopType, TabStopPosition
} = require('docx');
const fs = require('fs');

// ─── COLOR PALETTE ───────────────────────────────────────────────
const C = {
  brand:    "1A1A2E",   // deep navy
  accent:   "E94560",   // bold red-pink
  gold:     "F5A623",   // warm amber
  teal:     "0F3460",   // dark teal
  light:    "F7F7F7",   // off-white bg
  mid:      "DADADA",   // divider grey
  white:    "FFFFFF",
  darkText: "1A1A2E",
  bodyText: "2D2D2D",
  subtle:   "666666",
  green:    "27AE60",
  tier1bg:  "EBF5FB",
  tier2bg:  "FEF9E7",
  tier3bg:  "FDEDEC",
  tierbdr1: "2E86C1",
  tierbdr2: "D4AC0D",
  tierbdr3: "C0392B",
};

// ─── HELPERS ─────────────────────────────────────────────────────

function spacer(before = 0, after = 160) {
  return new Paragraph({ spacing: { before, after }, children: [] });
}

function divider(color = C.mid) {
  return new Paragraph({
    spacing: { before: 80, after: 80 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 4, color, space: 1 } },
    children: [],
  });
}

function coverTitle(text) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 160 },
    children: [new TextRun({ text, font: "Arial", size: 72, bold: true, color: C.white })],
  });
}

function coverSub(text, size = 28) {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 120 },
    children: [new TextRun({ text, font: "Arial", size, color: C.mid })],
  });
}

function h1(text) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 360, after: 160 },
    border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: C.accent, space: 2 } },
    children: [new TextRun({ text, font: "Arial", size: 36, bold: true, color: C.brand })],
  });
}

function h2(text, color = C.teal) {
  return new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 240, after: 120 },
    children: [new TextRun({ text, font: "Arial", size: 28, bold: true, color })],
  });
}

function h3(text) {
  return new Paragraph({
    spacing: { before: 180, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 24, bold: true, color: C.accent })],
  });
}

function body(text, bold = false) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold, color: C.bodyText })],
  });
}

function bodyMixed(...runs) {
  return new Paragraph({
    spacing: { before: 60, after: 80 },
    children: runs.map(r =>
      new TextRun({ text: r.text, font: "Arial", size: 22, bold: r.bold || false, color: r.color || C.bodyText })
    ),
  });
}

function bullet(text, bold = false, color = C.bodyText) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { before: 40, after: 60 },
    children: [new TextRun({ text, font: "Arial", size: 22, bold, color })],
  });
}

function numberedItem(text, ref = "numbers") {
  return new Paragraph({
    numbering: { reference: ref, level: 0 },
    spacing: { before: 60, after: 80 },
    children: [new TextRun({ text, font: "Arial", size: 22, color: C.bodyText })],
  });
}

function badge(label, value, labelColor = C.accent) {
  return bodyMixed(
    { text: label + ": ", bold: true, color: labelColor },
    { text: value, bold: false, color: C.bodyText }
  );
}

function callout(lines, bgColor, borderColor) {
  const rows = lines.map(line =>
    new TableRow({
      children: [
        new TableCell({
          borders: {
            top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE },
            right: { style: BorderStyle.NONE },
            left: { style: BorderStyle.SINGLE, size: 12, color: borderColor },
          },
          shading: { fill: bgColor, type: ShadingType.CLEAR },
          margins: { top: 80, bottom: 80, left: 180, right: 180 },
          width: { size: 9360, type: WidthType.DXA },
          children: [new Paragraph({
            spacing: { before: 40, after: 40 },
            children: [new TextRun({ text: line, font: "Arial", size: 22, color: C.bodyText })],
          })],
        }),
      ],
    })
  );
  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows,
    margins: { top: 80, bottom: 80 },
  });
}

function twoColRow(col1, col2, bg1 = C.light, bg2 = C.light) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: C.mid };
  const borders = { top: border, bottom: border, left: border, right: border };
  return new TableRow({
    children: [
      new TableCell({
        borders, shading: { fill: bg1, type: ShadingType.CLEAR },
        width: { size: 4680, type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: col1, font: "Arial", size: 20, color: C.bodyText })],
        })],
      }),
      new TableCell({
        borders, shading: { fill: bg2, type: ShadingType.CLEAR },
        width: { size: 4680, type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: col2, font: "Arial", size: 20, color: C.bodyText })],
        })],
      }),
    ],
  });
}

function headerRow(col1, col2) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: C.mid };
  const borders = { top: border, bottom: border, left: border, right: border };
  return new TableRow({
    tableHeader: true,
    children: [col1, col2].map(txt =>
      new TableCell({
        borders, shading: { fill: C.brand, type: ShadingType.CLEAR },
        width: { size: 4680, type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 140, right: 140 },
        children: [new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: txt, font: "Arial", size: 22, bold: true, color: C.white })],
        })],
      })
    ),
  });
}

function threeColHeader(c1, c2, c3) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: C.mid };
  const borders = { top: border, bottom: border, left: border, right: border };
  const w = [2600, 3500, 3260];
  return new TableRow({
    tableHeader: true,
    children: [c1, c2, c3].map((txt, i) =>
      new TableCell({
        borders, shading: { fill: C.brand, type: ShadingType.CLEAR },
        width: { size: w[i], type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: txt, font: "Arial", size: 20, bold: true, color: C.white })],
        })],
      })
    ),
  });
}

function threeColRow(c1, c2, c3, bg = C.white) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: C.mid };
  const borders = { top: border, bottom: border, left: border, right: border };
  const w = [2600, 3500, 3260];
  return new TableRow({
    children: [c1, c2, c3].map((txt, i) =>
      new TableCell({
        borders, shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: w[i], type: WidthType.DXA },
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [new TextRun({ text: txt, font: "Arial", size: 20, color: C.bodyText })],
        })],
      })
    ),
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// ─── TIER BOX ────────────────────────────────────────────────────

function tierBox(emoji, title, price, tag, items, bg, bdr) {
  const border = { style: BorderStyle.SINGLE, size: 1, color: bdr };
  const borders = { top: border, bottom: border, left: border, right: border };
  const contentRows = items.map(item =>
    new TableRow({
      children: [new TableCell({
        borders: {
          top: { style: BorderStyle.NONE }, bottom: { style: BorderStyle.NONE },
          left: { style: BorderStyle.SINGLE, size: 10, color: bdr },
          right: { style: BorderStyle.NONE },
        },
        shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        margins: { top: 40, bottom: 40, left: 200, right: 120 },
        children: [new Paragraph({
          spacing: { before: 30, after: 30 },
          children: [new TextRun({ text: "   " + item, font: "Arial", size: 21, color: C.bodyText })],
        })],
      })],
    })
  );

  return new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [9360],
    rows: [
      new TableRow({ children: [new TableCell({
        borders, shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        margins: { top: 120, bottom: 80, left: 200, right: 200 },
        children: [new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [
            new TextRun({ text: emoji + " " + title + "  ", font: "Arial", size: 28, bold: true, color: C.brand }),
            new TextRun({ text: price, font: "Arial", size: 28, bold: true, color: bdr }),
          ],
        })],
      })] }),
      new TableRow({ children: [new TableCell({
        borders: { top: border, bottom: { style: BorderStyle.NONE }, left: border, right: border },
        shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        margins: { top: 40, bottom: 60, left: 200, right: 200 },
        children: [new Paragraph({
          spacing: { before: 20, after: 20 },
          children: [new TextRun({ text: tag, font: "Arial", size: 20, italics: true, color: C.subtle })],
        })],
      })] }),
      ...contentRows,
      new TableRow({ children: [new TableCell({
        borders, shading: { fill: bg, type: ShadingType.CLEAR },
        width: { size: 9360, type: WidthType.DXA },
        margins: { top: 60, bottom: 80, left: 200, right: 200 },
        children: [new Paragraph({ children: [] })],
      })] }),
    ],
  });
}

// ─── BUILD DOCUMENT ──────────────────────────────────────────────

const numbering = {
  config: [
    {
      reference: "bullets",
      levels: [{
        level: 0, format: LevelFormat.BULLET, text: "\u2022", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    },
    {
      reference: "numbers",
      levels: [{
        level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    },
    {
      reference: "numbers2",
      levels: [{
        level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    },
    {
      reference: "numbers3",
      levels: [{
        level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    },
    {
      reference: "numbers4",
      levels: [{
        level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720, hanging: 360 } } },
      }],
    },
  ],
};

// ─── COVER SECTION ───────────────────────────────────────────────

const coverSection = {
  properties: {
    page: {
      size: { width: 12240, height: 15840 },
      margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 },
    },
  },
  children: [
    spacer(1440),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 80 },
      shading: { fill: C.accent, type: ShadingType.CLEAR },
      children: [new TextRun({ text: "  CONFIDENTIAL BUSINESS PLAYBOOK  ", font: "Arial", size: 20, color: C.white, bold: true })],
    }),
    spacer(200),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 120 },
      children: [new TextRun({ text: "WingMate", font: "Arial", size: 96, bold: true, color: C.brand })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 180 },
      children: [new TextRun({ text: "India's First Human + AI Dating & Matrimony Advisor", font: "Arial", size: 30, color: C.accent })],
    }),
    divider(C.mid),
    spacer(120),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 80 },
      children: [new TextRun({ text: "End-to-End Business Playbook", font: "Arial", size: 28, bold: true, color: C.teal })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 60 },
      children: [new TextRun({ text: "For Founders, Team Members & Potential Investors", font: "Arial", size: 22, color: C.subtle })],
    }),
    spacer(240),
    new Table({
      width: { size: 6000, type: WidthType.DXA },
      columnWidths: [2800, 3200],
      alignment: AlignmentType.CENTER,
      rows: [
        ["Prepared by", "Founder / MCS Graduate"],
        ["Location", "Bengaluru, India"],
        ["Stage", "Pre-Launch / Validation"],
        ["Date", "May 2026"],
        ["Version", "v1.0 — Full Playbook"],
      ].map(([l, v]) => {
        const border = { style: BorderStyle.SINGLE, size: 1, color: C.mid };
        const borders = { top: border, bottom: border, left: border, right: border };
        return new TableRow({
          children: [
            new TableCell({
              borders, shading: { fill: C.light, type: ShadingType.CLEAR },
              width: { size: 2800, type: WidthType.DXA },
              margins: { top: 80, bottom: 80, left: 140, right: 140 },
              children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: l, font: "Arial", size: 20, bold: true, color: C.brand })] })],
            }),
            new TableCell({
              borders, shading: { fill: C.white, type: ShadingType.CLEAR },
              width: { size: 3200, type: WidthType.DXA },
              margins: { top: 80, bottom: 80, left: 140, right: 140 },
              children: [new Paragraph({ spacing: { before: 40, after: 40 }, children: [new TextRun({ text: v, font: "Arial", size: 20, color: C.bodyText })] })],
            }),
          ],
        });
      }),
    }),
    spacer(400),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 40 },
      children: [new TextRun({ text: "This document is strictly confidential.", font: "Arial", size: 18, italics: true, color: C.subtle })],
    }),
  ],
};

// ─── MAIN CONTENT SECTION ─────────────────────────────────────────

const mainSection = {
  properties: {
    page: {
      size: { width: 12240, height: 15840 },
      margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 },
    },
  },
  headers: {
    default: new Header({
      children: [
        new Paragraph({
          tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
          border: { bottom: { style: BorderStyle.SINGLE, size: 4, color: C.mid, space: 1 } },
          spacing: { before: 0, after: 120 },
          children: [
            new TextRun({ text: "WingMate — Business Playbook", font: "Arial", size: 18, bold: true, color: C.brand }),
            new TextRun({ text: "\t", font: "Arial", size: 18 }),
            new TextRun({ text: "CONFIDENTIAL", font: "Arial", size: 18, color: C.accent }),
          ],
        }),
      ],
    }),
  },
  children: [

    // ─── SECTION 1: DO I UNDERSTAND? ──────────────────────────────
    h1("01  My Understanding of Your Vision"),

    body("Before building anything, here is what I have understood from our full conversation. Read this carefully — if anything is wrong, correct it before proceeding, because everything in this playbook is built on this foundation."),
    spacer(),

    h2("What You Want to Build"),
    bullet("A subscription-based digital service that helps men in India improve their dating and matrimony prospects."),
    bullet("The product is 80% AI and 20% real human reviewers — this human touch is your biggest differentiator."),
    bullet("Three service tiers: AI help (entry), real women reviewers (core), professional coaching (premium)."),
    bullet("You want to serve two markets: dating app users AND men navigating arranged marriage / matrimony."),
    bullet("Bootstrapped from Day 1 — no investor money needed to start."),
    bullet("Goal for Month 1-3: see growth potential and validation, not massive profit."),
    bullet("You are an MCS student with AI skills, full-time commitment, and zero initial budget."),
    spacer(),

    h2("What Problem You're Solving"),
    bullet("Most Indian men on dating apps and matrimony platforms have never received honest, structured feedback from a woman their own age."),
    bullet("Generic AI advice feels robotic and untrusted. Bro advice is biased. Paid coaches are expensive."),
    bullet("The gap: affordable, private, empathetic, human-first feedback — delivered at scale."),
    spacer(),

    h2("What Makes This Unique"),
    bullet("Real women (age-matched) give voice message reviews — something no competitor does at this price point."),
    bullet("It covers both dating apps (Tinder, Bumble, Hinge) AND matrimony platforms (Shaadi, Jeevansathi, BharatMatrimony)."),
    bullet("AI handles scale; humans handle nuance. This combo is nearly impossible to copy quickly."),
    spacer(),

    callout([
      "My Honest Assessment: This idea is genuinely good. The 'real girl review via voice message' is a",
      "differentiated product in a high-pain market. The matrimony angle adds a massive underserved segment.",
      "The risk is execution quality — specifically reviewer quality and consistency. If you nail that, you win.",
    ], "EBF5FB", "2E86C1"),

    pageBreak(),

    // ─── SECTION 2: PROBLEM & MARKET ──────────────────────────────
    h1("02  The Problem & Market Opportunity"),

    h2("The Core Problem"),
    body("3 out of 5 men on Indian dating and matrimony platforms are getting zero meaningful connections — not because they are bad people, but because they do not know how to present themselves. They have never received honest feedback from the perspective of a woman their age."),
    spacer(),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Dating App Market (India)", "Matrimony Market (India)"),
        twoColRow("80M+ active users on Tinder, Bumble, Hinge", "25M+ profiles on matrimony platforms", C.white, C.white),
        twoColRow("Average male gets <2 matches/week", "Avg. family-assisted match takes 18 months", C.light, C.light),
        twoColRow("Men outnumber women 3:1 on apps", "Massive anxiety around first impressions", C.white, C.white),
        twoColRow("No structured feedback mechanism exists", "No coaching exists for self-presentation", C.light, C.light),
      ],
    }),
    spacer(120),

    h2("Who Feels This Pain Most"),
    bullet("Men aged 21-32 on dating apps who get few or no matches"),
    bullet("Men aged 24-34 entering arranged marriage process for the first time"),
    bullet("College graduates who are smart but socially under-confident"),
    bullet("Men who have been rejected or ghosted and don't understand why"),
    bullet("First-generation urban professionals without a strong peer support network"),
    spacer(),

    h2("Why They'll Pay"),
    callout([
      "Dating and marriage are two of the highest-stakes decisions in any person's life.",
      "People spend thousands on wedding outfits but nothing on presenting themselves well.",
      "At Rs. 99-1,499/month, this is cheaper than one dinner out — for something that could",
      "change their relationship trajectory permanently.",
    ], "FEF9E7", "D4AC0D"),

    pageBreak(),

    // ─── SECTION 3: THE SOLUTION ───────────────────────────────────
    h1("03  The Solution — What WingMate Does"),

    h2("The Core Formula"),
    body("WingMate = AI Efficiency + Human Empathy"),
    body("Users get structured, private, voice-based feedback from real women their own age — delivered affordably and consistently through a tech-enabled marketplace."),
    spacer(),

    h2("The Two Markets We Serve"),
    spacer(0, 80),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Market A: Dating Apps", "Market B: Matrimony"),
        twoColRow("Tinder, Bumble, Hinge, OkCupid users", "Shaadi, Jeevansathi, BharatMatrimony users", C.white, C.white),
        twoColRow("Profile photo + bio review", "Matrimony profile + biodata review", C.light, C.light),
        twoColRow("Conversation / chat review", "First call / video call preparation", C.white, C.white),
        twoColRow("'Why am I not getting matches?'", "'How do I make a good first impression on family?'", C.light, C.light),
        twoColRow("Casual to serious dating", "Serious relationship to marriage", C.white, C.white),
      ],
    }),
    spacer(120),

    body("Both markets use the SAME reviewer model and SAME three tiers. The onboarding question simply asks: 'Are you using dating apps or looking for a marriage match?' — and the AI and reviewer prompts adapt accordingly."),

    pageBreak(),

    // ─── SECTION 4: SERVICE TIERS ──────────────────────────────────
    h1("04  Service Tiers & Pricing"),

    body("We offer three tiers. Users enter at Tier 1 and graduate upward. The goal is simple: give so much value at Tier 1 that upgrading feels obvious."),
    spacer(0, 120),

    tierBox("🤖", "TIER 1 — AI Wingman", "Rs. 99 / month",
      "Entry level — Try it risk-free. Cancel anytime.",
      [
        "Unlimited AI conversation suggestions via WhatsApp",
        "AI-powered profile tips (photos, bio, openers)",
        "Instant replies to screenshots — 3 options in 30 seconds",
        "Weekly dating/matrimony tip sent to your WhatsApp",
        "Access to community (Telegram group)",
        "",
        "Your Cost: Rs. 30-50 per user (API)    |    Your Profit: Rs. 40-60 per user",
      ],
      C.tier1bg, C.tierbdr1
    ),
    spacer(0, 160),

    tierBox("👩", "TIER 2 — Real Girl Review", "Rs. 499 / month",
      "CORE PRODUCT. Real women review your profile & conversations.",
      [
        "Everything in Tier 1, PLUS:",
        "2 profile reviews per month (photos + bio or biodata)",
        "2 conversation reviews per month (screenshot or situation)",
        "5-7 minute personal voice message from a real woman, age-matched",
        "1 follow-up question per review (answered within 24 hours)",
        "Choose review type: Profile / Chat / Voice Note / Situation Analysis",
        "Matrimony customers: biodata review + conversation starter tips",
        "",
        "Your Cost: Rs. 300-400 per user    |    Your Profit: Rs. 100-200 per user",
      ],
      C.tier2bg, C.tierbdr2
    ),
    spacer(0, 160),

    tierBox("🏆", "TIER 3 — Elite Transformation", "Rs. 1,499 / month",
      "Premium. For men serious about real change.",
      [
        "Everything in Tier 2, PLUS:",
        "Monthly 30-min 1-on-1 coaching call (end-of-month recap)",
        "Pre-date or pre-call mock practice (15 min, with AI or human)",
        "Priority 24-hour review turnaround",
        "Personality + communication style assessment",
        "Matrimony: full biodata makeover + family call preparation",
        "",
        "Your Cost: Rs. 500-700 per user    |    Your Profit: Rs. 700-900 per user",
      ],
      C.tier3bg, C.tierbdr3
    ),
    spacer(0, 120),

    h2("Pricing Philosophy"),
    bullet("Rs. 99 removes all hesitation — anyone can try it"),
    bullet("Rs. 499 is where you make real money — position it as '4 real girl reviews for less than one dinner'"),
    bullet("Rs. 1,499 is for serious buyers — the 10% who want transformation, not just tips"),
    bullet("100% refund guarantee on all tiers — this removes buyer risk and drives 30% more signups"),

    pageBreak(),

    // ─── SECTION 5: THE REVIEWER MODEL ────────────────────────────
    h1("05  The Reviewer Model — Your Secret Weapon"),

    body("The reviewer is the product. A bad reviewer = a bad business. A great reviewer = word-of-mouth that money cannot buy. Here is exactly how to build and manage your reviewer network."),
    spacer(),

    h2("Who to Hire as Reviewers"),
    bullet("Women aged 22-30, active on dating apps OR who have navigated matrimony process"),
    bullet("Empathetic communicators — they explain the WHY, not just the WHAT"),
    bullet("Reliable — they respond within 24 hours and meet quality standards"),
    bullet("Motivated by the mission: helping guys be less confusing and more authentic"),
    spacer(),

    h2("Where to Find Reviewers"),
    bullet("Your own network — college friends, batch mates, cousins"),
    bullet("Reddit: r/IndianGirlsOnTinder — women who already give dating advice for free"),
    bullet("Instagram: women who comment on dating meme pages"),
    bullet("Twitter/X: women who explain dating dynamics in threads"),
    bullet("LinkedIn: young professionals who enjoy mentoring or coaching"),
    spacer(),

    h2("The Reviewer Screening Process"),
    body("Do NOT just hire anyone who says yes. Follow this process for every reviewer:"),
    spacer(0, 80),

    numberedItem("Send them a fake test profile and ask for a voice message review (unpaid)"),
    numberedItem("Listen for: specificity, kindness, actionability, natural tone"),
    numberedItem("If they pass, video call them for 15 minutes — check reliability and communication"),
    numberedItem("Have them sign a simple NDA via Google Form"),
    numberedItem("Assign first 3 paid reviews and monitor quality closely"),
    numberedItem("Rate every review. Below 4.0 stars average = warning. Below 3.5 = removed."),
    spacer(),

    h2("Reviewer Pay Structure"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Level", "Criteria", "Pay per Review"),
        threeColRow("New Reviewer", "First 10 reviews", "Rs. 100 per review", C.light),
        threeColRow("Good Reviewer", "4.0+ avg, consistent turnaround", "Rs. 125 per review", C.white),
        threeColRow("Excellent Reviewer", "4.5+ avg, zero late deliveries", "Rs. 150 + bonuses", C.light),
      ],
    }),
    spacer(120),

    h2("Reviewer Guidelines (Give These on Day 1)"),
    bullet("Always explain WHY, not just WHAT to change"),
    bullet("Be honest but kind — not mean, not fake"),
    bullet("Use the user's name and reference specific details from their profile"),
    bullet("Record a 5-7 minute voice note — shorter feels lazy, longer feels overwhelming"),
    bullet("Never share, screenshot, or retain any user content after review delivery"),
    bullet("Submit within 24 hours of receiving the assignment"),
    spacer(),

    h2("Privacy — Non-Negotiable Rules"),
    callout([
      "  User data is anonymized before being sent to reviewers (User #347, not 'Rahul')",
      "  All profile screenshots are deleted from your systems 7 days after review delivery",
      "  Reviewers never see the user's real name, phone number, or identity",
      "  Users must crop out names/faces of third parties in chat screenshots",
      "  Reviewers sign NDA — violation means instant removal and no payment",
      "  No AI model is trained on user-submitted content",
    ], "FDEDEC", "C0392B"),

    pageBreak(),

    // ─── SECTION 6: USER JOURNEY ────────────────────────────────────
    h1("06  End-to-End User Journey"),

    body("This is the exact experience a user has from the moment they discover WingMate to the moment they refer a friend. Every touchpoint matters."),
    spacer(),

    h2("Step 1: Discovery"),
    bullet("User sees a Reel, Reddit comment, WhatsApp status, or DM from you"),
    bullet("Clicks the link to your landing page (Carrd or simple website)"),
    bullet("Landing page has one clear CTA: 'Start 7-Day Free Trial — Rs. 99/month after'"),
    spacer(),

    h2("Step 2: Onboarding"),
    bullet("User enters phone number → Razorpay sets up free trial (charged after 7 days)"),
    bullet("Gets instant WhatsApp message: 'Welcome! Are you looking for dating app help or matrimony match help?'"),
    bullet("Based on answer, AI adjusts tone and prompts for their context"),
    spacer(),

    h2("Step 3: Tier 1 — AI Wingman Experience"),
    bullet("User sends a screenshot of a conversation or their dating profile"),
    bullet("Bot replies within 30 seconds with 3 response options (Playful / Direct / Funny)"),
    bullet("User picks one or asks for edits — AI refines"),
    bullet("After 5 interactions, bot sends upgrade message: 'Want to know what a real girl thinks?'"),
    spacer(),

    h2("Step 4: Upsell to Tier 2"),
    callout([
      "Trigger 1 (After 5 AI uses): 'You're getting better! Want a real woman's review of your profile?'",
      "Trigger 2 (Question AI can't answer): 'That's a great question — I'm AI. Want an actual girl's honest take?'",
      "Trigger 3 (Weekly): 'Success story: Vikram upgraded, changed 2 photos, got 6 matches this week.'",
      "Trigger 4 (Monthly flash sale): 'First review FREE when you upgrade this week. 7 spots left.'",
    ], "FEF9E7", "D4AC0D"),
    spacer(),

    h2("Step 5: Tier 2 — Review Submission"),
    bullet("User replies 'PROFILE' or 'CHAT' to the bot"),
    bullet("Uploads screenshots or describes the situation in text"),
    bullet("Bot confirms: 'Got it! Review coming in 24-48 hours. While you wait, here is one quick tip: ...'"),
    bullet("Immediately after payment, user gets a 'quick win' tip — reduces buyer's remorse"),
    spacer(),

    h2("Step 6: Review Assignment (Your Backend)"),
    bullet("You (or VA) open the Google Sheet queue and assign to an available reviewer"),
    bullet("Match based on: age group, context (dating vs matrimony), reviewer rating"),
    bullet("Reviewer is notified on WhatsApp: 'New review — Rs. 100 payout. Due in 24 hours.'"),
    spacer(),

    h2("Step 7: Review Delivery"),
    bullet("Reviewer records 5-7 min voice message covering: first impression, photos, bio, 3 action items"),
    bullet("You quality-check the review (is it specific? kind? actionable? 5+ min?)"),
    bullet("Send to user: 'Your review from Priya, 24 is here! Voice message below. 1 follow-up Q included.'"),
    bullet("User can ask 1 follow-up question — reviewer answers within 24 hours"),
    spacer(),

    h2("Step 8: Feedback Loop"),
    bullet("2 hours after delivery: 'Did you listen? Let me know what you think!'"),
    bullet("7 days after delivery: 'Did you make the changes? Notice any difference?'"),
    bullet("Ask for a 30-second video testimonial — offer Rs. 100 credit toward next review"),
    spacer(),

    h2("Step 9: Retention + Referral"),
    bullet("Monthly subscribers get a reminder: '2 reviews left this month. Use them!'"),
    bullet("Referral message: 'Refer a friend — you both get Rs. 50 credit. Your link: [code]'"),
    bullet("After 2 reviews, Tier 3 upsell: 'Ready for a monthly strategy call?'"),

    pageBreak(),

    // ─── SECTION 7: TEAM ROLES ─────────────────────────────────────
    h1("07  Team Roles & Responsibilities"),

    body("In Month 1-2, you are doing everything yourself. As revenue grows, you hand off tasks. Here is exactly what each role looks like."),
    spacer(),

    h2("Founder / You — Months 1-6"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Area", "Your Responsibility"),
        twoColRow("Reviewers", "Recruit, screen, train, pay, quality check", C.white, C.white),
        twoColRow("Marketing", "Instagram Reels, Reddit comments, WhatsApp outreach", C.light, C.light),
        twoColRow("Operations", "Assign reviews, track in Google Sheet, handle refunds", C.white, C.white),
        twoColRow("Customer Support", "Respond to all user messages within 2 hours", C.light, C.light),
        twoColRow("Product", "Improve AI prompts, update onboarding, test new review types", C.white, C.white),
        twoColRow("Analytics", "Daily log: submissions, payments, ratings, churn", C.light, C.light),
      ],
    }),
    spacer(120),

    h2("Virtual Assistant (Month 3+, once 30+ reviews/month)"),
    bullet("Assign reviews to reviewers from Google Sheet queue"),
    bullet("Send confirmation messages to users after payment"),
    bullet("Track reviewer submission deadlines and follow up if late"),
    bullet("Pay reviewers via UPI after quality approval"),
    bullet("Handle basic customer support questions"),
    body("Pay: Rs. 5,000-8,000/month. Source: Internshala, LinkedIn, or a reliable college contact."),
    spacer(),

    h2("Reviewer Team (Start: 3, Scale to 15-20)"),
    bullet("Record voice message reviews within 24 hours"),
    bullet("Answer follow-up questions within 24 hours"),
    bullet("Maintain 4.0+ star rating average"),
    bullet("Sign and follow NDA and privacy guidelines"),
    body("Pay: Rs. 100-150 per review. Part-time, remote, flexible. 10-15 reviews/month = Rs. 1,500-2,250."),
    spacer(),

    h2("Content Creator (Month 2-3+)"),
    bullet("Film 1 Reel per day using scripts you provide"),
    bullet("Manage Instagram story posting schedule"),
    bullet("Engage with comments and DMs from content posts"),
    body("Pay: Revenue share or Rs. 3,000-5,000/month. Can start with your reviewer doing this role."),

    pageBreak(),

    // ─── SECTION 8: BUILD ROADMAP ──────────────────────────────────
    h1("08  Build Roadmap — Scratch to Finished Product"),

    body("This is your complete step-by-step journey. Follow this in order. Do not skip phases."),
    spacer(),

    h2("PHASE 0: Validate Before Building (Week 1-2)"),
    callout([
      "Rule: Do not build anything until 5 people pay you money.",
      "You need to confirm the market wants this before investing time in tech.",
    ], "FDEDEC", "C0392B"),
    spacer(0, 80),

    numberedItem("Write a simple Google Form: 'Early Access: Dating Profile Review by Real Women — Rs. 99'"),
    numberedItem("Post on Reddit (r/IndianBoysOnTinder): 'Would you pay Rs. 99 for a real girl to review your dating profile?'"),
    numberedItem("DM 30 people from your personal network. Ask: 'Are you on dating apps? I have something for you.'"),
    numberedItem("If 5+ people pay → proceed to Phase 1. If not → fix messaging and try again."),
    spacer(),

    h2("PHASE 1: Manual MVP (Week 2-4)"),
    body("At this stage, YOU are the app. No automation. Just WhatsApp, Google Forms, and human effort."),
    numberedItem("Recruit 3-5 reviewers using the screening process in Section 05"),
    numberedItem("Set up Google Form for order submission (name, WhatsApp, screenshots, UPI payment proof)"),
    numberedItem("Create Google Sheet: Reviewer Tracker + Customer Tracker"),
    numberedItem("Set up payment: your UPI QR code, share via Linktree"),
    numberedItem("Update Instagram bio: 'Dating Profile Reviews by Real Women — Rs. 199, Link in Bio'"),
    numberedItem("Deliver first 5-10 reviews COMPLETELY MANUALLY — this is how you learn what to automate"),
    numberedItem("Collect feedback after every review. What did they love? What was missing?"),
    spacer(),

    h2("PHASE 2: Semi-Automated Setup (Month 2)"),
    body("Now that you know what works, start automating the repetitive parts."),
    numberedItem("Set up WhatsApp Business API (Aisensy or WATI — Rs. 999/month)"),
    numberedItem("Create onboarding bot flow: Welcome → Dating or Matrimony? → Tier 1 AI mode"),
    numberedItem("Integrate Razorpay for automated subscription payments"),
    numberedItem("Build simple landing page on Carrd.co (Rs. 1,000/year) — add testimonials immediately"),
    numberedItem("Automate: payment confirmation, review received notification, follow-up after delivery"),
    numberedItem("Add Claude or ChatGPT API for Tier 1 AI Wingman responses (custom prompt)"),
    numberedItem("Target: 20-30 active paying users by end of Month 2"),
    spacer(),

    h2("PHASE 3: Scaled Content Engine (Month 3)"),
    body("Your content becomes your primary customer acquisition engine."),
    numberedItem("Post 1 Instagram Reel per day: Profile Roasts, Girl Explains, Before/After"),
    numberedItem("Post 3x/week on Reddit — helpful comments first, service mention soft"),
    numberedItem("Hire or identify a content collaborator (a reviewer who also films)"),
    numberedItem("Launch college campus ambassador program (5 colleges, 1 ambassador each)"),
    numberedItem("Activate referral system: 'Refer a friend, both get Rs. 50 credit'"),
    numberedItem("Target: 50-70 active paying users, first testimonial videos live"),
    spacer(),

    h2("PHASE 4: Hire & Systematize (Month 4-6)"),
    numberedItem("Hire VA for review assignment and customer support"),
    numberedItem("Build reviewer dashboard in Airtable for assignment tracking"),
    numberedItem("Launch Tier 3 coaching calls — partner with 1-2 professional relationship coaches"),
    numberedItem("Consider paid ads only AFTER you have 10+ video testimonials and clear ROI from content"),
    numberedItem("Target: 100-150 active users, Rs. 30,000-50,000/month revenue"),
    spacer(),

    h2("PHASE 5: Product Deepening (Month 6-12)"),
    numberedItem("Build a simple mobile-friendly web app (React or no-code via Bubble/Glide)"),
    numberedItem("Add in-app review submission, history, and reviewer profiles"),
    numberedItem("Expand reviewer network with niche profiles (age 28-35, metro cities, profession)"),
    numberedItem("Launch matrimony-specific vertical with dedicated landing page"),
    numberedItem("Explore B2B: partner with matrimony platforms for white-label review product"),
    numberedItem("Target: 200+ users, Rs. 1-2 lakh/month revenue, lean team of 5-8 people"),

    pageBreak(),

    // ─── SECTION 9: MARKETING STRATEGY ────────────────────────────
    h1("09  Marketing & Customer Acquisition Strategy"),

    body("You have zero budget. This means you need content, community, and conversations — not paid ads. Here is your full organic playbook."),
    spacer(),

    h2("Channel 1: Instagram Reels (Primary Engine)"),
    body("Post 5-7 reels per week. Every reel ends with one clear CTA: 'Get your profile reviewed — link in bio.'"),
    spacer(0, 80),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Format", "Hook Example", "Frequency"),
        threeColRow("Profile Roast", "'This profile is getting 0 matches. Here is why...'", "3x per week", C.light),
        threeColRow("Girl Explains", "'As a girl on Tinder, here is what I notice first...'", "2x per week", C.white),
        threeColRow("Before / After", "'Rahul had 2 matches in 3 months. Then he did this.'", "1x per week", C.light),
        threeColRow("Matrimony Tips", "'Your biodata is costing you matches. Here is how to fix it.'", "1x per week", C.white),
      ],
    }),
    spacer(120),

    h2("Channel 2: Reddit (Trust & Credibility)"),
    bullet("Target subreddits: r/IndianBoysOnTinder, r/Indiangirlsontinder, r/bangalore, r/delhi, r/mumbai"),
    bullet("Strategy: Give 5 genuinely helpful comments before mentioning your service"),
    bullet("Soft close: '...I run a service where real girls review profiles if you want full feedback'"),
    bullet("Once a week: post an insight article ('Here is what I have noticed reviewing 20 profiles')"),
    spacer(),

    h2("Channel 3: WhatsApp / Personal Outreach (Fastest First Customers)"),
    bullet("DM 20 people per day from your personal network for the first 2 weeks"),
    bullet("WhatsApp Status: 'Dating profile reviews by real women — Rs. 199, DM me'"),
    bullet("Create a WhatsApp broadcast list of interested leads and send weekly updates"),
    spacer(),

    h2("Channel 4: College Ambassador Network (Month 2-3)"),
    bullet("Identify 1 guy in 5 different colleges who used your service and got results"),
    bullet("Pay them Rs. 500/month + free subscription to post in hostel groups"),
    bullet("Give them a unique discount code: 'VIT25 for Rs. 49 first review'"),
    spacer(),

    h2("Content Calendar — Week 1"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Day", "Platform", "Content"),
        threeColRow("Monday", "Instagram", "Profile Roast Reel", C.light),
        threeColRow("Tuesday", "Reddit", "5 helpful comments + 1 post", C.white),
        threeColRow("Wednesday", "Instagram + WhatsApp", "Girl Explains Reel + Status", C.light),
        threeColRow("Thursday", "Instagram DMs", "30 personal DMs sent", C.white),
        threeColRow("Friday", "Instagram", "Before/After Reel", C.light),
        threeColRow("Saturday", "Reddit", "Promotional post with insight", C.white),
        threeColRow("Sunday", "All platforms", "Review results, plan next week", C.light),
      ],
    }),

    pageBreak(),

    // ─── SECTION 10: BUDGET & FINANCIALS ──────────────────────────
    h1("10  Budget & Financial Projections"),

    h2("Month 1 — Validation Phase"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Cost", "Amount"),
        twoColRow("WhatsApp Business API (WATI free tier)", "Rs. 0", C.white, C.white),
        twoColRow("Landing page (Carrd.co)", "Rs. 1,000 (one-time)", C.light, C.light),
        twoColRow("Reviewer payments (10 reviews x Rs. 100)", "Rs. 1,000", C.white, C.white),
        twoColRow("Razorpay (2% per transaction)", "Rs. 0 upfront", C.light, C.light),
        twoColRow("Content creation (phone only)", "Rs. 0", C.white, C.white),
        twoColRow("TOTAL COST", "Rs. 2,000", C.light, C.light),
        twoColRow("REVENUE (10 users x Rs. 199)", "Rs. 1,990", C.white, C.white),
        twoColRow("NET (Month 1)", "- Rs. 10 (essentially breakeven)", "EBF5FB", "EBF5FB"),
      ],
    }),
    spacer(120),

    h2("Month 3 — Revenue Target"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Revenue Stream", "Amount"),
        twoColRow("50 Tier 1 users x Rs. 99", "Rs. 4,950", C.white, C.white),
        twoColRow("25 Tier 2 users x Rs. 499", "Rs. 12,475", C.light, C.light),
        twoColRow("5 Tier 3 users x Rs. 1,499", "Rs. 7,495", C.white, C.white),
        twoColRow("TOTAL REVENUE", "Rs. 24,920", "FEF9E7", "FEF9E7"),
        headerRow("Costs", "Amount"),
        twoColRow("WhatsApp API", "Rs. 999", C.white, C.white),
        twoColRow("AI API (Claude/ChatGPT)", "Rs. 1,500", C.light, C.light),
        twoColRow("Reviewer payments (50 reviews x Rs. 125)", "Rs. 6,250", C.white, C.white),
        twoColRow("Miscellaneous tools", "Rs. 1,000", C.light, C.light),
        twoColRow("TOTAL COSTS", "Rs. 9,749", "FDEDEC", "FDEDEC"),
        twoColRow("NET PROFIT (Month 3)", "Rs. 15,171", "EBF5FB", "EBF5FB"),
      ],
    }),
    spacer(120),

    h2("Growth Milestones"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Timeline", "Active Users", "Monthly Revenue"),
        threeColRow("Month 1", "5-10 users", "Rs. 1,000-2,000", C.light),
        threeColRow("Month 2", "20-30 users", "Rs. 5,000-10,000", C.white),
        threeColRow("Month 3", "60-80 users", "Rs. 15,000-25,000", C.light),
        threeColRow("Month 6", "150-200 users", "Rs. 50,000-80,000", C.white),
        threeColRow("Month 12", "400-500 users", "Rs. 1.5L - 2.5L", C.light),
      ],
    }),

    pageBreak(),

    // ─── SECTION 11: KEY METRICS ───────────────────────────────────
    h1("11  Key Metrics — How You Know It's Working"),

    body("Track these every single day. Not revenue. Not followers. These numbers tell you the truth about your business."),
    spacer(),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Metric", "What It Measures", "Target"),
        threeColRow("Review Rating (avg)", "Quality of reviewer feedback", "4.3+ out of 5", C.light),
        threeColRow("Implementation Rate", "% of users who act on feedback", "60%+", C.white),
        threeColRow("Tier 1 to Tier 2 conversion", "Upsell effectiveness", "20-30%", C.light),
        threeColRow("Monthly Churn Rate", "How many cancel subscription", "Under 15%", C.white),
        threeColRow("Refund Rate", "Product satisfaction signal", "Under 5%", C.light),
        threeColRow("Referral Rate", "Organic word of mouth", "1 referral per 5 users", C.white),
        threeColRow("Response Time (you)", "Speed of your replies", "Under 2 hours", C.light),
        threeColRow("Reviewer TAT", "Time from assignment to delivery", "Under 24 hours", C.white),
      ],
    }),
    spacer(120),

    h2("Your Daily 10-Minute Check"),
    bullet("How many new form submissions today?"),
    bullet("How many reviews are pending (overdue by more than 24 hours)?"),
    bullet("Any refund requests or complaints?"),
    bullet("How many DMs / Reddit messages need replies?"),
    bullet("What is today's content plan?"),

    pageBreak(),

    // ─── SECTION 12: RISKS & MITIGATION ───────────────────────────
    h1("12  Risks & How to Mitigate Them"),

    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [2600, 3500, 3260],
      rows: [
        threeColHeader("Risk", "Why It Matters", "How to Handle It"),
        threeColRow("Reviewer quality drops", "Bad review = refund + lost trust", "Listen to first 5 reviews, maintain rating system, remove instantly if quality falls", C.light),
        threeColRow("Reviewer goes silent", "Customer is waiting, SLA broken", "Always have 6+ reviewers, 2 on standby, assign within 2 hours of order", C.white),
        threeColRow("Privacy breach", "Could destroy reputation overnight", "Strict NDA, no data storage beyond 7 days, anonymize before assignment", C.light),
        threeColRow("Zero customers in Month 1", "Demoralizing, wastes time", "Offer 3 free reviews for testimonials, then relaunch. Free first = proof.", C.white),
        threeColRow("Instagram account banned", "Lose content distribution", "Never buy followers, never spam, keep a backup account", C.light),
        threeColRow("Reddit bans your account", "Lose community channel", "Always be helpful first, mention service softly, never spam links", C.white),
        threeColRow("Copycat launches", "Your idea gets stolen", "Your moat is reviewer network quality and brand. Build that fast.", C.light),
      ],
    }),

    pageBreak(),

    // ─── SECTION 13: ETHICS & PHILOSOPHY ──────────────────────────
    h1("13  Ethics & Operating Philosophy"),

    body("This is the most important section. If you build WingMate wrong, you're just another predatory app taking money from lonely men. If you build it right, you change lives. Here is the standard you must hold yourself to."),
    spacer(),

    h2("What WingMate Is"),
    bullet("A mirror — helping men see themselves as women see them, honestly and kindly"),
    bullet("A skill-builder — teaching patterns and principles, not scripts"),
    bullet("A confidence accelerator — making men feel seen and guided, not judged"),
    bullet("An equal opportunity tool — serving both dating and matrimony without judgment"),
    spacer(),

    h2("What WingMate Is Not"),
    bullet("A magic trick — we don't guarantee matches, dates, or marriages"),
    bullet("A manipulation tool — we teach authentic self-expression, not tricks"),
    bullet("A dependency machine — our success is users needing us less, not more"),
    bullet("A privacy risk — user data is sacred, full stop"),
    spacer(),

    callout([
      "The Test: If your little brother came to you and said 'Should I pay Rs. 199 for this?'",
      "and you would honestly say YES — then you are doing this right.",
      "If you would hesitate — something needs to be fixed before you scale.",
    ], "EBF5FB", "2E86C1"),
    spacer(),

    h2("Service Guarantee (Use This Language Everywhere)"),
    callout([
      "We help you present your best self and communicate better.",
      "",
      "We GUARANTEE: Honest feedback from real women. Actionable advice you can use today.",
      "Better understanding of how to improve.",
      "",
      "We DO NOT guarantee: A specific number of matches. A girlfriend in 30 days.",
      "That every woman will like you.",
      "",
      "100% refund if you don't find it helpful. No questions asked.",
    ], "F7F7F7", "27AE60"),

    pageBreak(),

    // ─── SECTION 14: WEEK 1 EXECUTION PLAN ────────────────────────
    h1("14  Week 1 — Exact Execution Plan"),

    body("Stop reading. Start doing. Here is exactly what to do this week, hour by hour."),
    spacer(),

    h2("Day 1-2: Recruit Reviewers"),
    numberedItem("Write a list of 10 women in your network aged 22-30 who are good advisors"),
    numberedItem("Create one fake test profile (use stock photos + example bio)"),
    numberedItem("Send the recruitment message to all 10 — goal is 3-5 yes responses"),
    numberedItem("For every yes: send the test profile, ask for a 5-min voice message review"),
    numberedItem("Listen, score, confirm your top 3. Save their numbers."),
    spacer(),

    h2("Day 3: Build the Order System"),
    numberedItem("Create Google Form: name, WhatsApp, age, app used, profile upload, payment screenshot"),
    numberedItem("Get your UPI QR code from Google Pay or PhonePe"),
    numberedItem("Create Linktree with 3 links: Order Form, Payment QR, WhatsApp Support"),
    numberedItem("Update Instagram bio: 'Dating Profile Reviews by Real Women — Rs. 199, Link in Bio'"),
    numberedItem("Test the full flow yourself — submit a fake order and verify you get the notification"),
    spacer(),

    h2("Day 4: Create Your Launch Content"),
    numberedItem("Write your launch post caption (use the template in Section 09)"),
    numberedItem("Design your launch post image in Canva (15 minutes, simple is better)"),
    numberedItem("Save 3 Instagram stories (Announcement, Poll, Voice Message)"),
    numberedItem("Draft 5 Reddit comments for r/IndianBoysOnTinder"),
    spacer(),

    h2("Day 5-7: Launch"),
    numberedItem("Post Instagram feed post + 3 stories"),
    numberedItem("Post WhatsApp status"),
    numberedItem("DM 20 people from personal network — one by one, personalised"),
    numberedItem("Post 5 helpful Reddit comments (no link yet, just advice)"),
    numberedItem("Check every 2 hours. Reply within 30 minutes to any message."),
    numberedItem("End of Day 7: Write in your daily log. What worked? What did not? What is Day 8?"),
    spacer(),

    h2("Week 1 Success Criteria"),
    new Table({
      width: { size: 9360, type: WidthType.DXA },
      columnWidths: [4680, 4680],
      rows: [
        headerRow("Must Have", "Nice to Have"),
        twoColRow("3 confirmed reviewers", "5+ reviewers", C.white, C.white),
        twoColRow("Google Form live and tested", "Landing page live", C.light, C.light),
        twoColRow("Instagram bio updated", "50+ story views", C.white, C.white),
        twoColRow("20 DMs sent", "5+ positive responses", C.light, C.light),
        twoColRow("1 paying customer", "3+ paying customers", C.white, C.white),
      ],
    }),

    pageBreak(),

    // ─── SECTION 15: FINAL THOUGHTS ────────────────────────────────
    h1("15  My Honest Assessment — What I Really Think"),

    body("You asked me to be honest, so here it is:"),
    spacer(),

    h2("The Strengths of This Idea"),
    bullet("The 'real woman voice review' is genuinely unique — I have not seen this done in India at scale"),
    bullet("The matrimony angle is an untapped blue ocean — everyone is fighting for dating, nobody owns matrimony coaching"),
    bullet("You are an MCS student with AI skills — you can build the AI layer yourself, which saves you Rs. 20,000+"),
    bullet("The bootstrap model is correct — you don't need investors for this, you need execution"),
    bullet("The 80/20 AI-human model is the right differentiation strategy for 2024-2026"),
    spacer(),

    h2("The Challenges You Must Prepare For"),
    bullet("Reviewer quality will make or break you — spend 60% of your energy here in Month 1"),
    bullet("Content consistency is hard — posting every day feels easy in Week 1 and brutal in Week 6"),
    bullet("Privacy concerns need to be addressed loudly and early — users are sharing sensitive data"),
    bullet("Month 1 will be slow — 1-5 customers is normal. Don't mistake slow for failure."),
    bullet("The matrimony segment needs slightly different messaging — don't mix tones in one account"),
    spacer(),

    h2("My Prediction"),
    body("If you recruit 3 high-quality reviewers in Week 1 and deliver 5 genuinely excellent reviews in Month 1 — you will have a business. The product-market fit is there. The gap is real. The pain is real. The only question is whether you can execute consistently enough to earn trust."),
    spacer(),

    callout([
      "Final Word: Most people who read a playbook like this feel motivated for 48 hours",
      "and then do nothing. The difference between you and them is whether you message",
      "5 potential reviewers TODAY.",
      "",
      "Everything else in this document is useless until you do that one thing.",
    ], "FEF9E7", "D4AC0D"),

    spacer(120),
    divider(C.accent),
    spacer(80),

    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 80, after: 40 },
      children: [new TextRun({ text: "WingMate — Business Playbook v1.0", font: "Arial", size: 20, bold: true, color: C.brand })],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 0, after: 40 },
      children: [new TextRun({ text: "Confidential. May 2026. Bengaluru, India.", font: "Arial", size: 18, color: C.subtle })],
    }),
  ],
};

// ─── COMPILE & WRITE ─────────────────────────────────────────────

const doc = new Document({
  numbering,
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: C.brand },
        paragraph: { spacing: { before: 360, after: 160 }, outlineLevel: 0 },
      },
      {
        id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 28, bold: true, font: "Arial", color: C.teal },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 1 },
      },
    ],
  },
  sections: [coverSection, mainSection],
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/mnt/user-data/outputs/WingMate_Business_Playbook.docx", buffer);
  console.log("Done.");
});
