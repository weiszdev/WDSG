// WDSG Pitch Deck — build script
const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const {
  FaSearchPlus, FaFilter, FaHammer, FaMicrochip, FaBolt, FaShieldAlt,
  FaDollarSign, FaRocket, FaIndustry, FaUserTie, FaChartLine, FaLink
} = require("react-icons/fa");

// -------- PALETTE --------
const INK       = "1A2332";   // primary deep navy/charcoal
const SLATE     = "2C3E50";   // secondary
const BRASS     = "C9A961";   // accent (engineering brass)
const CREAM     = "F5F3EE";   // light background
const OFFWHITE  = "FFFFFF";
const MUTED     = "8A93A0";   // muted text
const SHADOW_BG = "232E40";   // slight lift card color

// -------- ICON HELPER --------
function renderIconSvg(IconComponent, color = "#000000", size = 256) {
  return ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComponent, { color, size: String(size) })
  );
}
async function icon(IconComponent, color = "#C9A961", size = 256) {
  const svg = renderIconSvg(IconComponent, color, size);
  const pngBuffer = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + pngBuffer.toString("base64");
}

// -------- BUILD --------
(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.3" x 7.5"
  pres.title = "WDSG Pitch Deck";
  pres.author = "Weisz Dotson Strategy Group";

  // Preload icons
  const ic = {
    diagnose: await icon(FaSearchPlus, "#" + BRASS),
    isolate:  await icon(FaFilter,     "#" + BRASS),
    rebuild:  await icon(FaHammer,     "#" + BRASS),
    chip:     await icon(FaMicrochip,  "#" + BRASS),
    bolt:     await icon(FaBolt,       "#" + BRASS),
    shield:   await icon(FaShieldAlt,  "#" + BRASS),
    money:    await icon(FaDollarSign, "#" + BRASS),
    rocket:   await icon(FaRocket,     "#" + BRASS),
    industry: await icon(FaIndustry,   "#" + BRASS),
    tie:      await icon(FaUserTie,    "#" + BRASS),
    chart:    await icon(FaChartLine,  "#" + BRASS),
    link:     await icon(FaLink,       "#" + BRASS),
    diagnoseInk: await icon(FaSearchPlus, "#" + INK),
    isolateInk:  await icon(FaFilter,     "#" + INK),
    rebuildInk:  await icon(FaHammer,     "#" + INK),
  };

  // Helper: footer
  const addFooter = (slide, n, total) => {
    slide.addText("WDSG — Weisz Dotson Strategy Group", {
      x: 0.5, y: 7.05, w: 8, h: 0.35, fontSize: 9, color: MUTED, fontFace: "Calibri", margin: 0,
    });
    slide.addText(`${n} / ${total}`, {
      x: 12.3, y: 7.05, w: 0.7, h: 0.35, fontSize: 9, color: MUTED, fontFace: "Calibri", align: "right", margin: 0,
    });
  };

  const TOTAL = 12;

  // ============ SLIDE 1: COVER ============
  {
    const s = pres.addSlide();
    s.background = { color: INK };
    // Brass accent bar left
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.25, h: 7.5, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
    // WDSG mark
    s.addText("WDSG", {
      x: 0.9, y: 1.2, w: 6, h: 1.5,
      fontSize: 96, bold: true, color: CREAM, fontFace: "Georgia", charSpacing: 8, margin: 0,
    });
    s.addText("WEISZ  DOTSON  STRATEGY  GROUP", {
      x: 0.9, y: 2.7, w: 10, h: 0.5,
      fontSize: 16, color: BRASS, fontFace: "Calibri", charSpacing: 6, margin: 0,
    });
    // Positioning line
    s.addText([
      { text: "Three senior operators. ", options: { color: CREAM } },
      { text: "Two engineering disciplines. ", options: { color: CREAM } },
      { text: "One operating system.", options: { color: BRASS, bold: true } },
    ], {
      x: 0.9, y: 3.9, w: 11.5, h: 1.0,
      fontSize: 32, fontFace: "Georgia", italic: true, margin: 0,
    });
    // Sub line
    s.addText("Where strategy, engineering, and federal program management meet.", {
      x: 0.9, y: 5.0, w: 11.5, h: 0.5,
      fontSize: 16, color: MUTED, fontFace: "Calibri", margin: 0,
    });
    // Partners row
    s.addText("JONATHAN WEISZ    ·    MICHAEL WEISZ    ·    RYAN DOTSON", {
      x: 0.9, y: 6.3, w: 11.5, h: 0.5,
      fontSize: 12, color: CREAM, fontFace: "Calibri", charSpacing: 4, margin: 0,
    });
  }

  // ============ SLIDE 2: THE PROBLEM ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("The consulting market has four lanes.", {
      x: 0.6, y: 0.5, w: 12, h: 0.6, fontSize: 32, bold: true, color: INK, fontFace: "Georgia", margin: 0,
    });
    s.addText("None of them solves problems that cross lanes.", {
      x: 0.6, y: 1.15, w: 12, h: 0.5, fontSize: 18, color: SLATE, fontFace: "Calibri", italic: true, margin: 0,
    });

    const cards = [
      { title: "MBB Strategy",    sub: "McKinsey · BCG · Bain",    desc: "Elite decks. No one who can actually build or ship the thing.", x: 0.6 },
      { title: "Big 4 Advisory",  sub: "Deloitte · PwC · EY · KPMG", desc: "Massive bench. Partner is in the intro meeting and gone by week two.", x: 3.75 },
      { title: "Engineering",     sub: "Black & Veatch · Jacobs",   desc: "Can execute $100M projects. Won't advise on strategy or federal pathway.", x: 6.9 },
      { title: "Federal",         sub: "Booz Allen · SAIC · MITRE", desc: "Deep acquisition playbook. Slow, bureaucratic, expensive for mid-market.", x: 10.05 },
    ];
    for (const c of cards) {
      s.addShape(pres.shapes.RECTANGLE, { x: c.x, y: 2.2, w: 2.95, h: 3.8, fill: { color: OFFWHITE }, line: { color: "D8D4CA", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x: c.x, y: 2.2, w: 2.95, h: 0.12, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addText(c.title, { x: c.x + 0.25, y: 2.45, w: 2.5, h: 0.5, fontSize: 18, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
      s.addText(c.sub,   { x: c.x + 0.25, y: 2.95, w: 2.5, h: 0.4, fontSize: 11, color: MUTED, fontFace: "Calibri", italic: true, margin: 0 });
      s.addText(c.desc,  { x: c.x + 0.25, y: 3.55, w: 2.5, h: 2.3, fontSize: 13, color: SLATE, fontFace: "Calibri", margin: 0 });
    }

    s.addText([
      { text: "The problem client: ", options: { color: INK, bold: true } },
      { text: "a mid-market industrial firm chasing federal revenue, with aging systems, growing digital demands, and no firm that spans all three. ", options: { color: SLATE } },
      { text: "That's our client.", options: { color: BRASS, bold: true } },
    ], {
      x: 0.6, y: 6.3, w: 12.1, h: 0.6, fontSize: 16, fontFace: "Calibri", margin: 0,
    });

    addFooter(s, 2, TOTAL);
  }

  // ============ SLIDE 3: THE THESIS ============
  {
    const s = pres.addSlide();
    s.background = { color: INK };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 3.5, w: 13.3, h: 0.03, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });

    s.addText("THE THESIS", {
      x: 0.6, y: 0.7, w: 12, h: 0.4, fontSize: 13, color: BRASS, fontFace: "Calibri", charSpacing: 8, margin: 0,
    });
    s.addText([
      { text: "WDSG is the only advisory firm that fuses ", options: { color: CREAM } },
      { text: "mechanical engineering", options: { color: BRASS, bold: true } },
      { text: ", ", options: { color: CREAM } },
      { text: "electrical & embedded systems", options: { color: BRASS, bold: true } },
      { text: ", and ", options: { color: CREAM } },
      { text: "federal acquisition program management", options: { color: BRASS, bold: true } },
      { text: " under one operating system —", options: { color: CREAM } },
    ], {
      x: 0.8, y: 1.3, w: 11.7, h: 2.0,
      fontSize: 26, fontFace: "Georgia", margin: 0,
    });

    // The 3-step OS under the thesis
    const steps = [
      { n: "01", label: "DIAGNOSE", sub: "trace to root" },
      { n: "02", label: "ISOLATE",  sub: "eliminate noise" },
      { n: "03", label: "REBUILD",  sub: "precision execution" },
    ];
    steps.forEach((st, i) => {
      const x = 0.8 + i * 4.2;
      s.addText(st.n, { x, y: 4.1, w: 2, h: 0.8, fontSize: 48, bold: true, color: BRASS, fontFace: "Georgia", margin: 0 });
      s.addText(st.label, { x: x + 1.1, y: 4.25, w: 2.5, h: 0.5, fontSize: 20, bold: true, color: CREAM, fontFace: "Calibri", charSpacing: 2, margin: 0 });
      s.addText(st.sub, { x: x + 1.1, y: 4.75, w: 2.5, h: 0.4, fontSize: 13, italic: true, color: MUTED, fontFace: "Calibri", margin: 0 });
    });

    s.addText("Same discipline whether the system is a machine, a body, a P&L, or a program.", {
      x: 0.8, y: 6.3, w: 11.7, h: 0.5, fontSize: 15, italic: true, color: BRASS, fontFace: "Calibri", margin: 0,
    });
  }

  // ============ SLIDE 4: MEET THE TRIO ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("Meet the Partners", { x: 0.6, y: 0.4, w: 8, h: 0.6, fontSize: 32, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("Three senior operators. Zero junior consultants. No project team hand-offs.", {
      x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0,
    });

    const partners = [
      {
        x: 0.5,
        name: "JONATHAN C. WEISZ",
        title: "Systems Thinker · Builder",
        stats: "11 products · 20+ yrs building",
        bullets: [
          "BS Mech Eng, NDSU",
          "SOLIDWORKS Certified Expert (1 of 32 in MN)",
          "Co-designed industry-first seated elliptical (Octane Fitness)",
          "3,500+ support cases · 100+ engineers trained",
          "11 shipped digital products across health, PropTech, motorsports, ministry",
          "Cancer thriver · Pastor · Author (Trauma Bond)",
        ],
        icon: ic.chip,
      },
      {
        x: 4.5,
        name: "MICHAEL WEISZ",
        title: "Industrial Systems · Embedded",
        stats: "15+ yrs · $25M+ capital PM",
        bullets: [
          "BS Electrical Eng, NDSU · IEEE / EMBS",
          "Engineering Manager, Embedded Systems — Bobcat",
          "Core Maintenance Leader, Great River Energy — 21 direct reports, $12–15M budget",
          "Sr. Systems Engineer, GRE — $25M+ capital projects, $2.1M business improvements approved",
          "Provisional patent from NDSU nanoscale research",
          "Biomedical: cardiac assist device · echocardiography",
        ],
        icon: ic.bolt,
      },
      {
        x: 8.5,
        name: "RYAN DOTSON",
        title: "Federal Programs · Operations",
        stats: "20+ yrs USAF · ACAT III PM",
        bullets: [
          "MA, Military Operational Art & Science · MBA Leadership",
          "USAF 20 yrs 9 mos — Program Manager, 645th Aeronautical Systems Group",
          "Chief of Academics, USAF Acquisition Instructor Course (taught PMs)",
          "Multimillion-dollar ACAT III acquisition programs",
          "Distributed ops: Alaska, Wake Island, Eareckson, King Salmon",
          "Contracts Manager, ARCTEC Alaska · DLPT Korean + Swahili",
        ],
        icon: ic.shield,
      },
    ];

    for (const p of partners) {
      // card
      s.addShape(pres.shapes.RECTANGLE, { x: p.x, y: 1.6, w: 4.1, h: 5.2, fill: { color: OFFWHITE }, line: { color: "D8D4CA", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x: p.x, y: 1.6, w: 0.08, h: 5.2, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      // icon
      s.addImage({ data: p.icon, x: p.x + 0.3, y: 1.8, w: 0.5, h: 0.5 });
      // name
      s.addText(p.name, { x: p.x + 0.95, y: 1.78, w: 3.1, h: 0.4, fontSize: 14, bold: true, color: INK, fontFace: "Georgia", charSpacing: 2, margin: 0 });
      s.addText(p.title, { x: p.x + 0.95, y: 2.15, w: 3.1, h: 0.3, fontSize: 11, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });
      // stats strip
      s.addShape(pres.shapes.RECTANGLE, { x: p.x + 0.3, y: 2.55, w: 3.7, h: 0.4, fill: { color: CREAM }, line: { color: "D8D4CA", width: 0 } });
      s.addText(p.stats, { x: p.x + 0.3, y: 2.55, w: 3.7, h: 0.4, fontSize: 10, bold: true, color: BRASS, fontFace: "Calibri", align: "center", valign: "middle", margin: 0 });
      // bullets
      const runs = p.bullets.map((b, i) => ({ text: b, options: { bullet: { code: "25A0" }, breakLine: i < p.bullets.length - 1, color: SLATE, paraSpaceAfter: 6 } }));
      s.addText(runs, { x: p.x + 0.3, y: 3.15, w: 3.7, h: 3.5, fontSize: 10.5, fontFace: "Calibri", margin: 0, lineSpacingMultiple: 1.15 });
    }
    addFooter(s, 4, TOTAL);
  }

  // ============ SLIDE 5: BY THE NUMBERS ============
  {
    const s = pres.addSlide();
    s.background = { color: INK };
    s.addText("Combined Credentials", { x: 0.6, y: 0.4, w: 12, h: 0.6, fontSize: 32, bold: true, color: CREAM, fontFace: "Georgia", margin: 0 });
    s.addText("Not a resume. A bench.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: BRASS, fontFace: "Calibri", margin: 0 });

    const stats = [
      { n: "55+",    u: "YEARS",      d: "Combined senior operator experience" },
      { n: "$25M+",  u: "CAPITAL",    d: "Capital projects PM'd (Michael, GRE)" },
      { n: "20+",    u: "YEARS USAF", d: "Ryan — Program Manager + instructor" },
      { n: "11",     u: "PRODUCTS",   d: "Shipped digital products (Jonathan)" },
      { n: "$114K",  u: "ARR ANCHOR", d: "Capital Exterior recurring contract" },
      { n: "3",      u: "DISCIPLINES",d: "ME + EE + Federal Acquisition" },
      { n: "21",     u: "MULTI-TRADE",d: "Direct reports managed (Michael, GRE)" },
      { n: "3,500+", u: "CASES",      d: "Technical support cases (Jonathan, SW)" },
    ];

    stats.forEach((st, i) => {
      const col = i % 4;
      const row = Math.floor(i / 4);
      const x = 0.6 + col * 3.15;
      const y = 1.8 + row * 2.4;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.95, h: 2.1, fill: { color: SHADOW_BG }, line: { color: "2E3B52", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 2.95, h: 0.08, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addText(st.n, { x: x + 0.2, y: y + 0.2, w: 2.6, h: 0.9, fontSize: 38, bold: true, color: BRASS, fontFace: "Georgia", margin: 0 });
      s.addText(st.u, { x: x + 0.2, y: y + 1.15, w: 2.6, h: 0.3, fontSize: 11, bold: true, color: CREAM, fontFace: "Calibri", charSpacing: 3, margin: 0 });
      s.addText(st.d, { x: x + 0.2, y: y + 1.45, w: 2.6, h: 0.6, fontSize: 10.5, color: MUTED, fontFace: "Calibri", margin: 0 });
    });
    addFooter(s, 5, TOTAL);
  }

  // ============ SLIDE 6: OPERATING SYSTEM ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("The Operating System", { x: 0.6, y: 0.4, w: 8, h: 0.6, fontSize: 32, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("One methodology applied across every engagement.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });

    const steps = [
      {
        x: 0.5, n: "01", label: "DIAGNOSE", hdr: "Trace failure to root.", icon: ic.diagnoseInk,
        desc: "Most engagements fail because the symptom gets treated as the problem. We trace every failure — technical, operational, or strategic — back to its causal source before any rebuild.",
      },
      {
        x: 4.9, n: "02", label: "ISOLATE", hdr: "Eliminate the noise.", icon: ic.isolateInk,
        desc: "Once root cause is identified, we strip away everything that isn't the variable in play. Isolation is what separates a fix from a patch. It's the most under-used step in consulting.",
      },
      {
        x: 9.3, n: "03", label: "REBUILD", hdr: "Precision execution.", icon: ic.rebuildInk,
        desc: "We don't leave a client with a deck. We rebuild the system — hardware, software, process, or program — and stay until the new state is operational, measured, and owned by the client.",
      },
    ];
    for (const st of steps) {
      s.addShape(pres.shapes.RECTANGLE, { x: st.x, y: 1.8, w: 3.6, h: 5.0, fill: { color: OFFWHITE }, line: { color: "D8D4CA", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x: st.x, y: 1.8, w: 3.6, h: 0.08, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addText(st.n, { x: st.x + 0.25, y: 2.0, w: 1, h: 0.8, fontSize: 44, bold: true, color: BRASS, fontFace: "Georgia", margin: 0 });
      s.addImage({ data: st.icon, x: st.x + 2.7, y: 2.1, w: 0.7, h: 0.7 });
      s.addText(st.label, { x: st.x + 0.25, y: 2.95, w: 3.1, h: 0.5, fontSize: 20, bold: true, color: INK, fontFace: "Calibri", charSpacing: 3, margin: 0 });
      s.addText(st.hdr, { x: st.x + 0.25, y: 3.45, w: 3.1, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });
      s.addText(st.desc, { x: st.x + 0.25, y: 3.95, w: 3.1, h: 2.7, fontSize: 12, color: SLATE, fontFace: "Calibri", margin: 0, paraSpaceAfter: 6 });
    }
    addFooter(s, 6, TOTAL);
  }

  // ============ SLIDE 7: CAPABILITIES MATRIX ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("Capabilities — Three Lanes Interlocked", { x: 0.6, y: 0.4, w: 12, h: 0.6, fontSize: 28, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("Where the lanes overlap is where WDSG lives.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });

    // Three overlapping circles (Venn-ish) using OVALs with transparency
    // Center positions chosen to overlap around (6.65, 4.2)
    const cx = 6.65, cy = 4.3, r = 2.3;
    const d = r * 2;
    const offs = 1.4; // how far each circle offset from center
    s.addShape(pres.shapes.OVAL, { x: cx - offs - r, y: cy - r + 0.4, w: d, h: d, fill: { color: INK, transparency: 35 }, line: { color: INK, width: 0 } });
    s.addShape(pres.shapes.OVAL, { x: cx + offs - r, y: cy - r + 0.4, w: d, h: d, fill: { color: SLATE, transparency: 35 }, line: { color: SLATE, width: 0 } });
    s.addShape(pres.shapes.OVAL, { x: cx - r,        y: cy - r - 0.6, w: d, h: d, fill: { color: BRASS, transparency: 35 }, line: { color: BRASS, width: 0 } });

    // Lane labels
    s.addText("MECHANICAL\nENGINEERING", { x: 0.6, y: 3.0, w: 3, h: 0.9, fontSize: 14, bold: true, color: INK, fontFace: "Calibri", align: "center", charSpacing: 2, margin: 0 });
    s.addText("(Jonathan)", { x: 0.6, y: 3.85, w: 3, h: 0.3, fontSize: 11, italic: true, color: SLATE, fontFace: "Calibri", align: "center", margin: 0 });

    s.addText("EMBEDDED /\nELECTRICAL", { x: 9.7, y: 3.0, w: 3, h: 0.9, fontSize: 14, bold: true, color: INK, fontFace: "Calibri", align: "center", charSpacing: 2, margin: 0 });
    s.addText("(Michael)", { x: 9.7, y: 3.85, w: 3, h: 0.3, fontSize: 11, italic: true, color: SLATE, fontFace: "Calibri", align: "center", margin: 0 });

    s.addText("FEDERAL / PROGRAM MGT.", { x: 5.15, y: 0.95, w: 3, h: 0.4, fontSize: 14, bold: true, color: INK, fontFace: "Calibri", align: "center", charSpacing: 2, margin: 0 });
    s.addText("(Ryan)", { x: 5.15, y: 1.35, w: 3, h: 0.3, fontSize: 11, italic: true, color: SLATE, fontFace: "Calibri", align: "center", margin: 0 });

    // Center label
    s.addText("WDSG", { x: 5.65, y: 3.95, w: 2, h: 0.6, fontSize: 28, bold: true, color: CREAM, fontFace: "Georgia", align: "center", charSpacing: 4, margin: 0 });
    s.addText("cross-domain\nroot-cause", { x: 5.65, y: 4.5, w: 2, h: 0.6, fontSize: 10, italic: true, color: CREAM, fontFace: "Calibri", align: "center", margin: 0 });

    addFooter(s, 7, TOTAL);
  }

  // ============ SLIDE 8: COMPETITIVE LANDSCAPE ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("Competitive Landscape", { x: 0.6, y: 0.4, w: 12, h: 0.6, fontSize: 30, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("Where WDSG lands against the major tiers.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });

    const headerOpts = { fill: { color: INK }, color: CREAM, bold: true, fontFace: "Calibri", fontSize: 11, align: "center", valign: "middle" };
    const cellOpts   = { fontFace: "Calibri", fontSize: 10.5, valign: "middle", color: SLATE };
    const wdsgOpts   = { fill: { color: BRASS }, color: INK, fontFace: "Calibri", fontSize: 11, bold: true, valign: "middle" };

    const tableData = [
      [
        { text: "TIER", options: headerOpts },
        { text: "EXAMPLES", options: headerOpts },
        { text: "PARTNER RATES", options: headerOpts },
        { text: "TEAM MODEL", options: headerOpts },
        { text: "ENGAGEMENT", options: headerOpts },
        { text: "WDSG ADVANTAGE", options: headerOpts },
      ],
      [
        { text: "MBB Strategy", options: { ...cellOpts, bold: true, color: INK } },
        { text: "McKinsey · BCG · Bain", options: cellOpts },
        { text: "$700–$1,200/hr", options: cellOpts },
        { text: "Pyramid (1P : 6–10)", options: cellOpts },
        { text: "$2M–$5M+", options: cellOpts },
        { text: "1/3 cost · senior-only · actually build", options: cellOpts },
      ],
      [
        { text: "Big 4 Advisory", options: { ...cellOpts, bold: true, color: INK } },
        { text: "Deloitte · PwC · EY · KPMG", options: cellOpts },
        { text: "$400–$800/hr", options: cellOpts },
        { text: "Pyramid-heavy", options: cellOpts },
        { text: "$500K–$3M", options: cellOpts },
        { text: "No junior markups · direct partner access", options: cellOpts },
      ],
      [
        { text: "Boutique Strategy", options: { ...cellOpts, bold: true, color: INK } },
        { text: "Oliver Wyman · L.E.K.", options: cellOpts },
        { text: "$500–$800/hr", options: cellOpts },
        { text: "Leaner pyramid", options: cellOpts },
        { text: "$500K–$2M", options: cellOpts },
        { text: "Cross-domain where they're single-lane", options: cellOpts },
      ],
      [
        { text: "Operational / Turnaround", options: { ...cellOpts, bold: true, color: INK } },
        { text: "A&M · AlixPartners · FTI", options: cellOpts },
        { text: "$600–$1,000/hr", options: cellOpts },
        { text: "Senior-heavy", options: cellOpts },
        { text: "$500K–$3M", options: cellOpts },
        { text: "Real engineering credentials vs. MBA-only", options: cellOpts },
      ],
      [
        { text: "Engineering / Infra", options: { ...cellOpts, bold: true, color: INK } },
        { text: "Black & Veatch · Jacobs · AECOM", options: cellOpts },
        { text: "Project-based", options: cellOpts },
        { text: "Engineering teams", options: cellOpts },
        { text: "$1M–$50M+", options: cellOpts },
        { text: "Strategy + federal + digital layer they lack", options: cellOpts },
      ],
      [
        { text: "Federal Consulting", options: { ...cellOpts, bold: true, color: INK } },
        { text: "Booz Allen · Leidos · SAIC · MITRE", options: cellOpts },
        { text: "$250–$500/hr loaded", options: cellOpts },
        { text: "Cleared bench", options: cellOpts },
        { text: "$100K–$100M+", options: cellOpts },
        { text: "Agility · commercial fluency · engineering", options: cellOpts },
      ],
      [
        { text: "WDSG", options: wdsgOpts },
        { text: "Weisz Dotson Strategy Group", options: wdsgOpts },
        { text: "$350–$500/hr", options: wdsgOpts },
        { text: "Senior-only trio", options: wdsgOpts },
        { text: "$30K–$500K", options: wdsgOpts },
        { text: "Cross-domain depth at senior-only pricing", options: wdsgOpts },
      ],
    ];

    s.addTable(tableData, {
      x: 0.5, y: 1.6, w: 12.3,
      colW: [1.6, 2.5, 1.6, 1.7, 1.5, 3.4],
      rowH: 0.6,
      border: { pt: 0.5, color: "D8D4CA" },
    });
    addFooter(s, 8, TOTAL);
  }

  // ============ SLIDE 9: WHERE WE WIN ============
  {
    const s = pres.addSlide();
    s.background = { color: INK };
    s.addText("Where We Win Uniquely", { x: 0.6, y: 0.4, w: 12, h: 0.6, fontSize: 30, bold: true, color: CREAM, fontFace: "Georgia", margin: 0 });
    s.addText("The target-client profile — where no competitor fits alone.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: BRASS, fontFace: "Calibri", margin: 0 });

    const profiles = [
      { icon: ic.industry, h: "Mid-market manufacturer chasing federal revenue", d: "Bobcat-class and below. Needs engineering rigor + acquisition navigation + digital. MBB won't touch; Booz Allen too expensive; engineering firms can't strategize." },
      { icon: ic.bolt,     h: "Energy / utility with aging assets + compliance",   d: "Michael's GRE playbook + Jonathan's systems thinking + Ryan's programmatic discipline. Jacobs-class problems at a fraction of overhead." },
      { icon: ic.shield,   h: "GovCon prime subcontractor or acquisition-ready firm", d: "Needs a credentialed former acquisition officer (Ryan) + engineering credibility (Weisz brothers) to win bids. Full Booz Allen team is overkill." },
      { icon: ic.tie,      h: "Family business / founder-led industrial company",  d: "Senior-only engagement from partners who've managed multi-trade teams. Succession, sale, or digital transformation." },
      { icon: ic.rocket,   h: "Health-tech / medical-device firm at prototype-to-scale", d: "Jonathan's product/digital + Michael's EMBS / cardiac research + embedded systems + capital project management. Rare combination." },
    ];

    profiles.forEach((p, i) => {
      const y = 1.7 + i * 1.0;
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w: 12.1, h: 0.9, fill: { color: SHADOW_BG }, line: { color: "2E3B52", width: 0 } });
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y, w: 0.08, h: 0.9, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addImage({ data: p.icon, x: 0.85, y: y + 0.15, w: 0.6, h: 0.6 });
      s.addText(p.h, { x: 1.65, y: y + 0.08, w: 10.9, h: 0.35, fontSize: 14, bold: true, color: CREAM, fontFace: "Calibri", margin: 0 });
      s.addText(p.d, { x: 1.65, y: y + 0.42, w: 10.9, h: 0.5, fontSize: 11, color: "B8C0CC", fontFace: "Calibri", margin: 0 });
    });
    addFooter(s, 9, TOTAL);
  }

  // ============ SLIDE 10: SERVICE MODEL ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("Service Model", { x: 0.6, y: 0.4, w: 8, h: 0.6, fontSize: 32, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("Four engagement tiers. Senior-only pricing. No junior mark-ups.", { x: 0.6, y: 1.0, w: 12, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });

    const tiers = [
      { name: "DIAGNOSTIC SPRINT",  dur: "2 weeks",   price: "$25K – $50K",   icon: ic.diagnose, desc: "Single urgent problem. Root-cause trace, written diagnosis, prioritized next steps. Partner-led, senior-only." },
      { name: "90-DAY PROJECT",      dur: "~90 days", price: "$75K – $150K",  icon: ic.chart,    desc: "Bounded scope with measurable outcome. Cross-partner engagement when the problem spans multiple lanes." },
      { name: "QUARTERLY RETAINER",  dur: "Ongoing",  price: "$15K – $30K / mo", icon: ic.link, desc: "Fractional leadership + advisory. Standing partner access. Best for growth-stage firms needing senior bench." },
      { name: "ANNUAL ADVISORY",     dur: "12 months", price: "$180K – $360K", icon: ic.tie,    desc: "Board-level or federal program support. Named partner on retainer. Often paired with defined project milestones." },
    ];
    tiers.forEach((t, i) => {
      const x = 0.6 + i * 3.1;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.9, w: 2.9, h: 4.9, fill: { color: OFFWHITE }, line: { color: "D8D4CA", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.9, w: 2.9, h: 0.08, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addImage({ data: t.icon, x: x + 0.25, y: 2.15, w: 0.55, h: 0.55 });
      s.addText(t.name, { x: x + 0.25, y: 2.78, w: 2.6, h: 0.4, fontSize: 14, bold: true, color: INK, fontFace: "Calibri", charSpacing: 2, margin: 0 });
      s.addText(t.dur, { x: x + 0.25, y: 3.2, w: 2.6, h: 0.3, fontSize: 10, italic: true, color: MUTED, fontFace: "Calibri", margin: 0 });
      s.addText(t.price, { x: x + 0.25, y: 3.55, w: 2.6, h: 0.5, fontSize: 18, bold: true, color: BRASS, fontFace: "Georgia", margin: 0 });
      s.addText(t.desc, { x: x + 0.25, y: 4.2, w: 2.6, h: 2.5, fontSize: 11, color: SLATE, fontFace: "Calibri", margin: 0, paraSpaceAfter: 6 });
    });
    addFooter(s, 10, TOTAL);
  }

  // ============ SLIDE 11: BILLING POTENTIAL ============
  {
    const s = pres.addSlide();
    s.background = { color: CREAM };
    s.addText("Billing Potential", { x: 0.6, y: 0.4, w: 8, h: 0.6, fontSize: 32, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
    s.addText("Revenue model at 3-partner capacity. $400/hr blended, 48 billable weeks/year.", {
      x: 0.6, y: 1.0, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: SLATE, fontFace: "Calibri", margin: 0,
    });

    // Three scenario cards
    const scen = [
      { label: "CONSERVATIVE", hrs: "15 hrs/wk/partner", rev: "$810K", note: "Part-time ramp; 2 anchor clients + occasional sprints." },
      { label: "MODERATE",     hrs: "20 hrs/wk/partner", rev: "$1.15M", note: "Typical boutique pace; 3 anchor clients + regular projects." },
      { label: "AGGRESSIVE",   hrs: "30 hrs/wk/partner", rev: "$1.94M", note: "Full sell-out; 4+ retainers + project pipeline full." },
    ];
    scen.forEach((sc, i) => {
      const x = 0.6 + i * 4.15;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 3.95, h: 2.5, fill: { color: OFFWHITE }, line: { color: "D8D4CA", width: 1 } });
      s.addShape(pres.shapes.RECTANGLE, { x, y: 1.75, w: 3.95, h: 0.08, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
      s.addText(sc.label, { x: x + 0.25, y: 1.95, w: 3.5, h: 0.35, fontSize: 12, bold: true, color: MUTED, fontFace: "Calibri", charSpacing: 4, margin: 0 });
      s.addText(sc.rev, { x: x + 0.25, y: 2.35, w: 3.5, h: 0.9, fontSize: 44, bold: true, color: INK, fontFace: "Georgia", margin: 0 });
      s.addText("ANNUAL REVENUE", { x: x + 0.25, y: 3.15, w: 3.5, h: 0.3, fontSize: 10, color: BRASS, fontFace: "Calibri", charSpacing: 2, margin: 0 });
      s.addText(sc.hrs, { x: x + 0.25, y: 3.5, w: 3.5, h: 0.3, fontSize: 12, bold: true, color: SLATE, fontFace: "Calibri", margin: 0 });
      s.addText(sc.note, { x: x + 0.25, y: 3.8, w: 3.5, h: 0.45, fontSize: 10, italic: true, color: SLATE, fontFace: "Calibri", margin: 0 });
    });

    // Year 1 grounded model
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 4.55, w: 12.1, h: 2.2, fill: { color: INK }, line: { color: INK, width: 0 } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 4.55, w: 12.1, h: 0.08, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });
    s.addText("YEAR 1 REALISTIC TARGET", { x: 0.85, y: 4.75, w: 12, h: 0.4, fontSize: 12, bold: true, color: BRASS, fontFace: "Calibri", charSpacing: 4, margin: 0 });
    s.addText("$750K – $1.2M", { x: 0.85, y: 5.1, w: 6, h: 0.9, fontSize: 48, bold: true, color: CREAM, fontFace: "Georgia", margin: 0 });
    s.addText([
      { text: "Anchored by Capital Exterior ($114K ARR recurring). ", options: { color: CREAM } },
      { text: "Two more clients at that level = ", options: { color: MUTED } },
      { text: "$342K recurring baseline ", options: { color: BRASS, bold: true } },
      { text: "before any sprint or project revenue.", options: { color: MUTED } },
    ], { x: 7.0, y: 5.2, w: 5.6, h: 1.5, fontSize: 13, fontFace: "Calibri", margin: 0, lineSpacingMultiple: 1.3 });

    addFooter(s, 11, TOTAL);
  }

  // ============ SLIDE 12: ENGAGE ============
  {
    const s = pres.addSlide();
    s.background = { color: INK };
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.25, h: 7.5, fill: { color: BRASS }, line: { color: BRASS, width: 0 } });

    s.addText("ENGAGE", { x: 0.9, y: 0.6, w: 12, h: 0.5, fontSize: 13, color: BRASS, fontFace: "Calibri", charSpacing: 8, margin: 0 });
    s.addText("Let's see if there's a fit.", { x: 0.9, y: 1.15, w: 12, h: 0.9, fontSize: 42, bold: true, color: CREAM, fontFace: "Georgia", margin: 0 });
    s.addText("If your problem crosses lanes — strategy, engineering, federal, or digital — we should talk.", {
      x: 0.9, y: 2.2, w: 11.5, h: 0.6, fontSize: 18, italic: true, color: BRASS, fontFace: "Calibri", margin: 0,
    });

    // Next-step cards
    const steps = [
      { n: "1.", h: "60-min intro call", d: "Free. We hear the problem and say whether it's a fit. If not, we point you somewhere better." },
      { n: "2.", h: "Diagnostic sprint", d: "2 weeks, $25–50K. Written root-cause diagnosis and prioritized next steps. Ends with go / no-go." },
      { n: "3.", h: "Project or retainer", d: "We execute. 90-day project or quarterly retainer depending on scope. Senior-only, throughout." },
    ];
    steps.forEach((st, i) => {
      const x = 0.9 + i * 4.1;
      s.addShape(pres.shapes.RECTANGLE, { x, y: 3.2, w: 3.9, h: 2.5, fill: { color: SHADOW_BG }, line: { color: "2E3B52", width: 1 } });
      s.addText(st.n, { x: x + 0.2, y: 3.35, w: 0.8, h: 0.6, fontSize: 36, bold: true, color: BRASS, fontFace: "Georgia", margin: 0 });
      s.addText(st.h, { x: x + 1.0, y: 3.45, w: 2.8, h: 0.4, fontSize: 16, bold: true, color: CREAM, fontFace: "Calibri", margin: 0 });
      s.addText(st.d, { x: x + 0.2, y: 4.15, w: 3.5, h: 1.4, fontSize: 11, color: MUTED, fontFace: "Calibri", margin: 0, paraSpaceAfter: 4 });
    });

    // Contact
    s.addShape(pres.shapes.RECTANGLE, { x: 0.9, y: 6.0, w: 11.5, h: 0.9, fill: { color: SHADOW_BG }, line: { color: BRASS, width: 1 } });
    s.addText([
      { text: "CONTACT  ", options: { color: BRASS, bold: true, charSpacing: 4 } },
      { text: "jonathan@wdstrategygroup.com   ·   ", options: { color: CREAM } },
      { text: "wdstrategygroup.com", options: { color: CREAM, italic: true } },
    ], { x: 1.1, y: 6.0, w: 11.3, h: 0.9, fontSize: 14, fontFace: "Calibri", valign: "middle", margin: 0 });
  }

  await pres.writeFile({ fileName: "/sessions/beautiful-hopeful-archimedes/mnt/outputs/wdsg-deck/WDSG-pitch-deck.pptx" });
  console.log("Deck written.");
})().catch(err => { console.error(err); process.exit(1); });
