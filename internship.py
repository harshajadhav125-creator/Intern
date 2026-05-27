const pptxgen = require("pptxgenjs");
const React = require("react");
const ReactDOMServer = require("react-dom/server");
const sharp = require("sharp");
const { FaSearch, FaChartLine, FaEdit, FaUsers, FaBullhorn, FaLightbulb, FaStar, FaLinkedin, FaGlobe, FaHandshake, FaTrophy, FaBookOpen } = require("react-icons/fa");
const { MdAnalytics, MdTrendingUp, MdOutlineContentPaste } = require("react-icons/md");

// --- Color Palette ---
const C = {
  navy:    "0A1628",   // deep navy
  blue:    "1A3C6E",   // medium navy
  teal:    "0D9488",   // accent teal
  gold:    "F59E0B",   // gold accent
  white:   "FFFFFF",
  offWhite:"F8FAFC",
  gray:    "64748B",
  lightBg: "EFF6FF",
  card:    "FFFFFF",
};

// --- Icon Helper ---
async function iconPng(IconComp, color = "#FFFFFF", size = 256) {
  const svg = ReactDOMServer.renderToStaticMarkup(
    React.createElement(IconComp, { color, size: String(size) })
  );
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

// --- Shadow Factory ---
const makeShadow = () => ({ type: "outer", blur: 8, offset: 3, angle: 135, color: "000000", opacity: 0.12 });

async function buildPPT() {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_16x9";
  pres.title = "BondsIndia Internship Presentation";

  // =============================================
  // SLIDE 1  Title
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };

    // Decorative teal accent block (left)
    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.35, h: 5.625, fill: { color: C.teal } });
    // Bottom gold strip
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 5.1, w: 9.65, h: 0.525, fill: { color: C.gold } });

    // BondsIndia logo text
    s.addText("BondsIndia", {
      x: 0.6, y: 0.4, w: 5, h: 0.55,
      fontSize: 13, bold: true, color: C.teal, fontFace: "Calibri", margin: 0
    });

    s.addText("Internship Presentation", {
      x: 0.6, y: 1.05, w: 8.5, h: 0.9,
      fontSize: 36, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    s.addText("Digital Marketing Intern — Content Writing Team", {
      x: 0.6, y: 1.95, w: 8, h: 0.5,
      fontSize: 18, color: C.teal, fontFace: "Calibri", margin: 0
    });

    // Divider line
    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 2.6, w: 4, h: 0.04, fill: { color: C.gold } });

    s.addText("A hands-on journey into financial content strategy,\ncompetitor intelligence, and digital brand building.", {
      x: 0.6, y: 2.75, w: 7, h: 1,
      fontSize: 14, color: "A8C4E0", fontFace: "Calibri", margin: 0
    });

    // Bottom right info
    s.addText("Summer Internship  |  2025", {
      x: 6, y: 5.15, w: 3.8, h: 0.42,
      fontSize: 12, color: C.navy, align: "right", bold: true, fontFace: "Calibri", margin: 0
    });
  }

  // =============================================
  // SLIDE 2  About BondsIndia
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.navy } });
    s.addText("About BondsIndia", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Mission Card
    const cards = [
      { x: 0.35, title: "Who They Are", body: "BondsIndia is one of India's leading online platforms for fixed-income securities — making bond investing accessible to retail and institutional investors alike." },
      { x: 3.55, title: "What They Do", body: "The platform offers a curated marketplace for bonds, NCDs, government securities, and other debt instruments with real-time pricing and ratings." },
      { x: 6.75, title: "Why It Matters", body: "In India's rapidly growing fixed-income market, BondsIndia bridges the gap between complex financial instruments and everyday investors." },
    ];

    for (const c of cards) {
      s.addShape(pres.shapes.RECTANGLE, {
        x: c.x, y: 1.05, w: 2.95, h: 3.8,
        fill: { color: C.white }, shadow: makeShadow()
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: c.x, y: 1.05, w: 2.95, h: 0.08,
        fill: { color: C.teal }
      });
      s.addText(c.title, {
        x: c.x + 0.12, y: 1.18, w: 2.7, h: 0.45,
        fontSize: 14, bold: true, color: C.navy, fontFace: "Calibri", margin: 0
      });
      s.addText(c.body, {
        x: c.x + 0.12, y: 1.72, w: 2.72, h: 3,
        fontSize: 12, color: C.gray, fontFace: "Calibri", margin: 0
      });
    }

    // Bottom stat bar
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 5.0, w: 9.3, h: 0.5, fill: { color: C.lightBg } });
    const stats = [
      { label: "Fixed-Income Focus", v: "100%", x: 1.1 },
      { label: "Bonds & NCDs Listed", v: "1000+", x: 3.9 },
      { label: "Industry", v: "FinTech / BFSI", x: 6.7 },
    ];
    for (const st of stats) {
      s.addText(st.v, { x: st.x, y: 5.0, w: 2, h: 0.28, fontSize: 13, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
      s.addText(st.label, { x: st.x, y: 5.28, w: 2, h: 0.22, fontSize: 10, color: C.gray, fontFace: "Calibri", margin: 0 });
    }
  }

  // =============================================
  // SLIDE 3  My Role
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.blue } });
    s.addText("My Role at BondsIndia", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Role box (left)
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.1, w: 4.2, h: 4.1, fill: { color: C.navy }, shadow: makeShadow() });
    s.addText("Digital Marketing Intern\nContent Writing Team", {
      x: 0.55, y: 1.3, w: 3.8, h: 1,
      fontSize: 17, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.55, y: 2.4, w: 3.6, h: 0.04, fill: { color: C.teal } });
    s.addText("Working at the intersection of financial markets and digital communication — crafting content that educates, engages, and converts.", {
      x: 0.55, y: 2.55, w: 3.75, h: 2.4,
      fontSize: 13, color: "A8C4E0", fontFace: "Calibri", margin: 0
    });

    // Responsibilities (right)
    const tasks = [
      "Research for financial content & articles",
      "Competitor analysis across platforms",
      "Blog writing for company website",
      "Marketing strategy research",
      "Supporting the content writing team",
    ];
    s.addText("Key Responsibilities", {
      x: 4.9, y: 1.05, w: 4.8, h: 0.4,
      fontSize: 15, bold: true, color: C.navy, fontFace: "Calibri", margin: 0
    });
    tasks.forEach((t, i) => {
      s.addShape(pres.shapes.RECTANGLE, {
        x: 4.9, y: 1.55 + i * 0.68, w: 4.8, h: 0.58,
        fill: { color: C.white }, shadow: makeShadow()
      });
      s.addShape(pres.shapes.RECTANGLE, {
        x: 4.9, y: 1.55 + i * 0.68, w: 0.07, h: 0.58,
        fill: { color: C.teal }
      });
      s.addText(`${i + 1}. ${t}`, {
        x: 5.05, y: 1.62 + i * 0.68, w: 4.5, h: 0.42,
        fontSize: 12.5, color: C.navy, fontFace: "Calibri", margin: 0
      });
    });
  }

  // =============================================
  // SLIDE 4  Research & Content Writing Process
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.navy } });
    s.addText("Research for Content Creation", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Process flow
    const steps = [
      { n: "01", title: "Topic Identification", desc: "Identified relevant financial topics — bond types, tax implications, yield comparisons, RBI policies — based on target audience needs." },
      { n: "02", title: "Data & Source Research", desc: "Sourced data from SEBI, RBI bulletins, NSE/BSE reports, and credible financial publications to ensure factual accuracy." },
      { n: "03", title: "Audience Analysis", desc: "Analyzed BondsIndia's target segments — HNIs, retail investors, CAs — to align content tone, depth, and vocabulary accordingly." },
      { n: "04", title: "SEO & Keyword Research", desc: "Conducted keyword research to identify high-intent search queries around bond investing, fixed-income, and debt market topics." },
    ];

    steps.forEach((st, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = col === 0 ? 0.35 : 5.2;
      const y = row === 0 ? 1.05 : 3.15;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 1.85, fill: { color: C.white }, shadow: makeShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.55, h: 1.85, fill: { color: i % 2 === 0 ? C.teal : C.blue } });
      s.addText(st.n, { x: x + 0.07, y: y + 0.65, w: 0.4, h: 0.55, fontSize: 13, bold: true, color: C.white, fontFace: "Calibri", align: "center", margin: 0 });
      s.addText(st.title, { x: x + 0.65, y: y + 0.1, w: 3.8, h: 0.4, fontSize: 13, bold: true, color: C.navy, fontFace: "Calibri", margin: 0 });
      s.addText(st.desc, { x: x + 0.65, y: y + 0.55, w: 3.85, h: 1.2, fontSize: 11.5, color: C.gray, fontFace: "Calibri", margin: 0 });
    });
  }

  // =============================================
  // SLIDE 5  Competitor Analysis
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.teal } });
    s.addText("Competitor Analysis", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Platforms covered
    const platforms = [
      { name: "Website & Blog", detail: "Content strategy, blog frequency, SEO structure, keyword targeting, UX/UI positioning" },
      { name: "LinkedIn", detail: "Posting cadence, engagement rates, thought leadership, follower growth tactics" },
      { name: "Social Media", detail: "Instagram, Twitter, YouTube — content formats, hashtag strategy, visual branding" },
    ];

    s.addText("Platforms Analyzed", {
      x: 0.35, y: 0.95, w: 4.4, h: 0.4,
      fontSize: 14, bold: true, color: C.navy, fontFace: "Calibri", margin: 0
    });

    platforms.forEach((p, i) => {
      s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.45 + i * 1.0, w: 4.4, h: 0.85, fill: { color: C.white }, shadow: makeShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.45 + i * 1.0, w: 0.06, h: 0.85, fill: { color: C.gold } });
      s.addText(p.name, { x: 0.5, y: 1.5 + i * 1.0, w: 4.1, h: 0.3, fontSize: 13, bold: true, color: C.navy, fontFace: "Calibri", margin: 0 });
      s.addText(p.detail, { x: 0.5, y: 1.8 + i * 1.0, w: 4.1, h: 0.45, fontSize: 11, color: C.gray, fontFace: "Calibri", margin: 0 });
    });

    // Insights box
    s.addShape(pres.shapes.RECTANGLE, { x: 5.1, y: 0.95, w: 4.55, h: 4.45, fill: { color: C.navy }, shadow: makeShadow() });
    s.addText("Key Insights Uncovered", {
      x: 5.25, y: 1.05, w: 4.2, h: 0.4,
      fontSize: 14, bold: true, color: C.gold, fontFace: "Calibri", margin: 0
    });
    const insights = [
      "Most competitors lack educational, long-form bond content — a clear content gap",
      "LinkedIn is underutilized in the fixed-income space; low competition for thought leadership",
      "Visual explainers (infographics, short videos) drive significantly higher engagement",
      "Competitor blogs rarely target retail investor keywords — an SEO opportunity",
      "Brand differentiation through trust signals (SEBI, RBI references) is minimal across rivals",
    ];
    insights.forEach((ins, i) => {
      s.addText([
        { text: "→ ", options: { bold: true, color: C.teal } },
        { text: ins, options: { color: "CBD5E1" } }
      ], { x: 5.25, y: 1.55 + i * 0.7, w: 4.2, h: 0.6, fontSize: 11.5, fontFace: "Calibri", margin: 0 });
    });
  }

  // =============================================
  // SLIDE 6  Blog Writing
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.blue } });
    s.addText("Blog Writing — Published on BondsIndia Website", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 24, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Blog 1 card
    const blogs = [
      {
        num: "Blog 01", x: 0.35,
        subtitle: "Financial Education Article",
        process: ["Topic research and outline creation", "Data gathering from SEBI/RBI/NSE", "SEO-optimised draft writing", "Editing & formatting for web readability"],
        focus: "Target audience: First-time bond investors seeking simplified explanations of debt markets."
      },
      {
        num: "Blog 02", x: 5.15,
        subtitle: "Market Analysis / Explainer",
        process: ["Competitor blog gap analysis to select topic", "In-depth research on market trends", "Crafting narrative with investor perspective", "Incorporating data points & internal links"],
        focus: "Target audience: HNIs and experienced investors looking for actionable market insights."
      }
    ];

    blogs.forEach(bl => {
      s.addShape(pres.shapes.RECTANGLE, { x: bl.x, y: 1.05, w: 4.5, h: 4.3, fill: { color: C.white }, shadow: makeShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x: bl.x, y: 1.05, w: 4.5, h: 0.1, fill: { color: C.teal } });
      s.addShape(pres.shapes.RECTANGLE, { x: bl.x, y: 1.15, w: 1.3, h: 0.42, fill: { color: C.gold } });
      s.addText(bl.num, { x: bl.x + 0.08, y: 1.2, w: 1.15, h: 0.32, fontSize: 12, bold: true, color: C.navy, fontFace: "Calibri", margin: 0 });
      s.addText(bl.subtitle, { x: bl.x + 0.15, y: 1.65, w: 4.15, h: 0.38, fontSize: 14, bold: true, color: C.navy, fontFace: "Calibri", margin: 0 });

      s.addText("Writing Process:", { x: bl.x + 0.15, y: 2.1, w: 4.1, h: 0.3, fontSize: 12, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
      bl.process.forEach((p, i) => {
        s.addText([
          { text: `${i + 1}. `, options: { bold: true, color: C.teal } },
          { text: p, options: { color: C.gray } }
        ], { x: bl.x + 0.15, y: 2.45 + i * 0.45, w: 4.1, h: 0.4, fontSize: 11.5, fontFace: "Calibri", margin: 0 });
      });

      s.addShape(pres.shapes.RECTANGLE, { x: bl.x + 0.15, y: 4.35, w: 4.15, h: 0.75, fill: { color: C.lightBg } });
      s.addText(bl.focus, { x: bl.x + 0.25, y: 4.42, w: 3.95, h: 0.62, fontSize: 10.5, color: C.blue, fontFace: "Calibri", italic: true, margin: 0 });
    });
  }

  // =============================================
  // SLIDE 7  Marketing Strategy Research
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.navy } });
    s.addText("Competitor Marketing Strategy Research", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 24, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    const areas = [
      { title: "Content Marketing", findings: "Top competitors publish 2-4 blogs/week; topics skew toward mutual funds vs bonds — revealing BondsIndia's niche advantage in fixed-income content dominance." },
      { title: "SEO Strategy", findings: "Competitors target broad keywords ('investment tips'). BondsIndia can win with long-tail debt/bond-specific keywords that have high intent but lower competition." },
      { title: "Social Proof & Trust", findings: "Winning brands prominently feature SEBI registration, rating agency badges, and testimonials. Trust signalling is a key differentiator in fintech." },
      { title: "Email & Retention", findings: "Competitors with high retention use weekly newsletters with market updates. Content-driven email engagement drives repeat site visits." },
      { title: "Video & Visual Content", findings: "Short-form explainer videos on Instagram Reels and YouTube Shorts outperform text posts 3-5x in engagement in the fintech space." },
      { title: "Community Building", findings: "LinkedIn groups, Discord communities, and investor forums are underutilized by bond platforms — a blue ocean opportunity for BondsIndia." },
    ];

    areas.forEach((a, i) => {
      const col = i % 2, row = Math.floor(i / 2);
      const x = col === 0 ? 0.35 : 5.2;
      const y = 1.05 + row * 1.5;
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 1.3, fill: { color: C.white }, shadow: makeShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x, y, w: 4.6, h: 0.07, fill: { color: row === 0 ? C.teal : row === 1 ? C.gold : C.blue } });
      s.addText(a.title, { x: x + 0.12, y: y + 0.12, w: 4.35, h: 0.32, fontSize: 12.5, bold: true, color: C.navy, fontFace: "Calibri", margin: 0 });
      s.addText(a.findings, { x: x + 0.12, y: y + 0.46, w: 4.35, h: 0.78, fontSize: 10.5, color: C.gray, fontFace: "Calibri", margin: 0 });
    });
  }

  // =============================================
  // SLIDE 8  Supporting Content Team
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.teal } });
    s.addText("Assisting the Content Writing Team", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    // Left: What I did
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 1.05, w: 4.3, h: 4.3, fill: { color: C.white }, shadow: makeShadow() });
    s.addText("How I Supported the Team", {
      x: 0.5, y: 1.15, w: 4.0, h: 0.4,
      fontSize: 14, bold: true, color: C.navy, fontFace: "Calibri", margin: 0
    });

    const supports = [
      "Provided background research notes and data points for senior writers' articles",
      "Compiled competitor content benchmarks for editorial planning",
      "Proof-read and suggested improvements on drafts before publication",
      "Maintained a content calendar and tracking sheet for team deliverables",
      "Sourced credible statistics and references from SEBI, RBI, AMFI, and NSE",
    ];
    supports.forEach((sp, i) => {
      s.addShape(pres.shapes.RECTANGLE, { x: 0.5, y: 1.65 + i * 0.7, w: 3.95, h: 0.58, fill: { color: C.lightBg } });
      s.addText([
        { text: "✓ ", options: { bold: true, color: C.teal } },
        { text: sp, options: { color: C.navy } }
      ], { x: 0.6, y: 1.72 + i * 0.7, w: 3.75, h: 0.45, fontSize: 11, fontFace: "Calibri", margin: 0 });
    });

    // Right: Skills Applied
    s.addShape(pres.shapes.RECTANGLE, { x: 4.95, y: 1.05, w: 4.7, h: 4.3, fill: { color: C.navy }, shadow: makeShadow() });
    s.addText("Skills Applied in This Role", {
      x: 5.1, y: 1.15, w: 4.4, h: 0.4,
      fontSize: 14, bold: true, color: C.gold, fontFace: "Calibri", margin: 0
    });

    const skills = [
      { s: "Financial Research", d: "Navigating SEBI/RBI/NSE data sources" },
      { s: "Content Writing", d: "SEO-driven long-form & short-form writing" },
      { s: "Analytical Thinking", d: "Synthesizing data into actionable insights" },
      { s: "Collaboration", d: "Working within a structured content team" },
      { s: "Attention to Detail", d: "Fact-checking in a regulated industry" },
    ];
    skills.forEach((sk, i) => {
      s.addText(sk.s, { x: 5.1, y: 1.7 + i * 0.73, w: 4.35, h: 0.3, fontSize: 12.5, bold: true, color: C.teal, fontFace: "Calibri", margin: 0 });
      s.addText(sk.d, { x: 5.1, y: 2.0 + i * 0.73, w: 4.35, h: 0.3, fontSize: 11, color: "A8C4E0", fontFace: "Calibri", margin: 0 });
    });
  }

  // =============================================
  // SLIDE 9  Key Learnings & Findings
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.offWhite };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 10, h: 0.85, fill: { color: C.blue } });
    s.addText("Key Learnings & Findings", {
      x: 0.5, y: 0.1, w: 9, h: 0.65,
      fontSize: 26, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    const learnings = [
      {
        cat: "Financial Markets",
        items: [
          "Deep understanding of Indian debt markets — bonds, NCDs, G-Secs, corporate bonds",
          "How RBI monetary policy decisions directly impact bond yields and investor sentiment",
          "The difference between primary and secondary bond markets",
        ],
        color: C.teal, x: 0.35
      },
      {
        cat: "Digital Marketing",
        items: [
          "Content strategy is a long-term investment — SEO results take 3-6 months to materialize",
          "Competitor analysis is foundational; it reveals gaps before you begin creating",
          "Platform-specific content formats matter — LinkedIn ≠ Instagram ≠ website blog",
        ],
        color: C.gold, x: 5.15
      }
    ];

    learnings.forEach(l => {
      s.addShape(pres.shapes.RECTANGLE, { x: l.x, y: 1.05, w: 4.5, h: 4.3, fill: { color: C.white }, shadow: makeShadow() });
      s.addShape(pres.shapes.RECTANGLE, { x: l.x, y: 1.05, w: 4.5, h: 0.42, fill: { color: l.color } });
      s.addText(l.cat, { x: l.x + 0.12, y: 1.1, w: 4.2, h: 0.32, fontSize: 14, bold: true, color: C.white, fontFace: "Calibri", margin: 0 });
      l.items.forEach((item, i) => {
        s.addShape(pres.shapes.RECTANGLE, { x: l.x + 0.15, y: 1.6 + i * 1.2, w: 4.2, h: 1.05, fill: { color: C.lightBg } });
        s.addText([
          { text: "→ ", options: { bold: true, color: l.color } },
          { text: item }
        ], { x: l.x + 0.25, y: 1.67 + i * 1.2, w: 4.0, h: 0.9, fontSize: 11.5, color: C.navy, fontFace: "Calibri", margin: 0 });
      });
    });

    // Bottom callout
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 5.1, w: 9.3, h: 0.4, fill: { color: C.navy } });
    s.addText("\"Working in a SEBI-regulated environment taught me how compliance shapes every word of financial content.\"", {
      x: 0.5, y: 5.15, w: 9.0, h: 0.32,
      fontSize: 11, italic: true, color: C.teal, fontFace: "Calibri", align: "center", margin: 0
    });
  }

  // =============================================
  // SLIDE 10  Conclusion / Thank You
  // =============================================
  {
    const s = pres.addSlide();
    s.background = { color: C.navy };

    s.addShape(pres.shapes.RECTANGLE, { x: 0, y: 0, w: 0.35, h: 5.625, fill: { color: C.teal } });
    s.addShape(pres.shapes.RECTANGLE, { x: 0.35, y: 5.1, w: 9.65, h: 0.525, fill: { color: C.gold } });

    s.addText("Takeaways & Conclusion", {
      x: 0.6, y: 0.35, w: 8.5, h: 0.7,
      fontSize: 30, bold: true, color: C.white, fontFace: "Calibri", margin: 0
    });

    s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.12, w: 4.5, h: 0.04, fill: { color: C.gold } });

    const takeaways = [
      "Finance + Digital Marketing = Powerful combination for a BFSI career",
      "Research and data literacy are non-negotiable in financial content creation",
      "Competitor intelligence directly shapes smarter content decisions",
      "Published blogs demonstrate the ability to communicate complex financial concepts clearly",
      "This internship validated my interest in FinTech, BFSI, and financial communication",
    ];

    takeaways.forEach((t, i) => {
      s.addText([
        { text: `${i + 1}. `, options: { bold: true, color: C.gold } },
        { text: t, options: { color: "CBD5E1" } }
      ], { x: 0.6, y: 1.3 + i * 0.63, w: 6.2, h: 0.55, fontSize: 12.5, fontFace: "Calibri", margin: 0 });
    });

    // Right: Looking ahead
    s.addShape(pres.shapes.RECTANGLE, { x: 7.1, y: 1.05, w: 2.55, h: 3.85, fill: { color: "0F2340" }, shadow: makeShadow() });
    s.addText("Looking Ahead", { x: 7.2, y: 1.15, w: 2.3, h: 0.38, fontSize: 12, bold: true, color: C.gold, fontFace: "Calibri", margin: 0 });
    const ahead = ["CFA / NISM certifications", "Debt market analysis", "FinTech content strategy", "Financial journalism"];
    ahead.forEach((a, i) => {
      s.addText(`→ ${a}`, { x: 7.2, y: 1.62 + i * 0.7, w: 2.3, h: 0.55, fontSize: 11, color: "A8C4E0", fontFace: "Calibri", margin: 0 });
    });

    s.addText("Thank You", {
      x: 0.6, y: 4.65, w: 5, h: 0.5,
      fontSize: 22, bold: true, color: C.teal, fontFace: "Calibri", margin: 0
    });
    s.addText("Open to questions and discussion!", {
      x: 0.6, y: 5.12, w: 6, h: 0.3,
      fontSize: 12, color: C.navy, fontFace: "Calibri", bold: true, margin: 0
    });
  }

  await pres.writeFile({ fileName: "/home/claude/BondsIndia_Internship.pptx" });
  console.log("Done!");
}

buildPPT().catch(console.error);
