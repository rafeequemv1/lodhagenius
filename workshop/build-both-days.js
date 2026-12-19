const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fs = require("fs");
const T = require("react-icons/tb");
const { applyTheme } = require("/root/.claude/skills/synced/0121b958-5c0e-4e83-b0ed-2943881073e5_d9ab2dac-2cbc-4fba-b0d7-d07003be15d5/pptx/scripts/apply_theme.js");

const THEME = {
  name: "Illustrating your Science",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E1A3C", lt1: "FFFFFF", dk2: "55516E", lt2: "F2F1F7",
    accent1: "F2545B", accent2: "1A9E8F", accent3: "F4B942", accent4: "6C63FF",
    accent5: "7CB342", accent6: "E0789F", hlink: "1A9E8F", folHlink: "6C63FF",
  },
};
const HEX = THEME.colors;
const OUT = "/home/user/lodhagenius/workshop/Illustrating-your-Science.pptx";

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Illustrating your Science – Day 1 and Day 2";
  pres.author = "Rafeeque Mavoor";
  const C = pres.SchemeColor;
  const ACC = [C.accent1, C.accent2, C.accent3, C.accent4, C.accent5, C.accent6];
  const W = 13.333;

  // ---------- icons ----------
  const iconCache = {};
  async function icon(name, color = "FFFFFF") {
    const k = name + color;
    if (!iconCache[k]) {
      const svg = RDS.renderToStaticMarkup(React.createElement(T[name], { size: 256, color: "#" + color }));
      const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
      iconCache[k] = "image/png;base64," + buf.toString("base64");
    }
    return iconCache[k];
  }
  async function iconCircle(slide, name, x, y, d, fill, id) {
    slide.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: id + "-circle" });
    const p = d * 0.22;
    slide.addImage({ data: await icon(name), x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, altText: name.replace("Tb", "") + " icon", objectName: id + "-icon" });
  }
  function card(slide, x, y, w, h, id, fill = C.background2) {
    slide.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { type: "none" }, objectName: id });
  }
  function txt(slide, text, o) {
    slide.addText(text, Object.assign({ isTextBox: true, margin: 0, valign: "top", color: C.text1, fontSize: 14 }, o));
  }

  // ---------- layouts ----------
  pres.defineSlideMaster({
    title: "Title dark",
    background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.8, y: 2.35, w: 8.2, h: 1.5, fontSize: 48, bold: true, color: C.background1, fontFace: THEME.headFontFace, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.0, w: 8.2, h: 1.4, fontSize: 20, color: C.background1, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Section dark",
    background: { color: C.text1 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.8, y: 2.6, w: 8.5, h: 1.3, fontSize: 40, bold: true, color: C.background1, valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.05, w: 8.5, h: 1.2, fontSize: 18, color: C.background1, valign: "top", margin: 0 }, text: "" } },
    ],
    slideNumber: { x: 12.2, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.background1, align: "right" },
  });
  pres.defineSlideMaster({
    title: "Title only",
    background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 0.35, w: 12.1, h: 0.9, fontSize: 34, bold: true, color: C.text1, valign: "middle", margin: 0 }, text: "" } },
      { text: { text: "Illustrating your Science · Day 1", options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.text2, align: "right" },
  });
  pres.defineSlideMaster({
    title: "Title only Day 2",
    background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { placeholder: { options: { name: "title", type: "title", align: "left", x: 0.6, y: 0.35, w: 12.1, h: 0.9, fontSize: 34, bold: true, color: C.text1, valign: "middle", margin: 0 }, text: "" } },
      { text: { text: "Illustrating your Science · Day 2", options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.text2, align: "right" },
  });

  const S = (master, section) => pres.addSlide({ masterName: master, sectionTitle: section });
  const title = (s, t) => s.addText(t, { placeholder: "title" });

  {
  // ======================= 1. Title =======================
  pres.addSection({ title: "Day 1: Welcome" });
  let s = S("Title dark", "Day 1: Welcome");
  // logo pill
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.8, y: 0.6, w: 3.3, h: 0.9, rectRadius: 0.15, fill: { color: C.background1 }, line: { type: "none" }, objectName: "logo-pill" });
  s.addImage({ path: "/home/user/lodhagenius/logos/lodha-genius.png", x: 1.0, y: 0.74, w: 1.597, h: 0.62, altText: "Lodha Genius logo", objectName: "logo-lodha" });
  s.addImage({ path: "/home/user/lodhagenius/logos/iiser-pune.png", x: 2.95, y: 0.74, w: 0.745, h: 0.62, altText: "IISER Pune logo", objectName: "logo-iiser" });
  title(s, "Illustrating your Science");
  s.addText([
    { text: "How to present your project ideas creatively", options: { breakLine: true } },
    { text: "Day 1 · Sat 19 Dec 2026 · 4:30–6:30 pm", options: { fontSize: 16, color: C.accent3 } },
  ], { placeholder: "body" });
  txt(s, "Rafeeque Mavoor · Lodha Genius Advanced Science Circle with IISER Pune", { x: 0.8, y: 6.55, w: 8, h: 0.4, fontSize: 14, color: C.background1, objectName: "byline" });
  // icon constellation
  const cons = [["TbMicroscope", 10.1, 1.0, 1.2], ["TbTelescope", 11.5, 1.9, 1.0], ["TbAtom", 9.6, 2.5, 0.9], ["TbDna2", 10.8, 3.3, 1.3], ["TbMathFunction", 9.5, 4.3, 1.0], ["TbDroplet", 11.6, 4.8, 0.9], ["TbSun", 10.5, 5.2, 0.8]];
  for (let i = 0; i < cons.length; i++) await iconCircle(s, cons[i][0], cons[i][1], cons[i][2], cons[i][3], ACC[i % 6], "deco" + i);
  s.addNotes("Amogh introduces at 4:30. Thank Amogh and the LGIP team. Mention: 37 of you have already shared plans on the app, and we will use them today.");

  // ======================= 2. Today's plan =======================
  s = S("Title only", "Day 1: Welcome");
  title(s, "Today's plan");
  const agenda = [
    ["What you shared", "TbChartInfographic"], ["The 5-second test", "TbHourglass"], ["Five principles", "TbBulb"], ["Formats, tools, Canva", "TbPalette"],
    ["Your plans: feedback", "TbMessageCircle"], ["Sketch sprint", "TbPencil"], ["Before tomorrow", "TbCalendar"],
  ];
  for (let i = 0; i < agenda.length; i++) {
    const col = i % 4, row = Math.floor(i / 4);
    const x = 0.6 + col * 3.1, y = 1.55 + row * 2.6;
    card(s, x, y, 2.85, 2.25, "agenda-card" + i);
    await iconCircle(s, agenda[i][1], x + 0.3, y + 0.3, 0.75, ACC[i % 6], "agenda" + i);
    txt(s, String(i + 1), { x: x + 1.85, y: y + 0.3, w: 0.7, h: 0.75, fontSize: 32, bold: true, color: C.text2, align: "right", valign: "middle", fontFace: THEME.headFontFace, objectName: "agenda-num" + i });
    txt(s, agenda[i][0], { x: x + 0.3, y: y + 1.3, w: 2.35, h: 0.8, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: "agenda-label" + i });
  }
  s.addNotes("Two hours, with a 2-3 minute break after the first hour (around 5:30, Amogh's suggestion). Most of the second hour is about YOUR plans. Timing for you: 4:35 what you shared, 4:45 5-second test, 4:55 principles, 5:30 break, 5:33 formats/tools/Canva, 5:50 feedback, 6:10 sketch sprint, 6:30 end.");

  // ======================= 3. What you shared =======================
  s = S("Title only", "Day 1: Welcome");
  title(s, "You've already shared 37 plans");
  const formats = ["Slides, 3D model", "Not sure yet", "Not sure yet", "Infographic, Diagram, Slides, 3D model", "Not sure yet", "Slides", "Infographic, 3D model", "Poster, Diagram, 3D model", "Poster, Diagram", "Infographic, Diagram, Slides, Animation / video", "Animation / video", "Poster", "Infographic, Slides, 3D model", "3D model", "Diagram, Slides, Animation / video", "Diagram, Slides, Animation / video", "Not sure yet", "3D model", "Poster, Infographic, Diagram", "Not sure yet", "3D model", "Animation / video, Not sure yet", "Not sure yet", "Not sure yet", "Animation / video, 3D model", "Poster, Infographic, Animation / video", "Poster", "Poster, 3D model", "Poster, Diagram", "Poster, Infographic, 3D model", "Not sure yet", "Not sure yet", "Poster, Infographic, Diagram", "Poster, Infographic, Slides, Not sure yet", "Poster, Comic", "Poster", "3D model"];
  const cnt = {};
  formats.forEach(f => f.split(", ").forEach(x => cnt[x] = (cnt[x] || 0) + 1));
  const order = Object.keys(cnt).sort((a, b) => cnt[a] - cnt[b]);
  card(s, 0.6, 1.55, 3.6, 2.4, "stat-card1");
  txt(s, String(formats.length), { x: 0.9, y: 1.75, w: 3, h: 1.2, fontSize: 66, bold: true, color: C.accent1, fontFace: THEME.headFontFace, objectName: "stat-plans" });
  txt(s, "plans shared on the app, out of 55 students", { x: 0.9, y: 3.0, w: 3.1, h: 0.8, fontSize: 15, color: C.text2, objectName: "stat-plans-label" });
  card(s, 0.6, 4.2, 3.6, 2.4, "stat-card2");
  txt(s, String(cnt["Not sure yet"]), { x: 0.9, y: 4.4, w: 3, h: 1.2, fontSize: 66, bold: true, color: C.accent2, fontFace: THEME.headFontFace, objectName: "stat-unsure" });
  txt(s, "said \"Not sure yet\" about the format. Good: that's what today is for", { x: 0.9, y: 5.65, w: 3.1, h: 0.9, fontSize: 15, color: C.text2, objectName: "stat-unsure-label" });
  s.addChart(pres.charts.BAR, [{ name: "Plans", labels: order, values: order.map(k => cnt[k]) }], {
    x: 4.6, y: 1.45, w: 8.2, h: 5.3, barDir: "bar", chartColors: [HEX.accent4],
    showTitle: true, title: "Formats you're thinking about (you could pick more than one)", titleFontSize: 14, titleColor: HEX.dk1, titleFontFace: "+mn-lt",
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 13, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.dk2, catAxisLabelFontSize: 13, catAxisLabelFontFace: "+mn-lt", valAxisHidden: true,
    valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, barGapWidthPct: 50,
    objectName: "formats-chart",
  });
  s.addNotes("Counts come straight from the app. 3D models are the favourite. Only one person picked a comic, which is worth a thought for younger visitors.");

  // ======================= 3b. Everyone's projects =======================
  s = S("Title only", "Day 1: Welcome");
  title(s, "Who's working on what");
  const grpC = [C.accent1, C.accent4, C.accent2, C.accent3, C.accent5];
  const grpN = ["Microbes + dye clean-up", "Telescope + light", "River water + glacier ice", "Maths, computing, city planning", "Biology lab, chemistry, devices"];
  const roster = [
    [0, "Kalapi Karandikar", "The Last Carbon: LDPE-eating microbes in Winogradsky columns"],
    [0, "Mithun Prabhu", "The Last Carbon: LDPE-eating microbes in Winogradsky columns"],
    [0, "Arshika Sinha", "LDPE-degrading microbes in a Winogradsky column"],
    [0, "Chinmayee Alhat", "The Last Carbon: LDPE-degrading microbes in an ecosystem"],
    [0, "Anay Sharma", "Dye degradation by photocatalysis"],
    [0, "Aadit Mehta", "Photocatalytic degradation of dyes"],
    [1, "Arnav Shah", "Automate a telescope to observe occultations"],
    [1, "Aayush Jha", "Observing Beyond: precision tracking by automated telescope"],
    [1, "Ishaan Puranik", "Tracking precisely with our automated telescope mount"],
    [1, "Reyansh Thirivikram", "Occultations: importance of observations"],
    [1, "Aarya Kuwar", "Hide and seek of the celestial bodies: occultations"],
    [1, "Atharv Madhav", "Various properties of light"],
    [1, "Siddharth Sheth", "Spectrums and refraction in prisms and other light sources"],
    [1, "Ankur Peshwa", "Visualising light"],
    [1, "Shiven Vishnu Lamba", "Identifying spectrums"],
    [2, "Sarthak Akude", "Analysis of river water across 3 months"],
    [2, "Arjun Abhay Ghanekar", "River water profiling for the Mula-Mutha"],
    [2, "Aaradhya Kapase", "Evaluating Mutha River pollution"],
    [2, "Paarth Natu", "Aquatic ecotoxicology"],
    [2, "Unma Kaushik", "Effects of internal debris in glacial melt"],
    [2, "Kanishk Gupta", "Solar irradiance on ice with evenly spread debris"],
    [3, "Ira Swar", "Minimax urban planning: equitable facility location"],
    [3, "Pratyush B.", "Equitable urban utility location via network analysis"],
    [3, "Sharanya N", "Graph theory"],
    [3, "Tejas Deepak Krishna", "Ternary tic-tac-toe algorithm"],
    [3, "Abhiram Nivarthy", "Conditional probability and the binomial distribution"],
    [3, "Riya Trivedi", "Number theory and prime numbers"],
    [3, "Vedant B", "Emergence in computational models"],
    [3, "Zohair Laxmidhar", "A passive memory system for AI agents"],
    [4, "Hanika Girish Patil", "The basic processes in a biology lab"],
    [4, "Kavya Sahu", "The life of a plasmid"],
    [4, "Aditya", "Mitochondria count in normal vs drug-treated cells"],
    [4, "Nandini Gapchup", "Normal vs drug-treated mitochondria"],
    [4, "Sharadha T", "Metal-organic frameworks with \u03B3-cyclodextrins"],
    [4, "Soham Penurkar", "Synthesis of \u03B1-benzoin oxime"],
    [4, "Deeptangshu Poddar", "How to detect copper and molybdenum traces"],
    [4, "Arjun Bhatavadekar", "Auto plant watering system"],
  ];
  // legend
  let lx = 0.6;
  for (let g = 0; g < 5; g++) {
    s.addShape(pres.shapes.OVAL, { x: lx, y: 1.32, w: 0.16, h: 0.16, fill: { color: grpC[g] }, line: { type: "none" }, objectName: "leg-dot" + g });
    const lw = 0.25 + grpN[g].length * 0.068;
    txt(s, grpN[g], { x: lx + 0.22, y: 1.25, w: lw, h: 0.3, fontSize: 11, color: C.text2, objectName: "leg" + g });
    lx += lw + 0.35;
  }
  const perCol = Math.ceil(roster.length / 2), rh = 0.27;
  roster.forEach((r, i) => {
    const col = Math.floor(i / perCol), row = i % perCol;
    const x = 0.6 + col * 6.2, y = 1.72 + row * rh;
    if (row % 2 === 0) s.addShape(pres.shapes.RECTANGLE, { x, y, w: 5.95, h: rh, fill: { color: C.background2 }, line: { type: "none" }, objectName: "ros-bg" + i });
    txt(s, String(i + 1), { x: x + 0.02, y, w: 0.3, h: rh, fontSize: 10, bold: true, color: C.text2, align: "right", valign: "middle", objectName: "ros-num" + i });
    s.addShape(pres.shapes.OVAL, { x: x + 0.4, y: y + 0.065, w: 0.14, h: 0.14, fill: { color: grpC[r[0]] }, line: { type: "none" }, objectName: "ros-dot" + i });
    txt(s, r[1], { x: x + 0.62, y, w: 1.7, h: rh, fontSize: 10, bold: true, valign: "middle", objectName: "ros-name" + i });
    txt(s, r[2], { x: x + 2.32, y, w: 3.6, h: rh, fontSize: 10, color: C.text2, valign: "middle", objectName: "ros-title" + i });
  });
  s.addNotes("Everyone who has shared a plan on the app so far, grouped by topic (the same groups as tomorrow's team rooms). Titles shortened a little to fit. If you're not on this list yet, post your plan on the app tonight.");

  // ======================= 5b. Sketch collage =======================
  s = S("Title only", "Day 1: Welcome");
  title(s, "Sketches you've already shared");
  const SK = "/tmp/claude-0/s/584542121378/scratchpad/sketches/";
  const sk = [
    [SK + "31-Chinmayee_Alhat.jpeg", 0.6, 1.45, 2.8, 4.1, "Chinmayee Alhat", "The Last Carbon"],
    [SK + "5-Sharadha_T.jpeg", 3.8, 1.45, 2.89, 2.05, "Sharadha T", "MOFs with \u03B3-cyclodextrins"],
    [SK + "37-Nandini_Gapchup_crop.jpeg", 6.94, 1.45, 2.25, 2.05, "Nandini Gapchup", "Normal vs drug-treated cells"],
    [SK + "16-Unma_Kaushik.jpeg", 3.8, 4.15, 3.48, 1.4, "Unma Kaushik", "Debris in glacial melt"]];
  for (let i = 0; i < sk.length; i++) {
    const [p, x, y, w, h, who, what] = sk[i];
    s.addShape(pres.shapes.RECTANGLE, { x: x - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: C.background1 }, line: { color: "D9D7E3", width: 1 }, shadow: { type: "outer", color: "1E1A3C", opacity: 0.18, blur: 6, offset: 2, angle: 90 }, objectName: "sk-frame" + i });
    s.addImage({ path: p, x, y, w, h, altText: "Sketch by " + who + ": " + what, objectName: "sk-img" + i });
    s.addText([{ text: who, options: { bold: true, breakLine: true } }, { text: what, options: { color: C.text2 } }], { x, y: y + h + 0.1, w: Math.max(w, 2.6), h: 0.5, fontSize: 11, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: "sk-label" + i });
  }
  // right column
  const rx = 9.5;
  await iconCircle(s, "TbPhoto", rx, 1.5, 0.8, C.accent2, "sk-icon");
  txt(s, "4 of 37", { x: rx + 1.0, y: 1.55, w: 2.2, h: 0.7, fontSize: 32, bold: true, color: C.accent2, fontFace: THEME.headFontFace, valign: "middle", objectName: "sk-count" });
  txt(s, "plans came with a sketch", { x: rx, y: 2.45, w: 3.2, h: 0.4, fontSize: 15, color: C.text2, objectName: "sk-count-label" });
  txt(s, [
    { text: "A main picture you can't miss", options: { bullet: true, breakLine: true } },
    { text: "Labels right on the drawing", options: { bullet: true, breakLine: true } },
    { text: "Change over time, as a strip", options: { bullet: true } },
  ], { x: rx, y: 3.2, w: 3.2, h: 1.6, fontSize: 15, paraSpaceAfter: 6, objectName: "sk-lessons" });
  card(s, rx, 5.0, 3.2, 1.55, "sk-cta", C.accent3);
  txt(s, "Pencil sketches count. Bring yours tomorrow!", { x: rx + 0.25, y: 5.15, w: 2.75, h: 1.25, fontSize: 16, bold: true, valign: "middle", objectName: "sk-cta-text" });
  s.addNotes("All four sketches uploaded to the app, shown with the students' names. Chinmayee's already uses a main picture, zoom bubbles and a week-by-week strip: ask her to say one sentence about it.");

  // ======================= 4. The 5-second test =======================
  s = S("Title only", "Day 1: Welcome");
  title(s, "At National Science Day, you get about 5 seconds");
  txt(s, "Visitors walk past dozens of projects on 28 February. Your illustration has to stop them, then reward them for staying.", { x: 0.6, y: 1.4, w: 12, h: 0.8, fontSize: 18, color: C.text2, objectName: "lede" });
  const steps = [["TbEye", "5 seconds", "Notice", "One striking picture and a short title make them stop."], ["TbBulb", "30 seconds", "Understand", "They get the question you asked and why it matters."], ["TbBrain", "5 minutes", "Remember", "Data, method and results for those who want depth."]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.2;
    card(s, x, 2.5, 3.8, 3.9, "step-card" + i);
    await iconCircle(s, steps[i][0], x + 0.35, 2.85, 1.0, ACC[i], "step" + i);
    txt(s, steps[i][1], { x: x + 1.55, y: 3.0, w: 2.1, h: 0.4, fontSize: 14, color: C.text2, objectName: "step-time" + i });
    txt(s, steps[i][2], { x: x + 1.55, y: 3.35, w: 2.1, h: 0.5, fontSize: 24, bold: true, fontFace: THEME.headFontFace, objectName: "step-name" + i });
    txt(s, steps[i][3], { x: x + 0.35, y: 4.25, w: 3.1, h: 1.8, fontSize: 16, objectName: "step-desc" + i });
    if (i < 2) s.addImage({ data: await icon("TbArrowRight", HEX.dk2), x: x + 3.83, y: 4.2, w: 0.34, h: 0.34, altText: "arrow", objectName: "step-arrow" + i });
  }
  s.addNotes("Ask: think of a poster you remember. What made you stop? Take 2-3 answers in chat.");

  // ======================= 4a. 5-second test: bad vs good poster =======================
  const PW = 4.0, PH = 5.5;
  async function badPoster(x, y, k) {
    const f = n => n * k;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: PW * k, h: PH * k, fill: { color: "D6EAF8" }, line: { color: "8F8DA0", width: 1 }, objectName: "bad-frame" });
    txt(s, "Quantitative Assessment of Volumetric Water Loss Attributable to Faucet Leakage in Residential and Institutional Settings: A Preliminary Investigation", { x: x + f(0.15), y: y + f(0.1), w: f(3.7), h: f(0.55), fontSize: f(9), bold: true, color: "2E4053", align: "center", objectName: "bad-title" });
    txt(s, "Student A, Student B, Student C, Student D \u00B7 Department of Science \u00B7 Imaginary School", { x: x + f(0.15), y: y + f(0.66), w: f(3.7), h: f(0.15), fontSize: f(5), color: "7F8C8D", align: "center", objectName: "bad-auth" });
    const para = "Water scarcity is an increasingly significant concern in many regions. Leaking faucets represent a frequently overlooked contributor to domestic water wastage. In this preliminary investigation, the volumetric loss associated with a continuously dripping faucet was quantified under controlled conditions using a graduated cylinder over defined time intervals, and the results were extrapolated to daily, weekly and monthly estimates.";
    const col = (cx, items) => { let cy = y + f(0.9); items.forEach(([h, body, hc], i) => { txt(s, h, { x: cx, y: cy, w: f(1.75), h: f(0.16), fontSize: f(7), bold: true, color: hc, objectName: "bad-h" + cx + i }); txt(s, body, { x: cx, y: cy + f(0.17), w: f(1.75), h: f(0.85), fontSize: f(4.3), color: "566573", objectName: "bad-p" + cx + i }); cy += f(1.05); }); };
    col(x + f(0.15), [["ABSTRACT", para, "C0392B"], ["1. INTRODUCTION", para, "D35400"], ["2. MATERIALS AND METHODS", para + " A stopwatch was used.", "27AE60"], ["3. HYPOTHESIS", para, "8E44AD"]]);
    col(x + f(2.1), [["4. RESULTS", para, "16A085"], ["5. DISCUSSION", para, "C0392B"], ["6. CONCLUSION", para, "2980B9"]]);
    s.addShape(pres.shapes.RECTANGLE, { x: x + f(2.1), y: y + f(4.1), w: f(1.75), h: f(0.75), fill: { color: "FFFFFF" }, line: { color: "AAB7B8", width: 0.5 }, objectName: "bad-fig" });
    txt(s, "Figure 1: Cumulative volume (mL) versus elapsed time (min) for trials 1\u20135 (n = 5), error bars represent standard deviation", { x: x + f(2.12), y: y + f(4.55), w: f(1.7), h: f(0.3), fontSize: f(3.8), color: "7F8C8D", objectName: "bad-figcap" });
    txt(s, "REFERENCES: [1] Author A. et al. (2019) J. Water 12:34\u201356. [2] Author B. (2020) Water Res. 7:1\u20139. [3] Author C. et al. (2021)", { x: x + f(0.15), y: y + f(5.05), w: f(3.7), h: f(0.35), fontSize: f(4), color: "7F8C8D", objectName: "bad-ref" });
  }
  async function goodPoster(x, y, k) {
    const f = n => n * k;
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: PW * k, h: PH * k, fill: { color: C.background1 }, line: { color: "8F8DA0", width: 1 }, objectName: "good-frame" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + f(0.2), y: y + f(0.2), w: f(3.6), h: f(0.8), rectRadius: 0.05, fill: { color: C.text1 }, line: { type: "none" }, objectName: "good-titlebg" });
    s.addText("How much water does one dripping tap waste?", { x: x + f(0.2), y: y + f(0.2), w: f(3.6), h: f(0.8), fontSize: f(15), bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, fontFace: THEME.headFontFace, objectName: "good-title" });
    // tap
    s.addShape(pres.shapes.RECTANGLE, { x: x + f(0.3), y: y + f(1.3), w: f(1.15), h: f(0.26), fill: { color: "9E9E9E" }, line: { type: "none" }, objectName: "tap-pipe" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + f(1.2), y: y + f(1.3), w: f(0.26), h: f(0.55), fill: { color: "9E9E9E" }, line: { type: "none" }, objectName: "tap-spout" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + f(0.7), y: y + f(1.15), w: f(0.35), h: f(0.15), fill: { color: "616161" }, line: { type: "none" }, objectName: "tap-handle" });
    [1.97, 2.22, 2.47].forEach((dy, i) => s.addShape(pres.shapes.OVAL, { x: x + f(1.27), y: y + f(dy), w: f(0.12), h: f(0.17), fill: { color: "29B6F6" }, line: { type: "none" }, objectName: "drop" + i }));
    s.addShape(pres.shapes.TRAPEZOID, { x: x + f(0.9), y: y + f(2.75), w: f(0.85), h: f(0.6), rotate: 180, fill: { color: "1E88E5" }, line: { type: "none" }, objectName: "bucket" });
    txt(s, "1 drip a second", { x: x + f(0.2), y: y + f(3.4), w: f(1.8), h: f(0.25), fontSize: f(9), align: "center", color: C.text2, objectName: "good-rate" });
    s.addImage({ data: await icon("TbArrowRight", HEX.dk2), x: x + f(1.85), y: y + f(1.95), w: f(0.35), h: f(0.35), altText: "arrow", objectName: "good-arrow" });
    txt(s, "15", { x: x + f(2.2), y: y + f(1.1), w: f(1.6), h: f(0.8), fontSize: f(44), bold: true, color: "1E88E5", align: "center", fontFace: THEME.headFontFace, objectName: "good-num" });
    txt(s, "buckets a month", { x: x + f(2.2), y: y + f(1.85), w: f(1.6), h: f(0.3), fontSize: f(11), bold: true, align: "center", objectName: "good-unit" });
    for (let b = 0; b < 15; b++) s.addShape(pres.shapes.TRAPEZOID, { x: x + f(2.32 + (b % 5) * 0.28), y: y + f(2.3 + Math.floor(b / 5) * 0.32), w: f(0.22), h: f(0.22), rotate: 180, fill: { color: "90CAF9" }, line: { type: "none" }, objectName: "mini-bucket" + b });
    const pn = [["Why?", "Our school taps drip all day"], ["How?", "Caught the drips in a jug for 1 hour"], ["Found", "One tap fills about 15 buckets a month"]];
    for (let i = 0; i < 3; i++) {
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + f(0.2 + i * 1.22), y: y + f(3.75), w: f(1.14), h: f(0.95), rectRadius: 0.04, fill: { color: ACC[i + 1] }, line: { type: "none" }, objectName: "good-panel" + i });
      s.addText([{ text: pn[i][0], options: { bold: true, breakLine: true, fontSize: f(9) } }, { text: pn[i][1], options: { fontSize: f(7) } }], { x: x + f(0.26 + i * 1.22), y: y + f(3.78), w: f(1.02), h: f(0.89), color: i === 1 ? C.text1 : C.background1, valign: "middle", margin: 0, isTextBox: true, objectName: "good-ptext" + i });
    }
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + f(0.2), y: y + f(4.85), w: f(3.6), h: f(0.5), rectRadius: 0.04, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "good-take" });
    s.addText("Fix one drip. Save 15 buckets.", { x: x + f(0.2), y: y + f(4.85), w: f(3.6), h: f(0.5), fontSize: f(12), bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "good-taketext" });
  }
  async function testSlide(label, draw) {
    s = S("Title only", "Day 1: Welcome");
    title(s, "5-second test: poster " + label);
    await iconCircle(s, "TbClock", 0.6, 1.6, 0.9, C.accent3, "fs-clock" + label);
    txt(s, "Look for 5 seconds", { x: 0.6, y: 2.7, w: 3.6, h: 0.6, fontSize: 24, bold: true, fontFace: THEME.headFontFace, objectName: "fs-look" + label });
    txt(s, [{ text: "Then type in the chat:", options: { breakLine: true } }, { text: "What is poster " + label + " about?", options: { bold: true, color: C.accent1 } }], { x: 0.6, y: 3.4, w: 3.6, h: 1.0, fontSize: 18, objectName: "fs-ask" + label });
    txt(s, "Imaginary project, made-up numbers", { x: 0.6, y: 6.3, w: 3.6, h: 0.35, fontSize: 11, italic: true, color: C.text2, objectName: "fs-note" + label });
    await draw(4.67, 1.3, 1.0);
    s.addNotes("Show for 5 seconds only, then switch to a blank screen or the next slide and ask the chat: what was it about? Read out 3-4 answers.");
  }
  await testSlide("A", badPoster);
  await testSlide("B", goodPoster);
  // reveal
  s = S("Title only", "Day 1: Welcome");
  title(s, "Which poster passed the 5-second test?");
  const k2 = 0.56;
  await badPoster(0.6, 1.4, k2);
  await goodPoster(6.8, 1.4, k2);
  const verdict = [[3.0, "Poster A: failed", C.accent1, "TbX", ["Title is jargon, 20 words long", "No main picture", "Every section shouts in a different colour", "The answer is hidden in paragraph 4"]],
    [9.2, "Poster B: passed", C.accent2, "TbCheck", ["Title is a question anyone can ask", "One big picture: tap \u2192 buckets", "One number people remember: 15", "A takeaway to repeat at home"]]];
  for (const [vx, head, col, ic, pts] of verdict) {
    await iconCircle(s, ic, vx, 1.45, 0.6, col, "v" + ic);
    txt(s, head, { x: vx + 0.75, y: 1.5, w: 2.9, h: 0.5, fontSize: 18, bold: true, color: col, fontFace: THEME.headFontFace, objectName: "vh" + ic });
    txt(s, pts.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })), { x: vx, y: 2.25, w: 3.5, h: 2.4, fontSize: 14, paraSpaceAfter: 6, objectName: "vp" + ic });
  }
  card(s, 3.0, 4.95, 9.7, 1.4, "fs-same", C.background2);
  txt(s, [{ text: "Same project, same data. ", options: { bold: true } }, { text: "Only the design changed. Tomorrow: hold your own sketch to the camera for 5 seconds. Can the class say what it's about?" }], { x: 3.25, y: 5.05, w: 9.3, h: 1.2, fontSize: 16, valign: "middle", objectName: "fs-same-text" });
  s.addNotes("Compare the chat answers for A and B. Most people can say B is about a dripping tap wasting water; for A they usually only say 'water' or nothing.");

  // ======================= 4b. Great science illustrations =======================
  pres.addSection({ title: "Day 1: Great examples" });
  const EXD = "/tmp/claude-0/s/584542121378/scratchpad/examples/";
  const greats = [
    ["Great examples: maps that changed minds", [
      ["snow.jpg", "John Snow's cholera map", "London, 1854", "One main picture: each death is a small bar, and they cluster around one water pump.", "River water and city-planning teams: put your data on a map.", "John Snow, 1854. Public domain, via Wikimedia Commons"],
      ["nightingale.jpg", "Florence Nightingale's rose diagram", "1858", "Show change: each wedge is a month; the blue wedges are deaths from preventable disease.", "Teams with numbers: one chart people can read in 5 seconds.", "Florence Nightingale, 1858. Public domain, via Wikimedia Commons"]]],
    ["Great examples: one picture, a whole story", [
      ["minard.png", "Charles Minard's map of Napoleon's march", "1869", "The band's width is the army's size: it shrinks from 422,000 men to 10,000 as you follow it.", "Long experiments: draw your weeks as one journey.", "Charles Joseph Minard, 1869. Public domain, via Wikimedia Commons"],
      ["goodsell.png", "David Goodsell's painting of an E. coli cell", "RCSB PDB-101", "Make the invisible visible: every molecule drawn to scale, in calm, simple colours.", "Microbe, mitochondria, plasmid and MOF teams.", "David S. Goodsell, RCSB Protein Data Bank (PDB-101)"]]],
    ["Great examples: beauty, then plain words", [
      ["haeckel.jpg", "Ernst Haeckel, Art Forms in Nature", "1899\u20131904", "Beauty pulls people in, then the detail teaches: these are diatoms, tiny algae in a drop of water.", "Microscope teams: arrange what you saw as a pattern.", "Ernst Haeckel, Kunstformen der Natur. Public domain, via Wikimedia Commons"],
      ["xkcd_side.png", "xkcd: \u201CUp Goer Five\u201D (turned sideways)", "2012", "A moon rocket explained using only the 1,000 most common English words.", "Everyone: can you explain your project with no jargon?", "Randall Munroe, xkcd.com/1133. CC BY-NC 2.5"]]],
  ];
  for (let g = 0; g < greats.length; g++) {
    s = S("Title only", "Day 1: Great examples");
    title(s, greats[g][0]);
    for (let k = 0; k < 2; k++) {
      const [file, name, when, lesson, tryit, credit] = greats[g][1][k];
      const x = 0.6 + k * 6.2, fw = 5.9, fy = 1.4, fh = 3.3, p = EXD + file;
      if (fs.existsSync(p)) {
        const m = await sharp(p).metadata();
        let w = fw, h = fw * m.height / m.width; if (h > fh) { h = fh; w = fh * m.width / m.height; }
        s.addShape(pres.shapes.RECTANGLE, { x, y: fy, w: fw, h: fh, fill: { color: C.background2 }, line: { type: "none" }, objectName: "gr-bg" + k });
        s.addImage({ path: p, x: x + (fw - w) / 2, y: fy + (fh - h) / 2, w, h, altText: name + " (" + when + ")", objectName: "gr-img" + k });
      } else {
        s.addShape(pres.shapes.RECTANGLE, { x, y: fy, w: fw, h: fh, fill: { color: C.background2 }, line: { color: "B8B6C6", width: 1.5, dashType: "dash" }, objectName: "gr-ph" + k });
        s.addText([{ text: "Paste image here", options: { bold: true, breakLine: true } }, { text: name + " (" + when + ")", options: { fontSize: 12 } }], { x, y: fy, w: fw, h: fh, fontSize: 16, color: C.text2, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "gr-ph-text" + k });
      }
      txt(s, [{ text: name, options: { bold: true } }, { text: "  \u00B7  " + when, options: { color: C.text2 } }], { x, y: 4.85, w: fw, h: 0.4, fontSize: 16, fontFace: THEME.headFontFace, objectName: "gr-name" + k });
      txt(s, lesson, { x, y: 5.28, w: fw, h: 0.62, fontSize: 13, objectName: "gr-lesson" + k });
      txt(s, [{ text: "Try it: ", options: { bold: true, color: C.accent2 } }, { text: tryit }], { x, y: 5.92, w: fw, h: 0.4, fontSize: 13, objectName: "gr-try" + k });
      txt(s, credit, { x, y: 6.4, w: fw, h: 0.3, fontSize: 9, italic: true, color: C.text2, objectName: "gr-credit" + k });
    }
    s.addNotes("Examples from outside the workshop, about 1.5 minutes per slide. Ask: what do you notice first? Then point to the principle it shows. Credits are on the slide; keep them if you share the deck.");
  }

  // ======================= 5. Section: principles =======================
  pres.addSection({ title: "Day 1: Principles" });
  s = S("Section dark", "Day 1: Principles");
  title(s, "Five principles of a clear science illustration");
  s.addText("Each one comes with examples from your own plans", { placeholder: "body" });
  for (let i = 0; i < 5; i++) {
    s.addShape(pres.shapes.OVAL, { x: 10.0 + (i % 2) * 1.3, y: 1.2 + i * 1.0, w: 0.85, h: 0.85, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "num-circle" + i });
    s.addText(String(i + 1), { x: 10.0 + (i % 2) * 1.3, y: 1.2 + i * 1.0, w: 0.85, h: 0.85, fontSize: 24, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, fontFace: THEME.headFontFace, objectName: "num" + i });
  }

  // ======================= 6. P1 One main picture =======================
  s = S("Title only", "Day 1: Principles");
  title(s, "1. Decide what people see first");
  txt(s, [
    { text: "Pick one main picture and make it the biggest thing on the page.", options: { bullet: true, breakLine: true } },
    { text: "Everything else supports it: smaller, quieter, around it.", options: { bullet: true, breakLine: true } },
    { text: "If you can't say what the main picture is, the viewer can't either.", options: { bullet: true } },
  ], { x: 0.6, y: 1.5, w: 5.4, h: 2.4, fontSize: 18, paraSpaceAfter: 10, objectName: "p1-bullets" });
  card(s, 0.6, 4.3, 5.4, 2.2, "p1-quote-card", C.background2);
  txt(s, [
    { text: "\u201CThe first thing people will see is our actual Winogradsky column jars, because the colourful layers immediately create curiosity.\u201D", options: { italic: true, breakLine: true } },
    { text: "Chinmayee", options: { fontSize: 14, color: C.text2, bold: true } }, { text: " \u00B7 The Last Carbon: microbes that eat plastic bags (LDPE), grown in layered Winogradsky jars", options: { fontSize: 12, color: C.text2 } },
  ], { x: 0.9, y: 4.55, w: 4.8, h: 1.8, fontSize: 16, objectName: "p1-quote" });
  // two mini posters
  const mp = (x, good, id) => {
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.5, w: 2.9, h: 4.0, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.25 }, objectName: id + "-frame" });
    s.addShape(pres.shapes.RECTANGLE, { x: x + 0.25, y: 1.7, w: 2.4, h: 0.3, fill: { color: C.text1 }, line: { type: "none" }, objectName: id + "-title" });
    if (good) {
      s.addShape(pres.shapes.OVAL, { x: x + 0.45, y: 2.25, w: 2.0, h: 2.0, fill: { color: C.accent2 }, line: { type: "none" }, objectName: id + "-hero" });
      for (let j = 0; j < 3; j++) s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.25 + j * 0.83, y: 4.5, w: 0.7, h: 0.75, rectRadius: 0.08, fill: { color: ACC[j + 2] }, line: { type: "none" }, objectName: id + "-box" + j });
    } else {
      for (let j = 0; j < 13; j++) s.addShape(pres.shapes.RECTANGLE, { x: x + 0.25, y: 2.25 + j * 0.24, w: j % 4 === 3 ? 1.6 : 2.4, h: 0.09, fill: { color: "C9C7D6" }, line: { type: "none" }, objectName: id + "-line" + j });
    }
  };
  mp(6.6, false, "bad"); mp(9.9, true, "good");
  await iconCircle(s, "TbX", 7.75, 5.7, 0.6, C.accent1, "bad-mark");
  await iconCircle(s, "TbCheck", 11.05, 5.7, 0.6, C.accent2, "good-mark");
  txt(s, "Wall of text", { x: 6.6, y: 6.35, w: 2.9, h: 0.4, fontSize: 14, align: "center", color: C.text2, objectName: "bad-label" });
  txt(s, "One main picture", { x: 9.9, y: 6.35, w: 2.9, h: 0.4, fontSize: 14, align: "center", color: C.text2, objectName: "good-label" });
  s.addNotes("Ask each student to type in chat: 'My main picture is ___'. Read a few aloud.");

  // ======================= 7. P2 Layers =======================
  s = S("Title only", "Day 1: Principles");
  title(s, "2. Build layers: a child, a visitor, a professor");
  txt(s, "Many of you asked how to reach young children and professors at once. Don't choose: stack layers.", { x: 0.6, y: 1.4, w: 12, h: 0.6, fontSize: 18, color: C.text2, objectName: "lede" });
  const layers = [["Hook", "A 10-year-old gets it", "One picture + one sentence, no jargon. \u201CMicrobes in a bottle are eating plastic.\u201D", C.accent3, 9.0],
    ["Explain", "A curious visitor gets it", "How it works in 3 steps: setup → what changes → what you measure.", C.accent2, 10.3],
    ["Depth", "A professor gets it", "Your variables, replicates, graphs and the limits of your result.", C.accent4, 11.6]];
  for (let i = 0; i < 3; i++) {
    const y = 2.25 + i * 1.5, w = layers[i][4];
    const x = (W - w) / 2;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h: 1.3, rectRadius: 0.12, fill: { color: layers[i][3] }, line: { type: "none" }, objectName: "layer" + i });
    txt(s, layers[i][0], { x: x + 0.35, y: y + 0.22, w: 1.9, h: 0.5, fontSize: 24, bold: true, color: i === 0 ? C.text1 : C.background1, fontFace: THEME.headFontFace, objectName: "layer-name" + i });
    txt(s, layers[i][1], { x: x + 0.35, y: y + 0.75, w: 2.6, h: 0.4, fontSize: 14, color: i === 0 ? C.text1 : C.background1, objectName: "layer-who" + i });
    txt(s, layers[i][2], { x: x + 3.1, y: y + 0.25, w: w - 3.4, h: 0.9, fontSize: 16, valign: "middle", color: i === 0 ? C.text1 : C.background1, objectName: "layer-desc" + i });
  }
  s.addNotes("Asked by Atharv, Kalapi, Chinmayee, Anay, Mithun, Aditya. The top layer is biggest on the poster; the depth layer can be small text, a handout or a QR code.");

  // ======================= 8. P3 Analogies =======================
  s = S("Title only", "Day 1: Principles");
  title(s, "3. Swap jargon for an analogy");
  const ana = [["TbAtom", "Metal-organic frameworks", "\u201CA football field of surface packed into a ketchup sachet\u201D", "Sharadha: building MOFs from \u03B3-cyclodextrin, a ring of 8 sugar units. Already in the plan"],
    ["TbBrain", "Memory for AI agents", "Like how your brain keeps a short note now and files the rest for later", "Zohair: a passive memory system that lets AI agents remember past chats"],
    ["TbLeaf", "Winogradsky column", "A layered mini-world in a bottle, each layer with its own residents", "Kalapi, Mithun, Arshika, Chinmayee: microbes in jars of mud that may eat plastic bags"],
    ["TbRoute", "Facility location", "Where should the town put one hospital so nobody lives too far?", "Ira & Pratyush: maths to place hospitals and utilities fairly across a city"]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 2.6;
    card(s, x, y, 5.9, 2.35, "ana-card" + i);
    await iconCircle(s, ana[i][0], x + 0.3, y + 0.3, 0.9, ACC[i], "ana" + i);
    txt(s, ana[i][1], { x: x + 1.45, y: y + 0.3, w: 4.2, h: 0.4, fontSize: 14, bold: true, color: C.text2, objectName: "ana-topic" + i });
    txt(s, ana[i][2], { x: x + 1.45, y: y + 0.7, w: 4.2, h: 1.1, fontSize: 17, objectName: "ana-text" + i });
    txt(s, ana[i][3], { x: x + 1.45, y: y + 1.65, w: 4.2, h: 0.6, fontSize: 11, italic: true, color: C.text2, objectName: "ana-who" + i });
  }
  s.addNotes("Exercise: in chat, finish 'My project is like ___'. An analogy is a hook, not a replacement for the real science.");

  // ======================= 9. P4 Story =======================
  s = S("Title only", "Day 1: Principles");
  title(s, "4. Tell it as a story: Why? How? What for?");
  txt(s, [{ text: "Aayush's plan already uses this structure: ", options: { bold: true } }, { text: "an automated telescope mount that turns against the Earth's spin so a star stays in view. Why: stars drift. How: a stepper motor. What for: catching occultations. It works for every project." }], { x: 0.6, y: 1.25, w: 12.1, h: 0.8, fontSize: 15, color: C.text2, objectName: "lede" });
  const story = [["Why?", "The problem", "Dyes in rivers make people sick", "TbTarget"], ["How?", "What you did", "Light + a catalyst break dye molecules apart", "TbFlask"], ["What did you find?", "The result", "Coloured water turns clear in X hours", "TbChartLine"], ["What for?", "Why it matters", "A cheap, reusable way to clean waste water", "TbSparkles"]];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.1;
    card(s, x, 2.3, 2.8, 4.2, "story-card" + i);
    await iconCircle(s, story[i][3], x + 0.3, 2.6, 0.85, ACC[i], "story" + i);
    txt(s, story[i][0], { x: x + 0.3, y: 3.65, w: 2.3, h: 0.9, fontSize: 22, bold: true, fontFace: THEME.headFontFace, objectName: "story-q" + i });
    txt(s, story[i][1], { x: x + 0.3, y: 4.5, w: 2.3, h: 0.4, fontSize: 14, color: C.text2, objectName: "story-sub" + i });
    txt(s, story[i][2], { x: x + 0.3, y: 5.0, w: 2.3, h: 1.3, fontSize: 15, italic: true, objectName: "story-eg" + i });
  }
  s.addNotes("Example row uses the dye photocatalysis plans (Anay, Aadit). Ask them to fill in the real result once they have it.");

  // ======================= 10. P5 Show change =======================
  s = S("Title only", "Day 1: Principles");
  title(s, "5. Show change: before and after, side by side");
  // before / after jars
  const jar = (x, fill, label, id) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.9, w: 1.9, h: 3.1, rectRadius: 0.2, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 2 }, objectName: id + "-jar" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x + 0.12, y: 2.6, w: 1.66, h: 2.28, rectRadius: 0.16, fill: { color: fill }, line: { type: "none" }, objectName: id + "-liquid" });
    txt(s, label, { x, y: 5.15, w: 1.9, h: 0.4, fontSize: 16, bold: true, align: "center", objectName: id + "-label" });
  };
  jar(0.9, C.accent6, "Before", "before");
  s.addImage({ data: await icon("TbSun", HEX.accent3), x: 3.05, y: 2.7, w: 0.9, h: 0.9, altText: "light", objectName: "sun" });
  s.addImage({ data: await icon("TbArrowRight", HEX.dk2), x: 3.1, y: 3.7, w: 0.8, h: 0.8, altText: "arrow", objectName: "ba-arrow" });
  jar(4.2, "DCEFEA", "After", "after");
  txt(s, "Same frame, same angle, same scale. Only one thing changes.", { x: 0.6, y: 5.7, w: 5.8, h: 0.8, fontSize: 16, color: C.text2, objectName: "ba-caption" });
  const chg = [["Dye clean-up", "coloured water → clear water"], ["Mitochondria", "intact vs fragmented, side by side"], ["Winogradsky columns", "week 1 → week 15 as a strip of photos"], ["Glacier ice", "time-lapse of ice with and without debris"], ["River water", "December → January → February"]];
  for (let i = 0; i < chg.length; i++) {
    const y = 1.55 + i * 1.0;
    s.addShape(pres.shapes.OVAL, { x: 7.0, y: y + 0.12, w: 0.5, h: 0.5, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "chg-dot" + i });
    txt(s, [{ text: chg[i][0], options: { bold: true, breakLine: true } }, { text: chg[i][1], options: { color: C.text2 } }], { x: 7.75, y, w: 5.0, h: 0.85, fontSize: 16, objectName: "chg" + i });
  }
  s.addNotes("Bonus (not a principle): let them touch it. Ira, Ankur, Riya, Tejas and Vedant all want interactive pieces. Show the rule, then let visitors discover the surprise.");

  // ======================= 11. Section: break =======================
  pres.addSection({ title: "Day 1: Break" });
  s = S("Section dark", "Day 1: Break");
  title(s, "2-minute break");
  s.addText("Stand up, stretch, refill your water. Back at 5:33 pm.", { placeholder: "body" });
  await iconCircle(s, "TbCoffee", 10.3, 2.6, 2.0, C.accent3, "break");

  // ======================= 12. Formats =======================
  pres.addSection({ title: "Day 1: Formats and tools" });
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Pick the format that fits your idea");
  const fm = [["TbLayoutBoard", "Poster", "The whole story at one glance", "River water, telescope"], ["TbChartInfographic", "Infographic", "A process or numbers, step by step", "Biology lab protocols"], ["TbVectorBezier", "Diagram", "How a mechanism or setup works", "Telescope mount, ice setup"],
    ["TbCube", "3D model", "Structures people can hold and turn", "MOF lattice, Winogradsky jars"], ["TbMovie", "Animation / video", "Change over time", "Plasmid journey, LDPE weeks"], ["TbHandClick", "Interactive", "Rules people can test themselves", "Tic-tac-toe, city planner, primes"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.5 + Math.floor(i / 3) * 2.65;
    card(s, x, y, 3.85, 2.4, "fmt-card" + i);
    await iconCircle(s, fm[i][0], x + 0.3, y + 0.3, 0.8, ACC[i], "fmt" + i);
    txt(s, fm[i][1], { x: x + 1.3, y: y + 0.42, w: 2.4, h: 0.5, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: "fmt-name" + i });
    txt(s, fm[i][2], { x: x + 0.3, y: y + 1.25, w: 3.3, h: 0.5, fontSize: 15, objectName: "fmt-best" + i });
    txt(s, "e.g. " + fm[i][3], { x: x + 0.3, y: y + 1.8, w: 3.3, h: 0.4, fontSize: 12, italic: true, color: C.text2, objectName: "fmt-eg" + i });
  }
  s.addNotes("Most of you will combine two: a 3D model or live demo as the main picture, plus a poster that explains it.");

  // ======================= 13. Poster anatomy =======================
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Layout 1: anatomy of a poster that works");
  const px = 0.9, py = 1.45, pw = 4.4, ph = 5.3;
  s.addShape(pres.shapes.RECTANGLE, { x: px, y: py, w: pw, h: ph, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: "poster-frame" });
  const pparts = [[px + 0.25, py + 0.2, pw - 0.5, 0.55, C.text1, "1"], [px + 0.25, py + 0.95, pw - 0.5, 2.3, C.accent2, "2"], [px + 0.25, py + 3.45, 1.2, 1.1, C.accent3, "3"], [px + 1.6, py + 3.45, 1.2, 1.1, C.accent3, "3"], [px + 2.95, py + 3.45, 1.2, 1.1, C.accent3, "3"], [px + 0.25, py + 4.7, pw - 0.5, 0.4, C.accent1, "4"]];
  pparts.forEach((p, i) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: p[0], y: p[1], w: p[2], h: p[3], rectRadius: 0.06, fill: { color: p[4] }, line: { type: "none" }, objectName: "poster-part" + i });
    s.addText(p[5], { x: p[0], y: p[1], w: p[2], h: p[3], fontSize: 18, bold: true, color: p[5] === "3" ? C.text1 : C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "poster-num" + i });
  });
  const anat = [["1", "Title as a claim or question", "\u201CCan microbes eat our plastic bags?\u201D beats \u201CBiostimulation of LDPE…\u201D", C.text1],
    ["2", "Main picture: 40–50% of the space", "Your column, mount, lens over the river, or model.", C.accent2],
    ["3", "Three panels: Why · How · What we found", "A picture in each, max ~40 words each.", C.accent3],
    ["4", "One-line takeaway", "The sentence you want people to repeat at home.", C.accent1]];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.3;
    s.addShape(pres.shapes.OVAL, { x: 6.0, y, w: 0.6, h: 0.6, fill: { color: anat[i][3] }, line: { type: "none" }, objectName: "anat-dot" + i });
    s.addText(anat[i][0], { x: 6.0, y, w: 0.6, h: 0.6, fontSize: 18, bold: true, color: i === 2 ? C.text1 : C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "anat-num" + i });
    txt(s, [{ text: anat[i][1], options: { bold: true, fontSize: 18, breakLine: true } }, { text: anat[i][2], options: { color: C.text2 } }], { x: 6.85, y: y - 0.05, w: 5.9, h: 1.15, fontSize: 15, objectName: "anat" + i });
  }
  txt(s, "Readers scan top-left → bottom-right. Names, QR code and references go small at the bottom.", { x: 6.0, y: 6.45, w: 6.8, h: 0.4, fontSize: 13, italic: true, color: C.text2, objectName: "anat-foot" });
  s.addNotes("Answers Aayush's and Aditya's questions on how to organise a poster.");

  // ======================= 13b. Alternative layouts =======================
  async function layoutSlide(o) {
    s = S("Title only", "Day 1: Formats and tools");
    title(s, o.title);
    const px = 0.9, py = 1.45, pw = 4.4, ph = 5.3;
    s.addShape(pres.shapes.RECTANGLE, { x: px, y: py, w: pw, h: ph, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: o.id + "-frame" });
    (o.lines || []).forEach((l, i) => s.addShape(pres.shapes.LINE, { x: px + l[0], y: py + l[1], w: l[2], h: l[3], flipV: !!l[4], line: { color: HEX.dk2, width: 1.5, endArrowType: l[5] ? "triangle" : undefined, beginArrowType: l[6] ? "triangle" : undefined }, objectName: o.id + "-line" + i }));
    o.parts.forEach((p, i) => {
      const col = [C.text1, C.accent2, C.accent3, C.accent1, C.accent4][p[4]];
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px + p[0], y: py + p[1], w: p[2], h: p[3], rectRadius: 0.06, fill: { color: col }, line: { type: "none" }, objectName: o.id + "-part" + i });
      s.addText(p[5], { x: px + p[0], y: py + p[1], w: p[2], h: p[3], fontSize: p[6] || 16, bold: true, color: p[4] === 2 ? C.text1 : C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: o.id + "-num" + i });
    });
    const dc = [C.text1, C.accent2, C.accent3, C.accent1];
    s.addShape(pres.shapes.RECTANGLE, { x: 6.0, y: 1.4, w: 0.07, h: 0.95, fill: { color: C.accent4 }, line: { type: "none" }, objectName: o.id + "-why-bar" });
    txt(s, [{ text: "Why this layout: ", options: { bold: true, color: C.accent4 } }, { text: o.why }], { x: 6.25, y: 1.4, w: 6.5, h: 0.95, fontSize: 13, valign: "middle", objectName: o.id + "-why" });
    for (let i = 0; i < 4; i++) {
      const y = 2.55 + i * 0.85;
      s.addShape(pres.shapes.OVAL, { x: 6.0, y, w: 0.5, h: 0.5, fill: { color: dc[i] }, line: { type: "none" }, objectName: o.id + "-dot" + i });
      s.addText(String(i + 1), { x: 6.0, y, w: 0.5, h: 0.5, fontSize: 15, bold: true, color: i === 2 ? C.text1 : C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: o.id + "-dn" + i });
      txt(s, [{ text: o.guide[i][0], options: { bold: true, fontSize: 15, breakLine: true } }, { text: o.guide[i][1], options: { color: C.text2 } }], { x: 6.75, y: y - 0.05, w: 6.0, h: 0.8, fontSize: 12.5, objectName: o.id + "-g" + i });
    }
    card(s, 6.0, 6.0, 6.75, 0.75, o.id + "-best", C.background2);
    const bestRuns = [{ text: "Best for: ", options: { bold: true, color: C.accent2 } }];
    o.best.forEach((b, j) => { bestRuns.push({ text: b[0], options: { bold: true } }); bestRuns.push({ text: " (" + b[1] + ")" + (j < o.best.length - 1 ? ", " : ""), options: { color: C.text2 } }); });
    if (o.also && o.also.length) { bestRuns.push({ text: "   Also: ", options: { bold: true, color: C.accent4 } }); bestRuns.push({ text: o.also.join(", "), options: { color: C.text2 } }); }
    txt(s, bestRuns, { x: 6.15, y: 6.03, w: 6.5, h: 0.7, fontSize: o.best.length > 8 ? 9 : 10, valign: "middle", objectName: o.id + "-besttext" });
    s.addNotes(o.notes);
  }

  await layoutSlide({
    id: "lay2", why: "Choose it when your result is a difference between two conditions. Side by side, visitors see the change in one glance, before reading a word.", title: "Layout 2: before vs after",
    parts: [[0.25, 0.2, 3.9, 0.55, 0, "1"], [0.25, 0.95, 1.75, 2.6, 1, "2"], [2.4, 0.95, 1.75, 2.6, 4, "2"], [0.25, 3.75, 1.75, 0.75, 2, "3"], [2.4, 3.75, 1.75, 0.75, 2, "3"], [0.25, 4.7, 3.9, 0.4, 3, "4"]],
    lines: [[2.03, 2.25, 0.34, 0, false, true]],
    guide: [["Title names the difference", "\u201CWhat does Antimycin A do to a cell's power stations?\u201D"],
      ["Two pictures, same size, same angle", "Only one thing should change between them. Label the change right on the picture."],
      ["A number under each side", "\u201C26 particles \u2192 9 particles\u201D, \u201Cblue \u2192 clear in 2 hours\u201D"],
      ["One line: how you did it, and why it matters", "Keep the method small; the comparison is the star."]],
    best: [["Anay", "dye clean-up"], ["Aadit", "dye clean-up"], ["Unma", "glacier debris"], ["Kanishk", "sunlight on debris ice"], ["Nandini", "mitochondria and drug"], ["Aditya", "mitochondria count"]], also: [],
    notes: "Use when your result is a difference between two conditions. Same scale on both sides is the rule people break most often.",
  });

  await layoutSlide({
    id: "lay3", why: "Choose it when your project is a process or happens over time. Steps in order turn weeks of work into a story people can follow from start to finish.", title: "Layout 3: a journey in steps",
    parts: [[0.25, 0.2, 3.9, 0.55, 0, "1"], [0.25, 0.95, 1.1, 1.15, 1, "2a"], [1.65, 0.95, 1.1, 1.15, 1, "2b"], [3.05, 0.95, 1.1, 1.15, 1, "2c"], [3.05, 2.4, 1.1, 1.15, 1, "2d"], [1.65, 2.4, 1.1, 1.15, 1, "2e"], [0.25, 2.4, 1.1, 1.15, 2, "3"], [0.25, 3.8, 3.9, 0.8, 4, "Result"], [0.25, 4.75, 3.9, 0.35, 3, "4", 13]],
    lines: [[1.37, 1.52, 0.26, 0, false, true], [2.77, 1.52, 0.26, 0, false, true], [3.6, 2.12, 0, 0.26, false, true], [2.77, 2.97, 0.26, 0, false, false, true], [1.37, 2.97, 0.26, 0, false, false, true]],
    guide: [["Title is the journey's question", "\u201CCan mud in a bottle eat plastic in 15 weeks?\u201D"],
      ["3\u20136 numbered steps, one picture each", "Same style in every box, like a comic strip. Arrows show the order."],
      ["Make the step that matters stand out", "Colour or enlarge the moment something changed."],
      ["End on the result, then one takeaway", "The last box is the biggest: what you found."]],
    best: [["Kalapi", "LDPE microbes"], ["Mithun", "LDPE microbes"], ["Arshika", "LDPE microbes"], ["Chinmayee", "LDPE microbes"], ["Soham", "benzoin oxime synthesis"], ["Deeptangshu", "Cu/Mo detection"], ["Kavya", "life of a plasmid"], ["Hanika", "biology lab basics"]], also: ["Anay", "Aadit", "Reyansh", "Aarya", "Arjun B."],
    notes: "Use when your project is a process or happens over time. The snake shape (left to right, then back) fits more steps on a tall poster.",
  });

  await layoutSlide({
    id: "lay4", why: "Choose it when one object or system is the star. The big picture stops people, and the call-outs explain each part right where it is, so no long text panel is needed.", title: "Layout 4: one picture, many call-outs",
    parts: [[0.25, 0.2, 3.9, 0.55, 0, "1"], [1.0, 1.75, 2.4, 1.8, 1, "2"], [0.25, 0.95, 1.2, 0.65, 2, "3"], [2.95, 0.95, 1.2, 0.65, 2, "3"], [0.25, 3.7, 1.2, 0.65, 2, "3"], [2.95, 3.7, 1.2, 0.65, 2, "3"], [0.25, 4.55, 3.9, 0.55, 3, "4"]],
    lines: [[1.45, 1.6, 0.35, 0.3, false, false], [2.6, 1.6, 0.35, 0.3, true, false], [1.45, 3.4, 0.35, 0.3, true, false], [2.6, 3.4, 0.35, 0.3, false, false]],
    guide: [["Title as a question", "\u201CHow does a telescope follow a star by itself?\u201D"],
      ["One big picture in the centre", "Your device, molecule, cell or map: about 40% of the poster."],
      ["4\u20136 call-outs with lines to the exact part", "Read clockwise from top-left. Lines never cross. Few words each."],
      ["Takeaway at the bottom", "What the whole thing does, in one sentence."]],
    best: [["Arnav", "telescope automation"], ["Aayush", "telescope tracking"], ["Ishaan", "telescope mount"], ["Sharadha", "γ-cyclodextrin MOF"], ["Ira", "facility location"], ["Pratyush", "Dijkstra, city utilities"], ["Abhiram", "probability"], ["Riya", "prime numbers"], ["Sharanya", "graph theory"], ["Tejas", "ternary tic-tac-toe"], ["Vedant", "emergence"], ["Zohair", "AI memory"], ["Arjun B.", "auto plant watering"]], also: ["Atharv", "Siddharth", "Ankur", "Shiven", "Sarthak", "Arjun G.", "Paarth", "Aaradhya"],
    notes: "Use when one object or system is the story and its parts need explaining. Call-outs replace a long text panel.",
  });

  await layoutSlide({
    id: "lay5", why: "Choose it when you bring something physical. Visitors look at the model first; a small card gives just enough to understand it, and the QR code holds the rest.", title: "Layout 5: a model with a label card",
    parts: [[0.6, 0.25, 3.2, 2.75, 1, "2"], [0.25, 3.3, 1.9, 1.75, 0, "1"], [2.4, 3.3, 0.85, 0.85, 2, "3"], [2.4, 4.35, 1.75, 0.7, 3, "4"]],
    lines: [[1.2, 3.0, 0, 0.3, false, false], [2.8, 3.0, 0, 0.3, false, false]],
    guide: [["A label card beside the model", "Hook as a question + 3 short lines. Big text: readable from 1 metre."],
      ["The model: sturdy, at eye level", "Small flags on the parts people should notice."],
      ["A QR code", "Links to your video, data or full poster for people who want more."],
      ["One thing to touch or try", "\u201CTurn the knob to move the asteroid\u201D, \u201CShine the torch on the prism\u201D"]],
    best: [["Reyansh", "occultations"], ["Aarya", "occultations"], ["Atharv", "properties of light"], ["Siddharth", "prisms and refraction"], ["Ankur", "visualising light"]], also: ["Kalapi", "Mithun", "Arshika", "Chinmayee", "Arnav", "Aayush", "Ishaan", "Sharadha", "Soham", "Deeptangshu", "Ira"],
    notes: "A model needs a label, not a poster. The card does the poster's job in a few lines; the QR code holds the rest.",
  });

  await layoutSlide({
    id: "lay6", why: "Choose it when you compare more than two sites or conditions. Repeating the same small chart makes the pattern jump out; one big crowded chart hides it.", title: "Layout 6: many conditions in one grid",
    parts: [[0.25, 0.2, 3.9, 0.55, 0, "1"], [0.25, 0.95, 1.2, 1.25, 1, "2"], [1.6, 0.95, 1.2, 1.25, 1, "2"], [2.95, 0.95, 1.2, 1.25, 1, "2"], [0.25, 2.35, 1.2, 1.25, 1, "2"], [1.6, 2.35, 1.2, 1.25, 4, "2 \u2605"], [2.95, 2.35, 1.2, 1.25, 1, "2"], [0.25, 3.8, 3.9, 0.45, 2, "3"], [0.25, 4.45, 3.9, 0.55, 3, "4"]],
    guide: [["Title asks which one wins", "\u201CWhich part of the Mutha is most polluted?\u201D"],
      ["The same small chart for every site or condition", "Same size, same scale, same order. Only the data changes."],
      ["One shared key, and highlight the winner", "Colour the best (or worst) one; keep the rest grey."],
      ["Takeaway: what the pattern means", "\u201CPollution doubles below the city.\u201D"]],
    best: [["Sarthak", "river water, 3 months"], ["Arjun G.", "Mula-Mutha profiling"], ["Paarth", "aquatic ecotoxicology"], ["Aaradhya", "Mutha pollution"]], also: ["Kalapi", "Mithun", "Arshika", "Chinmayee"],
    notes: "Use when you compare more than two conditions. Repeating one small chart beats one big complicated chart.",
  });

  await layoutSlide({
    id: "lay7", why: "Choose it when your idea works best as a story, or when you are making an animation. A character makes abstract science feel like an adventure, and the storyboard becomes your video plan.", title: "Layout 7: comic or storyboard",
    parts: [[0.25, 0.2, 3.9, 0.55, 0, "1"],
      [0.25, 0.95, 1.85, 0.95, 1, "2a"], [2.3, 0.95, 1.85, 0.95, 1, "2b"], [0.25, 2.25, 1.85, 0.95, 1, "2c"], [2.3, 2.25, 1.85, 0.95, 1, "2d"], [0.25, 3.55, 1.85, 0.95, 1, "2e"], [2.3, 3.55, 1.85, 0.95, 3, "4"],
      [0.25, 1.93, 1.85, 0.22, 2, "3", 10], [2.3, 1.93, 1.85, 0.22, 2, "3", 10], [0.25, 3.23, 1.85, 0.22, 2, "3", 10], [2.3, 3.23, 1.85, 0.22, 2, "3", 10], [0.25, 4.53, 1.85, 0.22, 2, "3", 10], [2.3, 4.53, 1.85, 0.22, 2, "3", 10]],
    guide: [["A character asks the question", "You, a microbe, a photon or an asteroid: \u201CWhere did my colour go?\u201D"],
      ["4\u20136 panels: setup, problem, try, surprise", "Speech bubbles of 10 words or fewer."],
      ["One caption line under each panel", "For an animation, this line becomes your voice-over."],
      ["The last panel is the takeaway", "It is also the last frame of your video."]],
    best: [["Shiven", "spectroscope comic"]], also: ["Unma", "Kanishk", "Kavya", "Hanika", "Sharanya", "Zohair"],
    notes: "Every animation should start as a storyboard on paper. Six panels = about 30 seconds of video.",
  });

  // ======================= 13c. Which layout for your project =======================
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Which layout for your project?");
  const fit = [["Project (team)", "Main layout", "Also try"],
    ["Plastic-eating microbes (Kalapi, Mithun, Arshika, Chinmayee)", "3 \u00B7 Journey (15 weeks)", "6 \u00B7 Grid of conditions; 5 \u00B7 Model (jars)"],
    ["Dye clean-up (Anay, Aadit)", "2 \u00B7 Before vs after", "3 \u00B7 Journey (how it works)"],
    ["Telescope automation (Arnav, Aayush, Ishaan)", "4 \u00B7 Call-outs (the mount)", "5 \u00B7 Model"],
    ["Occultations (Reyansh, Aarya)", "5 \u00B7 Model + label card", "3 \u00B7 Journey (asteroid passing)"],
    ["Light and spectra (Atharv, Siddharth, Ankur)", "5 \u00B7 Model + label card", "4 \u00B7 Call-outs (prism)"],
    ["Spectroscope comic (Shiven)", "7 \u00B7 Comic", "4 \u00B7 Call-outs"],
    ["River water (Sarthak, Arjun G., Paarth, Aaradhya)", "6 \u00B7 Grid (sites \u00D7 tests)", "4 \u00B7 Call-outs (river map)"],
    ["Glacier debris (Unma, Kanishk)", "2 \u00B7 Before vs after", "7 \u00B7 Storyboard (animation)"],
    ["Mitochondria (Nandini, Aditya)", "2 \u00B7 Before vs after", "1 \u00B7 Classic poster"],
    ["MOF with \u03B3-cyclodextrin (Sharadha)", "4 \u00B7 Call-outs", "5 \u00B7 Model"],
    ["\u03B1-Benzoin oxime (Soham, Deeptangshu)", "3 \u00B7 Journey (synthesis)", "5 \u00B7 Model + live demo"],
    ["Plasmid (Kavya) \u00B7 Biology lab (Hanika)", "3 \u00B7 Journey", "7 \u00B7 Storyboard"],
    ["City planning (Ira, Pratyush)", "4 \u00B7 Call-outs (map with sites)", "5 \u00B7 Model (Ira)"],
    ["Maths (Abhiram, Riya, Sharanya, Tejas, Vedant)", "4 \u00B7 Call-outs: try it, then the reveal", "7 \u00B7 Storyboard (Sharanya)"],
    ["AI memory (Zohair) \u00B7 Plant watering (Arjun B.)", "4 \u00B7 Call-outs (system / device)", "7 \u00B7 Storyboard; 3 \u00B7 Journey"]];
  s.addTable(fit.map((r, ri) => r.map((c, ci) => ({ text: c, options: { bold: ri === 0 || ci === 1, color: ri === 0 ? C.background1 : (ci === 1 ? C.accent2 : C.text1), fill: { color: ri === 0 ? C.text1 : (ri % 2 ? C.background2 : C.background1) } } }))),
    { x: 0.6, y: 1.35, w: 12.1, colW: [5.6, 3.3, 3.2], rowH: 0.31, fontSize: 11, fontFace: THEME.bodyFontFace, valign: "middle", margin: [0, 0.1, 0, 0.1], border: { type: "none" }, objectName: "fit-table" });
  s.addNotes("A starting suggestion, not a rule. Teams on the same project can each take a different layout and make a matching series. Layout 1 is the classic poster.");

  // ======================= 14. Tools =======================
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Free tools to get you started");
  const tools = [["TbBrush", "Canva: our main tool", "Posters, infographics, slides and short animations. Day 1 and Day 2 work happens here."], ["TbLayoutBoard", "posterscientist.com", "Science poster layouts to start from"], ["TbDna2", "Science icons: sciicons.com", "Science icons and illustrations to drop into Canva. Also Bioicons, BioRender (free plan)"],
    ["TbAtom", "Molecules & structures", "MolDraw (moldraw.com)"], ["TbCube", "3D models & renders", "Blender for 3D. Tinkercad for quick shapes"], ["TbPencil", "Sketch first, then maths and graphs", "Paper and a phone photo. Desmos, GeoGebra, p5.js for maths"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.9, 1.5, "tool-card" + i);
    await iconCircle(s, tools[i][0], x + 0.3, y + 0.32, 0.85, ACC[i], "tool" + i);
    txt(s, [{ text: tools[i][1], options: { bold: true, fontSize: 18, breakLine: true } }, { text: tools[i][2], options: { color: C.text2 } }], { x: x + 1.45, y: y + 0.15, w: 4.3, h: 1.2, fontSize: 14, objectName: "tool" + i + "-text" });
  }
  s.addNotes("Abhiram asked for new tools. Sharanya: graph paths can be animated in p5.js or GeoGebra. Ankur: PhET-style sims can be built in p5.js.");

  // ======================= 14b. Canva intro =======================
  const CV = "/tmp/claude-0/s/584542121378/scratchpad/canva/";
  const shot = (sl, p, x, y, w, h, alt, id) => {
    sl.addShape(pres.shapes.RECTANGLE, { x: x - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: C.background1 }, line: { color: "D9D7E3", width: 1 }, shadow: { type: "outer", color: "1E1A3C", opacity: 0.18, blur: 6, offset: 2, angle: 90 }, objectName: id + "-frame" });
    sl.addImage({ path: CV + p, x, y, w, h, altText: alt, objectName: id });
  };
  const num = (sl, n, x, y, fill, id) => {
    sl.addShape(pres.shapes.OVAL, { x, y, w: 0.46, h: 0.46, fill: { color: fill }, line: { color: "FFFFFF", width: 2 }, objectName: id + "-dot" });
    sl.addText(String(n), { x, y, w: 0.46, h: 0.46, fontSize: 15, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: id + "-num" });
  };

  // A. Meet Canva
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Meet Canva: design in your browser");
  shot(s, "home.png", 0.6, 1.4, 12.1, 2.9, "Canva home screen with search bar and design types such as Presentation, Poster and Custom size", "cv-home");
  const cst = [["1", "Sign in free", "canva.com with a free account. Ask your school about Canva for Education."], ["2", "Pick a size", "Poster, Presentation, Infographic, or Custom size for an exact print size"], ["3", "Template or blank", "Search \u201Cscience poster\u201D or \u201Cinfographic\u201D, then make it your own"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    card(s, x, 4.65, 3.85, 1.95, "cv-step" + i);
    num(s, cst[i][0], x + 0.25, 4.85, ACC[i], "cv-step" + i);
    txt(s, cst[i][1], { x: x + 0.9, y: 4.88, w: 2.8, h: 0.45, fontSize: 18, bold: true, fontFace: THEME.headFontFace, objectName: "cv-step-name" + i });
    txt(s, cst[i][2], { x: x + 0.25, y: 5.45, w: 3.4, h: 1.05, fontSize: 14, color: C.text2, objectName: "cv-step-desc" + i });
  }
  s.addNotes("Live: open canva.com, click Poster or Custom size. Students can follow along on their own laptop or phone.");

  // B. Editor tour
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "The Canva editor in one minute");
  const ew = 8.6, eh = 8.6 * 946 / 1920, ex = 0.6, ey = 1.45, k = ew / 1920;
  shot(s, "editor.png", ex, ey, ew, eh, "Canva editor with the side panel on the left, a blank page in the middle and page controls at the bottom", "cv-editor");
  const pts = [[1, 80, 300], [2, 995, 440], [3, 815, 845], [4, 1830, 90], [5, 88, 75]];
  pts.forEach((p, i) => num(s, p[0], ex + p[1] * k - 0.23, ey + p[2] * k - 0.23, ACC[i], "cv-pt" + i));
  const leg = [["Side panel", "Templates, Elements, Text, Uploads"], ["Your page", "Click to edit, drag to move, corners to resize"], ["Pages", "Add a page or slide with +"], ["Present / Share", "Show it, or invite your teammates"], ["File → Download", "PDF for printing, PNG for the app"]];
  for (let i = 0; i < 5; i++) {
    const y = 1.45 + i * 0.98;
    num(s, i + 1, 9.6, y + 0.05, ACC[i], "cv-leg" + i);
    txt(s, [{ text: leg[i][0], options: { bold: true, fontSize: 16, breakLine: true } }, { text: leg[i][1], options: { color: C.text2 } }], { x: 10.2, y, w: 2.55, h: 0.9, fontSize: 13, objectName: "cv-leg-text" + i });
  }
  s.addNotes("Tip: work as a team in one design. Share → invite by email, everyone edits together.");

  // C. Elements
  s = S("Title only", "Day 1: Formats and tools");
  title(s, "Elements: building blocks for science visuals");
  const pan = [["elements.png", 521, 882, "Elements", "Canva Elements panel: Shapes, Graphics, Photos, Charts, Tables, Frames"], ["shapes.png", 556, 893, "Shapes & arrows", "Canva Shapes panel: lines, basic shapes, arrows, flowchart shapes"], ["graphics.png", 495, 899, "Graphics", "Canva Graphics panel with icons and animations"]];
  let cpx = 0.6;
  for (let i = 0; i < 3; i++) {
    const h = 4.2, w = h * pan[i][1] / pan[i][2];
    shot(s, pan[i][0], cpx, 1.45, w, h, pan[i][4], "cv-pan" + i);
    txt(s, pan[i][3], { x: cpx, y: 5.8, w: w, h: 0.35, fontSize: 14, bold: true, align: "center", objectName: "cv-pan-label" + i });
    cpx += w + 0.3;
  }
  const tips = [["TbVectorBezier", "Shapes + arrows", "Diagrams, setups, flowcharts"], ["TbZoomIn", "Search graphics", "\u201Cmicroscope\u201D, \u201Cbacteria\u201D, \u201CDNA\u201D, \u201Ctelescope\u201D"], ["TbChartLine", "Charts & Tables", "Turn your data into a clear graph"], ["TbPhoto", "Uploads", "Add your sketch or lab photos"], ["TbStars", "Crown = Pro (paid)", "Pick items without the crown"]];
  for (let i = 0; i < 5; i++) {
    const y = 1.45 + i * 1.0;
    await iconCircle(s, tips[i][0], 8.95, y + 0.05, 0.6, ACC[i], "cv-tip" + i);
    txt(s, [{ text: tips[i][1], options: { bold: true, fontSize: 15, breakLine: true } }, { text: tips[i][2], options: { color: C.text2 } }], { x: 9.7, y, w: 3.05, h: 0.9, fontSize: 13, objectName: "cv-tip-text" + i });
  }
  s.addNotes("Demo: drag an arrow and a circle, search 'bacteria' in Graphics, upload a sketch photo. About 3 minutes.");

  // ======================= 15. Section: your plans =======================
  pres.addSection({ title: "Day 1: Your plans" });
  s = S("Section dark", "Day 1: Your plans");
  title(s, "Your plans: feedback clinic");
  s.addText("Ten project families, and one idea to try for each", { placeholder: "body" });
  await iconCircle(s, "TbMessageCircle", 10.3, 2.6, 2.0, C.accent2, "clinic");

  // ======================= 16b. Where plans are =======================
  const TOPIC = {"Kalapi": "plastic-eating microbes", "Mithun": "plastic-eating microbes", "Arshika": "plastic-eating microbes", "Chinmayee": "plastic-eating microbes", "Anay": "dye clean-up with light", "Aadit": "dye clean-up with light", "Arnav": "telescope automation", "Aayush": "telescope star tracking", "Ishaan": "telescope mount", "Reyansh": "occultations", "Aarya": "occultations", "Atharv": "properties of light", "Siddharth": "prisms and spectra", "Ankur": "visualising light", "Shiven": "identifying spectra", "Sarthak": "river water, 3 months", "Arjun G.": "Mula-Mutha profiling", "Aaradhya": "Mutha pollution", "Paarth": "aquatic ecotoxicology", "Unma": "debris in glacier ice", "Kanishk": "sunlight on dirty ice", "Ira": "fair facility location", "Pratyush": "fair city utilities", "Sharanya": "graph theory", "Tejas": "ternary tic-tac-toe", "Abhiram": "probability", "Riya": "prime numbers", "Vedant": "emergence models", "Zohair": "memory for AI agents", "Hanika": "biology lab basics", "Kavya": "life of a plasmid", "Aditya": "mitochondria count", "Nandini": "drug-treated mitochondria", "Sharadha": "γ-cyclodextrin MOFs", "Soham": "benzoin oxime", "Deeptangshu": "copper/molybdenum traces", "Arjun B.": "plant watering system"};
  const withTopic = list => list.split(", ").map(n => n + " (" + TOPIC[n] + ")");
  s = S("Title only", "Day 1: Your plans");
  title(s, "Where your plans are right now");
  const stage = [
    ["TbPhoto", "Sketch shared", "Chinmayee, Sharadha, Unma, Nandini", 4],
    ["TbEye", "Clear picture in mind", "Kalapi, Arshika, Mithun, Aayush, Ishaan, Reyansh, Sarthak, Paarth, Arjun G., Aaradhya, Aditya, Arjun B., Ira, Zohair, Kavya, Siddharth, Vedant, Abhiram, Shiven, Aarya", 20],
    ["TbBulb", "Idea taking shape", "Anay, Aadit, Atharv, Pratyush, Tejas, Hanika, Arnav, Deeptangshu, Kanishk, Soham", 10],
    ["TbCompass", "Still exploring", "Riya, Sharanya, Ankur", 3]];
  const sw = [2.5, 4.6, 2.5, 2.08];
  let sx = 0.6;
  for (let i = 0; i < 4; i++) {
    const x = sx, w = sw[i]; sx += w + 0.15;
    card(s, x, 1.35, w, 4.95, "stage-card" + i);
    await iconCircle(s, stage[i][0], x + 0.2, 1.5, 0.6, ACC[i], "stage" + i);
    txt(s, String(stage[i][3]), { x: x + 0.9, y: 1.45, w: 1.0, h: 0.7, fontSize: 32, bold: true, color: ACC[i], fontFace: THEME.headFontFace, valign: "middle", objectName: "stage-n" + i });
    txt(s, stage[i][1], { x: x + 0.2, y: 2.15, w: w - 0.3, h: 0.45, fontSize: 15, bold: true, fontFace: THEME.headFontFace, objectName: "stage-name" + i });
    const people = withTopic(stage[i][2]);
    const cols = i === 1 ? 2 : 1, per = Math.ceil(people.length / cols);
    for (let c = 0; c < cols; c++) {
      const chunk = people.slice(c * per, (c + 1) * per);
      txt(s, chunk.map((t, j) => ({ text: t, options: { breakLine: j < chunk.length - 1 } })), { x: x + 0.2 + c * 2.2, y: 2.65, w: cols === 2 ? 2.15 : w - 0.3, h: 3.55, fontSize: 11, color: C.text2, paraSpaceAfter: 4, valign: "top", objectName: "stage-who" + i + c });
    }
  }
  txt(s, "Every stage is fine today. By the end of tomorrow, everyone should have a sketch.", { x: 0.6, y: 6.38, w: 12.1, h: 0.4, fontSize: 14, italic: true, objectName: "stage-note" });
  s.addNotes("This is my quick reading of the plans on the app, not a grade. 'Clear picture' = the plan says what people should see first.");

  // ======================= 16c. What you asked for =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "What you asked for help with");
  const ask = [
    ["TbUsers", "Reach kids and professors alike", "Kalapi, Atharv, Anay, Mithun, Zohair, Kavya", "Principle 2: build layers"],
    ["TbLayoutBoard", "Organise a poster, choose what to keep", "Aayush, Arshika, Aditya", "Poster anatomy + Day 2 makeover"],
    ["TbHandClick", "Make it interactive or a model", "Ira, Kavya, Aarya", "Formats + Day 2: beyond posters"],
    ["TbMathFunction", "Show the maths without making it dull", "Pratyush", "Spotlight: making maths visible"],
    ["TbBrush", "Drawing skills and tools", "Abhiram, Shiven", "Free tools + Canva"],
    ["TbFlask", "The experiment or analysis itself", "Unma, Kanishk, Aaradhya", "Best taken to your mentors"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.9, 1.62, "ask-card" + i);
    await iconCircle(s, ask[i][0], x + 0.3, y + 0.32, 0.85, ACC[i], "ask" + i);
    txt(s, [{ text: ask[i][1], options: { bold: true, fontSize: 16, breakLine: true } }, { text: withTopic(ask[i][2]).join(", "), options: { color: C.text2, fontSize: 10, breakLine: true } }, { text: "→ " + ask[i][3], options: { fontSize: 12, italic: true, color: C.accent2 } }], { x: x + 1.45, y: y + 0.1, w: 4.3, h: 1.45, fontSize: 13, objectName: "ask" + i + "-text" });
  }
  s.addNotes("From the 'Anything you'd like help with?' box and comments. 18 of 37 asked for something; the arrow says where in the workshop we cover it.");

  // ======================= 16. Clusters =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Your 37 plans fall into 10 families");
  const fam = [["TbRecycle", "Plastic-eating microbes", "Kalapi, Mithun, Arshika, Chinmayee"], ["TbTelescope", "Telescope & occultations", "Arnav, Aayush, Ishaan, Reyansh, Aarya"], ["TbDroplet", "River water", "Sarthak, Arjun G., Paarth, Aaradhya"], ["TbSun", "Light", "Atharv, Siddharth, Ankur, Shiven"], ["TbFlask", "Dye clean-up", "Anay, Aadit"],
    ["TbSnowflake", "Glacier ice & debris", "Unma, Kanishk"], ["TbBuildingCommunity", "Fair city planning", "Ira, Pratyush"], ["TbMathFunction", "Maths & computing", "Abhiram, Riya, Sharanya, Tejas, Vedant, Zohair"], ["TbMicroscope", "Biology lab", "Hanika, Kavya, Aditya, Nandini"], ["TbAtom", "Chemistry & devices", "Sharadha, Deeptangshu, Soham, Arjun B."]];
  for (let i = 0; i < 10; i++) {
    const x = 0.6 + (i % 5) * 2.47, y = 1.5 + Math.floor(i / 5) * 2.65;
    card(s, x, y, 2.27, 2.45, "fam-card" + i);
    await iconCircle(s, fam[i][0], x + 0.25, y + 0.25, 0.7, ACC[i % 6], "fam" + i);
    txt(s, fam[i][1], { x: x + 0.25, y: y + 1.05, w: 1.85, h: 0.6, fontSize: 15, bold: true, objectName: "fam-name" + i });
    txt(s, fam[i][2], { x: x + 0.25, y: y + 1.65, w: 1.85, h: 0.75, fontSize: 12, color: C.text2, objectName: "fam-who" + i });
  }
  s.addNotes("Teams working on the same project (LDPE, telescope, river) should plan their posters as a matching series, not four separate ones.");

  // ======================= 17. Spotlight: Winogradsky =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Spotlight: plastic-eating microbes");
  // column
  const cx = 1.3, cy = 1.55;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: cx, y: cy, w: 1.6, h: 4.9, rectRadius: 0.25, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 2 }, objectName: "col-glass" });
  const bands = ["CFE8F7", "A6D785", "7CB342", "C2185B", "8E5A9B", "3E3A2E"];
  bands.forEach((b, i) => s.addShape(pres.shapes.RECTANGLE, { x: cx + 0.12, y: cy + 0.35 + i * 0.73, w: 1.36, h: 0.73, fill: { color: b }, line: { type: "none" }, objectName: "col-band" + i }));
  s.addShape(pres.shapes.RECTANGLE, { x: cx + 0.65, y: cy + 1.6, w: 0.3, h: 2.6, fill: { color: C.background1, transparency: 25 }, line: { color: HEX.dk2, width: 0.75 }, objectName: "col-strip" });
  // zoom
  s.addShape(pres.shapes.LINE, { x: cx + 0.95, y: cy + 2.6, w: 1.6, h: -0.9, line: { color: HEX.dk2, width: 1.25, dashType: "dash" }, objectName: "zoom-line" });
  s.addShape(pres.shapes.OVAL, { x: 3.4, y: 1.5, w: 1.9, h: 1.9, fill: { color: C.background2 }, line: { color: HEX.dk2, width: 2 }, objectName: "zoom-circle" });
  s.addShape(pres.shapes.RECTANGLE, { x: 3.55, y: 2.3, w: 1.6, h: 0.3, fill: { color: "E8E6EF" }, line: { type: "none" }, objectName: "zoom-plastic" });
  [[3.8, 2.05], [4.2, 2.1], [4.6, 2.0], [4.0, 2.65], [4.45, 2.68]].forEach((p, i) => s.addShape(pres.shapes.OVAL, { x: p[0], y: p[1], w: 0.24, h: 0.17, fill: { color: C.accent5 }, line: { type: "none" }, objectName: "microbe" + i }));
  txt(s, "zoom: microbes on the plastic strip", { x: 3.35, y: 3.5, w: 2.4, h: 0.6, fontSize: 12, align: "center", color: C.text2, objectName: "zoom-label" });
  txt(s, "Main picture: the real jar, with a zoom bubble to the microscopic scale", { x: 3.35, y: 4.3, w: 2.4, h: 1.4, fontSize: 14, italic: true, objectName: "main-pic-note" });
  const wino = [["Hook", "\u201CCan mud in a bottle eat our plastic bags?\u201D as the title"], ["Small multiples", "One mini jar per variable (light, pH, sulfur, C:S ratio), same drawing, one thing changed"], ["Journey strip", "Week 1 → week 15 photos in a row: Mithun's animation as a poster strip"], ["Depth", "Weight loss and surface pitting graphs, triplicates shown as dots"], ["Team", "Four of you on one project: design one shared look, each person owns a panel"]];
  for (let i = 0; i < wino.length; i++) {
    const y = 1.5 + i * 1.03;
    s.addShape(pres.shapes.OVAL, { x: 6.2, y: y + 0.1, w: 0.42, h: 0.42, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "wino-dot" + i });
    txt(s, [{ text: wino[i][0] + ": ", options: { bold: true } }, { text: wino[i][1] }], { x: 6.85, y, w: 5.9, h: 0.95, fontSize: 15, objectName: "wino" + i });
  }
  s.addNotes("Kalapi, Mithun, Arshika, Chinmayee. Ask: which single colour band is most surprising to a visitor? Make it the hero.");

  // ======================= 18. Spotlight: telescope =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Spotlight: telescope & occultations");
  const tel = [["TbStars", "Why?", "Earth spins, so stars drift across the eyepiece. Show star trails from a fixed camera."], ["TbClock", "How?", "Your stepper-motor mount turns at exactly the same rate the other way. Labelled exploded diagram: motor, gears, RA/Dec axes, microcontroller."], ["TbZoomIn", "What for?", "When an asteroid passes a star, the star blinks out. The length of the dip from different places reveals the asteroid's shape."]];
  for (let i = 0; i < 3; i++) {
    const y = 1.5 + i * 1.75;
    card(s, 0.6, y, 6.2, 1.55, "tel-card" + i);
    await iconCircle(s, tel[i][0], 0.85, y + 0.33, 0.85, ACC[i], "tel" + i);
    txt(s, [{ text: tel[i][1], options: { bold: true, fontSize: 18, breakLine: true } }, { text: tel[i][2], options: { color: C.text2 } }], { x: 1.95, y: y + 0.15, w: 4.65, h: 1.3, fontSize: 14, objectName: "tel" + i + "-text" });
  }
  const tpts = [], bri = [];
  for (let t = 0; t <= 30; t++) { tpts.push(String(t)); bri.push(t >= 12 && t <= 17 ? 0.25 : 1.0); }
  s.addChart(pres.charts.LINE, [{ name: "Star brightness", labels: tpts, values: bri }], {
    x: 7.2, y: 1.5, w: 5.6, h: 3.9, chartColors: [HEX.accent4], lineSize: 3, lineDataSymbol: "none",
    showTitle: true, title: "Sketch: what an occultation looks like", titleFontSize: 14, titleColor: HEX.dk1, titleFontFace: "+mn-lt",
    showValue: false, showLegend: false, valAxisMinVal: 0, valAxisMaxVal: 1.2, valAxisHidden: true, catAxisHidden: true,
    valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showCatAxisTitle: true, catAxisTitle: "time →", catAxisTitleColor: HEX.dk2, catAxisTitleFontSize: 12, catAxisTitleFontFace: "+mn-lt",
    showValAxisTitle: true, valAxisTitle: "star brightness", valAxisTitleColor: HEX.dk2, valAxisTitleFontSize: 12, valAxisTitleFontFace: "+mn-lt",
    objectName: "occultation-chart",
  });
  txt(s, "Illustrative shape, not real data. Replace with your own observation.", { x: 7.2, y: 5.45, w: 5.6, h: 0.4, fontSize: 12, italic: true, color: C.text2, objectName: "chart-note" });
  txt(s, "Reyansh's moving model (an asteroid passing in front of a star) + this graph next to it = instant understanding.", { x: 7.2, y: 5.95, w: 5.6, h: 0.7, fontSize: 15, bold: true, objectName: "tel-tip" });
  s.addNotes("Answers Aayush's question: viewers see the mount first (hero photo), then Why/How/What for panels left to right.");

  // ======================= 19. Spotlight: river =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Spotlight: what's in the Mutha?");
  // river + lens
  s.addShape(pres.shapes.WAVE, { x: 0.6, y: 3.6, w: 6.0, h: 1.6, fill: { color: "9DD3E8" }, line: { type: "none" }, objectName: "river" });
  s.addShape(pres.shapes.OVAL, { x: 2.0, y: 1.6, w: 3.0, h: 3.0, fill: { color: C.background1 }, line: { color: HEX.dk1, width: 5 }, objectName: "lens" });
  s.addShape(pres.shapes.LINE, { x: 4.6, y: 4.2, w: 1.2, h: 1.2, line: { color: HEX.dk1, width: 12 }, objectName: "lens-handle" });
  [[2.6, 2.4, C.accent5], [3.3, 2.1, C.accent5], [3.9, 2.8, C.accent5], [2.9, 3.3, C.accent1], [3.7, 3.6, C.accent3], [4.2, 2.3, C.accent6]].forEach((p, i) =>
    s.addShape(pres.shapes.OVAL, { x: p[0], y: p[1], w: i < 3 ? 0.35 : 0.22, h: i < 3 ? 0.35 : 0.22, fill: { color: p[2] }, line: { type: "none" }, objectName: "particle" + i }));
  txt(s, "green: plankton · bright: microplastics", { x: 0.6, y: 5.5, w: 6.0, h: 0.4, fontSize: 12, align: "center", color: C.text2, objectName: "lens-legend" });
  const riv = [["One shared hero", "Sarthak (3 months of river tests) and Paarth (how pollution harms river life) both proposed the lens over the river. Use it once, big, for the whole series."], ["Inside the lens", "Living things vs plastic, colour-coded and labelled. The surprise is how much plastic there is."], ["Around the lens", "Arjun G.'s jar idea (Mula-Mutha water profiling) as gauges: DO, turbidity, pH, conductivity, each with a 'healthy' mark"], ["Over time", "Dec → Jan → Feb as three small lenses: your data becomes the story"]];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.3;
    s.addShape(pres.shapes.OVAL, { x: 7.0, y: y + 0.08, w: 0.42, h: 0.42, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "riv-dot" + i });
    txt(s, [{ text: riv[i][0], options: { bold: true, fontSize: 17, breakLine: true } }, { text: riv[i][1], options: { color: C.text2 } }], { x: 7.65, y, w: 5.1, h: 1.2, fontSize: 14, objectName: "riv" + i });
  }
  s.addNotes("Paarth: your summary is one 70-word question. Turn it into a 10-word hook for the poster title.");

  // ======================= 20. Spotlight: maths =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Spotlight: making maths visible");
  txt(s, "Show the rule, then let people find the surprise.", { x: 0.6, y: 1.4, w: 12, h: 0.5, fontSize: 18, color: C.text2, objectName: "lede" });
  const mth = [["TbPuzzle", "Tejas", "Let them lose to your program first, then reveal the ternary board code"], ["TbChartInfographic", "Abhiram", "Draw balls from a real bag; a tree diagram fills in as you go"], ["TbRoute", "Sharanya", "Animate the path lighting up, vertex by vertex"],
    ["TbSparkles", "Vedant", "Three simple rules on a card, then a screen of agents flocking"], ["TbMathFunction", "Riya", "A prime spiral people can zoom into and colour"], ["TbBuildingCommunity", "Ira & Pratyush", "Move a house on a map; the best hospital spot jumps"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 2.1 + Math.floor(i / 3) * 2.3;
    card(s, x, y, 3.85, 2.05, "mth-card" + i);
    await iconCircle(s, mth[i][0], x + 0.3, y + 0.3, 0.75, ACC[i], "mth" + i);
    txt(s, mth[i][1], { x: x + 1.25, y: y + 0.45, w: 2.4, h: 0.45, fontSize: 18, bold: true, objectName: "mth-who" + i });
    txt(s, mth[i][2], { x: x + 0.3, y: y + 1.15, w: 3.3, h: 0.85, fontSize: 14, objectName: "mth-idea" + i });
  }
  s.addNotes("Zohair's AI memory fits here too: brain analogy first, then the AI version.");

  // ======================= 21. Spotlight: invisible → visible =======================
  s = S("Title only", "Day 1: Your plans");
  title(s, "Spotlight: make the invisible visible");
  const inv = [["TbFlask", "Dye clean-up", "Anay, Aadit", "Two real jars on the table, coloured and cleared, with a zoom on a TiO\u2082 particle catching light"], ["TbSnowflake", "Glacier debris", "Unma, Kanishk", "Time-lapse of clean vs dirty ice under one lamp, then your graph of melt vs debris"], ["TbMicroscope", "Mitochondria", "Aditya", "Two big drawings side by side: a healthy network and a broken one. Three words each"],
    ["TbDna2", "Plasmid journey", "Kavya, Hanika", "A comic strip: plasmid's life in 5 panels, from bacterium to tube"], ["TbAtom", "MOF & trace metals", "Sharadha, Deeptangshu", "A ball-and-stick model people can hold, next to the colour change"], ["TbPlant", "Plant watering", "Arjun B.", "A dry plant and a happy plant, with the sensor in between"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.9, 1.55, "inv-card" + i);
    await iconCircle(s, inv[i][0], x + 0.3, y + 0.35, 0.8, ACC[i], "inv" + i);
    txt(s, [{ text: inv[i][1], options: { bold: true, fontSize: 16 } }, { text: "  " + inv[i][2], options: { fontSize: 12, color: C.text2, breakLine: true } }, { text: inv[i][3] }], { x: x + 1.35, y: y + 0.18, w: 4.35, h: 1.25, fontSize: 14, objectName: "inv" + i + "-text" });
  }
  s.addNotes("Light family (Atharv, Siddharth, Ankur): your laser + talcum powder demo IS the illustration. Build a poster around a live beam.");

  // ======================= 5c. One slide per sketch =======================
  const SKD = "/tmp/claude-0/s/584542121378/scratchpad/sketches/";
  const each = [
    [SKD + "31-Chinmayee_Alhat.jpeg", 957, 1400, "Chinmayee Alhat", "The Last Carbon: microbes that eat plastic",
      ["The jar is the main picture, labelled layer by layer", "Zoom bubbles: microscope view, pH, carbon-to-sulfur", "Week 1 → final day strip shows change", "Before/after scale makes the result visible"],
      ["Add a question under the title: \u201CCan microbes eat our plastic bags?\u201D", "Fewer leaves and stars so the jar stands out even more"]],
    [SKD + "5-Sharadha_T.jpeg", 1280, 908, "Sharadha T", "Metal-organic frameworks with gamma cyclodextrins",
      ["Clear labelled MOF unit with the guest molecule inside", "Two synthesis methods drawn side by side"],
      ["Make the MOF the hero: many repeating units, like a building", "Add your hook: a football field in a ketchup sachet", "Colour-code metals vs linkers, with a small legend"]],
    [SKD + "16-Unma_Kaushik.jpeg", 921, 370, "Unma Kaushik", "Debris inside glacier ice",
      ["Simple setup anyone can read in seconds", "Labels point straight at the parts"],
      ["Draw the same block before and after melting", "Put a clean-ice block next to it for comparison", "Place your melt-vs-debris graph beside the drawing"]],
    [SKD + "37-Nandini_Gapchup_crop.jpeg", 780, 710, "Nandini Gapchup", "Normal vs drug-treated mitochondria",
      ["Side-by-side comparison is the main picture", "Labels point to what you measure: number, intensity, boundary", "Space for the numbers right below"],
      ["Make the two halves look different: bright, long mitochondria vs broken, dim ones", "Title as a question: \u201CWhat does Antimycin A do to a cell's power stations?\u201D", "Use your real microscope images, with the numbers on them"]]];
  for (let i = 0; i < each.length; i++) {
    const [p, pw0, ph0, who, what, good, tryit] = each[i];
    s = S("Title only", "Day 1: Your plans");
    title(s, who + "'s sketch");
    const bx = 0.6, by = 1.45, bw = 6.2, bh = 5.15;
    let w = bw, h = bw * ph0 / pw0; if (h > bh) { h = bh; w = bh * pw0 / ph0; }
    const y = by + (bh - h) / 2;
    s.addShape(pres.shapes.RECTANGLE, { x: bx - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: C.background1 }, line: { color: "D9D7E3", width: 1 }, shadow: { type: "outer", color: "1E1A3C", opacity: 0.18, blur: 6, offset: 2, angle: 90 }, objectName: "one-frame" });
    s.addImage({ path: p, x: bx, y, w, h, altText: "Sketch by " + who + ": " + what, objectName: "one-img" });
    const rx = Math.max(bx + w + 0.5, 6.4), rw = 12.73 - rx;
    txt(s, what, { x: rx, y: 1.45, w: rw, h: 0.75, fontSize: 16, italic: true, color: C.text2, objectName: "one-what" });
    card(s, rx, 2.3, rw, 2.0, "one-good-card");
    txt(s, [{ text: "What works", options: { bold: true, fontSize: 16, color: C.accent2, breakLine: true } }].concat(good.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < good.length - 1 } }))), { x: rx + 0.25, y: 2.45, w: rw - 0.45, h: 1.75, fontSize: 14, paraSpaceAfter: 4, objectName: "one-good" });
    card(s, rx, 4.5, rw, 2.1, "one-try-card");
    txt(s, [{ text: "One idea to try", options: { bold: true, fontSize: 16, color: C.accent1, breakLine: true } }].concat(tryit.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < tryit.length - 1 } }))), { x: rx + 0.25, y: 4.65, w: rw - 0.45, h: 1.85, fontSize: 14, paraSpaceAfter: 4, objectName: "one-try" });
    s.addNotes("Ask " + who.split(" ")[0] + " to explain the sketch in one sentence first, then share the feedback. Invite one classmate to add an idea in chat.");
  }

  // ======================= 22. Sketch sprint =======================
  pres.addSection({ title: "Day 1: Wrap-up" });
  s = S("Title only", "Day 1: Wrap-up");
  title(s, "Sketch sprint: 10 minutes, 3 boxes");
  const box = [["1", "What they see first", "Your main picture"], ["2", "How it works", "Setup or steps, as arrows"], ["3", "Why it matters", "The takeaway, in under 10 words"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.15;
    s.addShape(pres.shapes.RECTANGLE, { x, y: 1.5, w: 3.85, h: 3.4, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 2, dashType: "dash" }, objectName: "sprint-box" + i });
    s.addShape(pres.shapes.OVAL, { x: x + 0.25, y: 1.7, w: 0.6, h: 0.6, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "sprint-dot" + i });
    s.addText(box[i][0], { x: x + 0.25, y: 1.7, w: 0.6, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "sprint-num" + i });
    txt(s, box[i][1], { x: x + 0.3, y: 3.6, w: 3.3, h: 0.5, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: "sprint-name" + i });
    txt(s, box[i][2], { x: x + 0.3, y: 4.15, w: 3.3, h: 0.5, fontSize: 15, color: C.text2, objectName: "sprint-sub" + i });
  }
  await iconCircle(s, "TbPencil", 0.6, 5.3, 0.8, C.accent3, "sprint-pencil");
  txt(s, "Pencil and paper. Stick figures are fine. Hold your sketch up to the camera at the end, and we'll look at three together.", { x: 1.65, y: 5.35, w: 11.1, h: 0.9, fontSize: 18, objectName: "sprint-rules" });
  s.addNotes("Timer 10 min. Camera on for show-and-tell. Pick one from three different families.");

  // ======================= 23. Before tomorrow =======================
  s = S("Section dark", "Day 1: Wrap-up");
  title(s, "Before tomorrow, 4:30 pm");
  s.addText([
    { text: "Finish your 3-box sketch and bring it tomorrow", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Post your 10-word hook as a comment on your plan in the app", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Give one classmate feedback: clear / confusing / one idea", options: { bullet: { type: "number" } } },
  ], { placeholder: "body", fontSize: 18, paraSpaceAfter: 8 });
  txt(s, "lgip-illustration-2026.rafeequemavoor.workers.dev", { x: 0.8, y: 6.3, w: 8, h: 0.4, fontSize: 16, color: C.accent3, objectName: "link" });
  await iconCircle(s, "TbMessageCircle", 10.3, 2.6, 2.0, C.accent1, "qa");
  txt(s, "Questions?", { x: 9.8, y: 4.8, w: 3, h: 0.6, fontSize: 24, bold: true, align: "center", color: C.background1, fontFace: THEME.headFontFace, objectName: "qa-label" });
  s.addNotes("Tomorrow: makeover demo, breakout rooms by family, gallery walk with peer feedback, roadmap to 28 Feb.");

  }
  {
  // ======================= 1. Title =======================
  pres.addSection({ title: "Day 2: Welcome" });
  let s = S("Title dark", "Day 2: Welcome");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 0.8, y: 0.6, w: 3.3, h: 0.9, rectRadius: 0.15, fill: { color: C.background1 }, line: { type: "none" }, objectName: "logo-pill" });
  s.addImage({ path: "/home/user/lodhagenius/logos/lodha-genius.png", x: 1.0, y: 0.74, w: 1.597, h: 0.62, altText: "Lodha Genius logo", objectName: "logo-lodha" });
  s.addImage({ path: "/home/user/lodhagenius/logos/iiser-pune.png", x: 2.95, y: 0.74, w: 0.745, h: 0.62, altText: "IISER Pune logo", objectName: "logo-iiser" });
  title(s, "Illustrating your Science");
  s.addText([
    { text: "From idea to plan: build your illustration", options: { breakLine: true } },
    { text: "Day 2 · Sun 20 Dec 2026 · 4:30–6:30 pm", options: { fontSize: 16, color: C.accent3 } },
  ], { placeholder: "body" });
  txt(s, "Rafeeque Mavoor · Lodha Genius Advanced Science Circle with IISER Pune", { x: 0.8, y: 6.55, w: 8, h: 0.4, fontSize: 14, color: C.background1, objectName: "byline" });
  const cons = [["TbPencil", 10.1, 1.0, 1.2], ["TbLayoutBoard", 11.5, 1.9, 1.0], ["TbCube", 9.6, 2.5, 0.9], ["TbUsers", 10.8, 3.3, 1.3], ["TbMovie", 9.5, 4.3, 1.0], ["TbHandClick", 11.6, 4.8, 0.9], ["TbSparkles", 10.5, 5.2, 0.8]];
  for (let i = 0; i < cons.length; i++) await iconCircle(s, cons[i][0], cons[i][1], cons[i][2], cons[i][3], ACC[i % 6], "deco" + i);
  s.addNotes("Amogh may introduce again briefly. Yesterday was principles; today is hands-on: every team leaves with a plan.");

  // ======================= 2. Today's plan =======================
  s = S("Title only Day 2", "Day 2: Welcome");
  title(s, "Today's plan");
  const agenda = [
    ["4:30", "Recap + your hooks", "TbMessageCircle"], ["4:40", "Examples, makeover, molecules", "TbBrush"], ["5:05", "Team rooms: plan it", "TbUsers"], ["5:30", "2-minute break", "TbCoffee"],
    ["5:33", "Gallery walk", "TbEye"], ["6:05", "Beyond posters", "TbCube"], ["6:20", "Road to 28 Feb", "TbRoute"], ["6:28", "Thank you", "TbSparkles"],
  ];
  for (let i = 0; i < agenda.length; i++) {
    const col = i % 4, row = Math.floor(i / 4);
    const x = 0.6 + col * 3.1, y = 1.55 + row * 2.6, isBreak = agenda[i][1].includes("break");
    card(s, x, y, 2.85, 2.25, "agenda-card" + i, isBreak ? C.accent3 : C.background2);
    await iconCircle(s, agenda[i][2], x + 0.3, y + 0.3, 0.75, isBreak ? C.text1 : ACC[i % 6], "agenda" + i);
    txt(s, agenda[i][0] + " pm", { x: x + 0.3, y: y + 1.2, w: 2.3, h: 0.4, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: "agenda-time" + i });
    txt(s, agenda[i][1], { x: x + 0.3, y: y + 1.65, w: 2.4, h: 0.5, fontSize: 16, color: C.text2, objectName: "agenda-label" + i });
  }
  s.addNotes("Most of today is your own work in teams.");

  // ======================= 3. Recap =======================
  s = S("Title only Day 2", "Day 2: Welcome");
  title(s, "Yesterday in one slide");
  const pr = [["TbEye", "One main picture", "Decide what people see first"], ["TbUsers", "Build layers", "Hook · Explain · Depth"], ["TbBulb", "Use an analogy", "\u201CMy project is like…\u201D"], ["TbRoute", "Tell a story", "Why? How? What for?"], ["TbArrowRight", "Show change", "Before and after, side by side"]];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.47;
    card(s, x, 1.6, 2.27, 3.6, "pr-card" + i);
    await iconCircle(s, pr[i][0], x + 0.3, 1.9, 0.9, ACC[i], "pr" + i);
    txt(s, String(i + 1), { x: x + 1.45, y: 2.0, w: 0.6, h: 0.7, fontSize: 32, bold: true, color: C.text2, fontFace: THEME.headFontFace, objectName: "pr-num" + i });
    txt(s, pr[i][1], { x: x + 0.3, y: 3.1, w: 1.8, h: 0.8, fontSize: 18, bold: true, fontFace: THEME.headFontFace, objectName: "pr-name" + i });
    txt(s, pr[i][2], { x: x + 0.3, y: 4.0, w: 1.8, h: 0.9, fontSize: 14, color: C.text2, objectName: "pr-desc" + i });
  }
  await iconCircle(s, "TbMessageCircle", 0.6, 5.65, 0.8, C.accent3, "hooks");
  txt(s, [{ text: "Three volunteers: ", options: { bold: true } }, { text: "hold up your 3-box sketch and read your 10-word hook. Would a 10-year-old get it?" }], { x: 1.65, y: 5.75, w: 11.1, h: 0.7, fontSize: 18, objectName: "hooks-text" });
  s.addNotes("Pick volunteers from different families. One quick question each: what's your main picture?");

  // ======================= 4. Section: makeover =======================
  pres.addSection({ title: "Day 2: Live makeover" });
  s = S("Section dark", "Day 2: Live makeover");
  title(s, "Live makeover");
  s.addText("Three everyday examples, then one real plan turned into a poster plan", { placeholder: "body" });
  await iconCircle(s, "TbBrush", 10.3, 2.6, 2.0, C.accent4, "makeover");

  // ======================= 5b. Imaginary example project =======================
  const CH = "/tmp/claude-0/s/584542121378/scratchpad/chem/";
  s = S("Title only Day 2", "Day 2: Live makeover");
  title(s, "Example 1: the cold water bottle");
  txt(s, "IMAGINARY PROJECT \u00B7 MADE-UP NUMBERS", { x: 0.6, y: 1.25, w: 6, h: 0.35, fontSize: 12, bold: true, color: C.accent1, objectName: "ex-tag" });
  // poster frame
  const px0 = 0.6, py0 = 1.7, pw = 7.4, ph = 5.1;
  s.addShape(pres.shapes.RECTANGLE, { x: px0, y: py0, w: pw, h: ph, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: "ex-frame" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px0 + 0.25, y: py0 + 0.2, w: pw - 0.5, h: 0.6, rectRadius: 0.06, fill: { color: C.text1 }, line: { type: "none" }, objectName: "ex-title-bg" });
  s.addText("Which bottle keeps your water cold till lunch?", { x: px0 + 0.25, y: py0 + 0.2, w: pw - 0.5, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, fontFace: THEME.headFontFace, objectName: "ex-title" });
  // main picture: three bottles with temperatures
  const bottles = [["Steel", "B0BEC5", "14 \u00B0C", "2E7D9A"], ["Plastic", "BFE3F2", "26 \u00B0C", C.accent1], ["Plastic in a wet cloth", "C8B79A", "19 \u00B0C", C.accent3]];
  for (let i = 0; i < 3; i++) {
    const bx = px0 + 1.0 + i * 2.15, by = py0 + 1.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx + 0.22, y: by, w: 0.36, h: 0.22, rectRadius: 0.04, fill: { color: HEX.dk2 }, line: { type: "none" }, objectName: "cap" + i });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx, y: by + 0.2, w: 0.8, h: 1.6, rectRadius: 0.16, fill: { color: bottles[i][1] }, line: { color: HEX.dk2, width: 1 }, objectName: "bottle" + i });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: bx + 0.95, y: by + 0.55, w: 0.95, h: 0.45, rectRadius: 0.2, fill: { color: bottles[i][3] }, line: { type: "none" }, objectName: "temp-bg" + i });
    s.addText(bottles[i][2], { x: bx + 0.95, y: by + 0.55, w: 0.95, h: 0.45, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "temp" + i });
    txt(s, bottles[i][0], { x: bx - 0.3, y: by + 1.88, w: 1.6, h: 0.5, fontSize: 11, align: "center", color: C.text2, objectName: "bottle-label" + i });
  }
  txt(s, "at 1 pm, all filled with 8 \u00B0C water at 8 am", { x: px0 + 0.25, y: py0 + 3.4, w: pw - 0.5, h: 0.3, fontSize: 11, italic: true, align: "center", color: C.text2, objectName: "ex-caption" });
  const exp = [["Why?", "Warm water at lunch, so we drink less"], ["How?", "3 bottles, same cold water, checked every 2 hours"], ["Found", "Steel stayed coldest, 12 \u00B0C cooler than plastic"]];
  for (let i = 0; i < 3; i++) {
    const x = px0 + 0.25 + i * 2.33;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: py0 + 3.8, w: 2.2, h: 1.1, rectRadius: 0.06, fill: { color: ACC[i + 1] }, line: { type: "none" }, objectName: "ex-panel" + i });
    s.addText([{ text: exp[i][0], options: { bold: true, breakLine: true, fontSize: 14 } }, { text: exp[i][1], options: { fontSize: 11 } }], { x: x + 0.1, y: py0 + 3.85, w: 2.0, h: 1.0, color: i === 1 ? C.text1 : C.background1, valign: "middle", margin: 0, isTextBox: true, objectName: "ex-panel-text" + i });
  }
  // callouts on the right
  const co = [["1", "Hook", "A question anyone has asked themselves"], ["2", "Main picture", "The three bottles, seen in one glance"], ["3", "Show the change", "Numbers on the picture, not in a table"], ["4", "Why \u00B7 How \u00B7 Found", "Three short panels, one line each"]];
  for (let i = 0; i < 4; i++) {
    const y = 1.7 + i * 1.3;
    card(s, 8.3, y, 4.4, 1.15, "co-card" + i);
    s.addShape(pres.shapes.OVAL, { x: 8.5, y: y + 0.3, w: 0.55, h: 0.55, fill: { color: ACC[i] }, line: { type: "none" }, objectName: "co-dot" + i });
    s.addText(co[i][0], { x: 8.5, y: y + 0.3, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "co-n" + i });
    txt(s, [{ text: co[i][1], options: { bold: true, breakLine: true, fontSize: 16 } }, { text: co[i][2], options: { color: C.text2, fontSize: 13 } }], { x: 9.25, y: y + 0.15, w: 3.3, h: 0.9, valign: "middle", objectName: "co" + i });
  }
  s.addNotes("An imaginary project everyone can relate to, with made-up numbers. Walk through it before teams plan their own: 1) hook as a question, 2) one main picture, 3) put the result on the picture, 4) Why / How / Found. Then ask: what is the 'three bottles' of your project? About 3 minutes.");

  // ======================= 5b2/5b3. Two more example projects =======================
  async function exampleSlide(o) {
    s = S("Title only Day 2", "Day 2: Live makeover");
    title(s, o.title);
    txt(s, "IMAGINARY PROJECT \u00B7 MADE-UP NUMBERS", { x: 0.6, y: 1.25, w: 6, h: 0.35, fontSize: 12, bold: true, color: C.accent1, objectName: o.id + "-tag" });
    const px0 = 0.6, py0 = 1.7, pw = 7.4, ph = 5.1;
    s.addShape(pres.shapes.RECTANGLE, { x: px0, y: py0, w: pw, h: ph, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: o.id + "-frame" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: px0 + 0.25, y: py0 + 0.2, w: pw - 0.5, h: 0.6, rectRadius: 0.06, fill: { color: C.text1 }, line: { type: "none" }, objectName: o.id + "-title-bg" });
    s.addText(o.hook, { x: px0 + 0.25, y: py0 + 0.2, w: pw - 0.5, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, fontFace: THEME.headFontFace, objectName: o.id + "-hook" });
    await o.draw(px0, py0);
    txt(s, o.caption, { x: px0 + 0.25, y: py0 + 3.4, w: pw - 0.5, h: 0.3, fontSize: 11, italic: true, align: "center", color: C.text2, objectName: o.id + "-caption" });
    for (let i = 0; i < 3; i++) {
      const x = px0 + 0.25 + i * 2.33;
      s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: py0 + 3.8, w: 2.2, h: 1.1, rectRadius: 0.06, fill: { color: ACC[i + 1] }, line: { type: "none" }, objectName: o.id + "-panel" + i });
      s.addText([{ text: o.panels[i][0], options: { bold: true, breakLine: true, fontSize: 14 } }, { text: o.panels[i][1], options: { fontSize: 11 } }], { x: x + 0.1, y: py0 + 3.85, w: 2.0, h: 1.0, color: i === 1 ? C.text1 : C.background1, valign: "middle", margin: 0, isTextBox: true, objectName: o.id + "-ptext" + i });
    }
    for (let i = 0; i < 4; i++) {
      const y = 1.7 + i * 1.3;
      card(s, 8.3, y, 4.4, 1.15, o.id + "-co" + i);
      s.addShape(pres.shapes.OVAL, { x: 8.5, y: y + 0.3, w: 0.55, h: 0.55, fill: { color: ACC[i] }, line: { type: "none" }, objectName: o.id + "-codot" + i });
      s.addText(String(i + 1), { x: 8.5, y: y + 0.3, w: 0.55, h: 0.55, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: o.id + "-con" + i });
      txt(s, [{ text: o.callouts[i][0], options: { bold: true, breakLine: true, fontSize: 16 } }, { text: o.callouts[i][1], options: { color: C.text2, fontSize: 13 } }], { x: 9.25, y: y + 0.15, w: 3.3, h: 0.9, valign: "middle", objectName: o.id + "-cotext" + i });
    }
    s.addNotes(o.notes);
  }

  // Example 2: banana + apple
  await exampleSlide({
    id: "ban", title: "Example 2: the banana and the apple",
    hook: "Does an apple make your banana go brown faster?",
    caption: "two paper bags on the kitchen shelf, photographed every morning",
    panels: [["Why?", "Fruit at home goes bad before we eat it"], ["How?", "2 bags, same bananas, one with an apple, 6 days"], ["Found", "With the apple: brown in 3 days, not 6"]],
    callouts: [["Everyday mystery", "Everyone has seen a banana go brown"], ["Side by side", "Same days, two rows: the difference jumps out"], ["Time as a strip", "Day 1 \u00B7 Day 3 \u00B7 Day 6, not a long table"], ["One line of science", "Apples give off ethylene, a ripening gas"]],
    notes: "Imaginary project with made-up numbers. The science is real: ripe apples release ethylene, a plant hormone that speeds up ripening. Point out that the 'why it happens' is one line, placed after the picture has made people curious. About 2–3 minutes.",
    draw: async (px0, py0) => {
      const rows = [["Banana alone", ["F4D03F", "F4D03F", "8D6E3F"], false], ["Banana + apple", ["F4D03F", "8D6E3F", "5D4037"], true]];
      const days = ["Day 1", "Day 3", "Day 6"];
      for (let d = 0; d < 3; d++) txt(s, days[d], { x: px0 + 2.55 + d * 1.6, y: py0 + 0.95, w: 1.3, h: 0.3, fontSize: 12, bold: true, align: "center", color: C.text2, objectName: "ban-day" + d });
      for (let r = 0; r < 2; r++) {
        const y = py0 + 1.35 + r * 1.0;
        txt(s, rows[r][0], { x: px0 + 0.35, y: y + 0.2, w: 1.5, h: 0.5, fontSize: 13, bold: true, objectName: "ban-row" + r });
        if (rows[r][2]) s.addShape(pres.shapes.OVAL, { x: px0 + 1.85, y: y + 0.18, w: 0.5, h: 0.5, fill: { color: "D32F2F" }, line: { type: "none" }, objectName: "apple" });
        for (let d = 0; d < 3; d++) s.addShape(pres.shapes.MOON, { x: px0 + 3.0 + d * 1.6, y: y - 0.05, w: 0.4, h: 0.95, rotate: 90, fill: { color: rows[r][1][d] }, line: { color: "6D5A2A", width: 0.75 }, objectName: "banana" + r + d });
      }
    },
  });

  // Example 3: route to school
  await exampleSlide({
    id: "rt", title: "Example 3: the way to school",
    hook: "Is the shortcut to school really shorter?",
    caption: "each route timed with a phone stopwatch, 5 mornings each",
    panels: [["Why?", "Late for assembly twice a week"], ["How?", "3 routes, 5 mornings each, average time"], ["Found", "Shortcut saves 6 minutes: 30 minutes a week"]],
    callouts: [["Map as the picture", "Home, school and the three routes"], ["One colour for the winner", "Grey out the others"], ["Numbers on the map", "Minutes sit on each route"], ["So what?", "6 minutes a day = 30 minutes a week"]],
    notes: "Imaginary project with made-up numbers, for the maths, computing and city-planning teams: a route map is a graph, the routes are edges, and the time is the weight. The same idea as shortest-path and facility-location projects. About 2–3 minutes.",
    draw: async (px0, py0) => {
      const hx = px0 + 1.0, sx = px0 + 6.0, my = py0 + 2.1;
      const grey = "B8B6C6", win = C.accent2;
      // main road: straight
      s.addShape(pres.shapes.LINE, { x: hx + 0.35, y: my + 0.3, w: sx - hx - 0.35, h: 0, line: { color: grey, width: 4 }, objectName: "rt-main" });
      // market lane: up and over
      s.addShape(pres.shapes.LINE, { x: hx + 0.35, y: py0 + 1.15, w: 0, h: my + 0.3 - py0 - 1.15, line: { color: grey, width: 4 }, objectName: "rt-m1" });
      s.addShape(pres.shapes.LINE, { x: hx + 0.35, y: py0 + 1.15, w: sx - hx, h: 0, line: { color: grey, width: 4 }, objectName: "rt-m2" });
      s.addShape(pres.shapes.LINE, { x: sx + 0.35, y: py0 + 1.15, w: 0, h: my + 0.3 - py0 - 1.15, line: { color: grey, width: 4 }, objectName: "rt-m3" });
      // shortcut: diagonal dip, highlighted
      s.addShape(pres.shapes.LINE, { x: hx + 0.35, y: my + 0.3, w: (sx - hx) / 2, h: 0.75, line: { color: win, width: 6 }, objectName: "rt-s1" });
      s.addShape(pres.shapes.LINE, { x: hx + 0.35 + (sx - hx) / 2, y: my + 0.3, w: (sx - hx) / 2 - 0.35 + 0.35, h: 0.75, flipV: true, line: { color: win, width: 6 }, objectName: "rt-s2" });
      const node = (x, lab, col, id) => {
        s.addShape(pres.shapes.OVAL, { x, y: my, w: 0.7, h: 0.6, fill: { color: col }, line: { type: "none" }, objectName: id });
        s.addText(lab, { x: x - 0.2, y: my, w: 1.1, h: 0.6, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: id + "-t" });
      };
      node(hx, "Home", C.text1, "rt-home"); node(sx, "School", C.text1, "rt-school");
      const pill = (x, y, t, col, id) => { s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 1.9, h: 0.38, rectRadius: 0.19, fill: { color: col }, line: { type: "none" }, objectName: id }); s.addText(t, { x, y, w: 1.9, h: 0.38, fontSize: 11, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: id + "-t" }); };
      pill(px0 + 2.75, py0 + 0.96, "Market lane \u00B7 22 min", "8F8DA0", "rt-p1");
      pill(px0 + 2.75, my + 0.11, "Main road \u00B7 18 min", "8F8DA0", "rt-p2");
      pill(px0 + 2.75, my + 0.85, "Shortcut \u00B7 12 min", win, "rt-p3");
    },
  });

  // ======================= 5. Before / after =======================
  s = S("Title only Day 2", "Day 2: Live makeover");
  title(s, "From a summary to a poster plan");
  // before
  txt(s, "BEFORE", { x: 0.6, y: 1.45, w: 5.6, h: 0.4, fontSize: 14, bold: true, color: C.accent1, objectName: "before-label" });
  card(s, 0.6, 1.9, 5.6, 4.7, "before-card");
  txt(s, [
    { text: "The Last Carbon: Biostimulation of LDPE-Degrading Microbes in Modified Winogradsky Columns", options: { bold: true, breakLine: true } },
    { text: "We're building mini layered mud ecosystems in clear plastic bottles, called Winogradsky columns, using soil, water, and a couple of simple nutrients. Different kinds of microbes naturally settle into colorful layers from top to bottom depending on how much light and oxygen they like. Inside each bottle, we place strips of everyday LDPE plastic…", options: { color: C.text2 } },
  ], { x: 0.9, y: 2.15, w: 5.0, h: 4.2, fontSize: 14, paraSpaceAfter: 8, objectName: "before-text" });
  s.addImage({ data: await icon("TbArrowRight", HEX.dk2), x: 6.35, y: 3.85, w: 0.6, h: 0.6, altText: "arrow", objectName: "ba-arrow" });
  // after: wireframe poster
  txt(s, "AFTER", { x: 7.1, y: 1.45, w: 5.6, h: 0.4, fontSize: 14, bold: true, color: C.accent2, objectName: "after-label" });
  const ax = 7.1, ay = 1.9;
  s.addShape(pres.shapes.RECTANGLE, { x: ax, y: ay, w: 5.6, h: 4.7, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: "after-frame" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: ax + 0.25, y: ay + 0.2, w: 5.1, h: 0.6, rectRadius: 0.06, fill: { color: C.text1 }, line: { type: "none" }, objectName: "after-title-bg" });
  s.addText("Can mud in a bottle eat our plastic bags?", { x: ax + 0.25, y: ay + 0.2, w: 5.1, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, fontFace: THEME.headFontFace, objectName: "after-title" });
  // hero jar
  const jx = ax + 2.2, jy = ay + 1.0;
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: jx, y: jy, w: 1.2, h: 2.2, rectRadius: 0.18, fill: { color: C.background1 }, line: { color: HEX.dk2, width: 1.5 }, objectName: "jar" });
  ["CFE8F7", "A6D785", "7CB342", "C2185B", "8E5A9B", "3E3A2E"].forEach((b, i) => s.addShape(pres.shapes.RECTANGLE, { x: jx + 0.09, y: jy + 0.22 + i * 0.31, w: 1.02, h: 0.31, fill: { color: b }, line: { type: "none" }, objectName: "jar-band" + i }));
  txt(s, "Main picture: the real jar", { x: ax + 0.3, y: ay + 1.9, w: 1.8, h: 0.6, fontSize: 12, italic: true, color: C.text2, objectName: "hero-note" });
  const pn = [["Why?", "Plastic bags last for centuries"], ["How?", "One change per jar, 3 jars each"], ["Found", "Which jar ate the most plastic"]];
  for (let i = 0; i < 3; i++) {
    const x = ax + 0.25 + i * 1.72;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: ay + 3.4, w: 1.6, h: 1.1, rectRadius: 0.06, fill: { color: ACC[i + 1] }, line: { type: "none" }, objectName: "after-panel" + i });
    s.addText([{ text: pn[i][0], options: { bold: true, breakLine: true, fontSize: 14 } }, { text: pn[i][1], options: { fontSize: 11 } }], { x: x + 0.08, y: ay + 3.45, w: 1.44, h: 1.0, color: i === 1 ? C.text1 : C.background1, valign: "middle", margin: 0, isTextBox: true, objectName: "after-panel-text" + i });
  }
  s.addNotes("Do this live on screen in Canva or Slides: 1) find the main picture, 2) rewrite the title as a question, 3) split the rest into Why / How / What we found. About 12 minutes. Kalapi's summary used with her plan from the app.");

  // ======================= 5c. Meet MolDraw =======================
  pres.addSection({ title: "Day 2: Drawing molecules" });
  s = S("Title only Day 2", "Day 2: Drawing molecules");
  title(s, "Drawing molecules: MolDraw");
  s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: 1.5, w: 8.2, h: 8.2 * 877 / 1913, fill: { color: C.background1 }, line: { color: "D0CFDA", width: 1 }, objectName: "md-frame" });
  s.addImage({ path: CH + "moldraw.png", x: 0.6, y: 1.5, w: 8.2, h: 8.2 * 877 / 1913, altText: "MolDraw editor with a 2D structure and its 3D model", objectName: "md-shot" });
  txt(s, "moldraw.com \u00B7 free, in the browser", { x: 0.6, y: 5.4, w: 8.2, h: 0.35, fontSize: 13, color: C.text2, objectName: "md-url" });
  const mds = [["TbSearch", "Search or draw", "Type a name or draw bonds"], ["TbCube", "Check it in 3D", "See the real shape"], ["TbDownload", "Download PNG or SVG", "Transparent background"], ["TbLayoutBoard", "Place it in Canva", "Add a name and an everyday label"]];
  for (let i = 0; i < 4; i++) {
    const y = 1.5 + i * 1.3;
    card(s, 9.1, y, 3.6, 1.15, "mds-card" + i);
    await iconCircle(s, mds[i][0], 9.25, y + 0.2, 0.75, ACC[i + 1], "mds" + i);
    txt(s, [{ text: mds[i][1], options: { bold: true, breakLine: true, fontSize: 15 } }, { text: mds[i][2], options: { color: C.text2, fontSize: 12 } }], { x: 10.15, y: y + 0.12, w: 2.45, h: 0.9, valign: "middle", objectName: "mds" + i });
  }
  s.addNotes("Only some teams need this (next slide). Show a quick demo: search a molecule, look at 3D, download PNG, drop it into Canva. Keep this and the next slide to about 5 minutes.");

  // ======================= 5d. Who draws molecules =======================
  s = S("Title only Day 2", "Day 2: Drawing molecules");
  title(s, "Who draws molecules in MolDraw?");
  const grp = [
    ["MUST USE: the chemistry is the story", C.accent1, [
      ["Soham Penurkar + Deeptangshu Poddar", "same project, \u201Ccupron\u201D", "Benzoin + hydroxylamine \u2192 \u03B1-benzoin oxime reaction scheme, then the oxime binding Cu\u00B2\u207A (the detection step). Check the name on the poster: \u03B1-benzoin oxime."],
      ["Anay Sharma + Aadit Mehta", "dye photocatalysis", "The dye molecule going to CO\u2082 + H\u2082O on TiO\u2082 under light. For \u201Celectron bombardment\u201D: a MolDraw structure next to a Canva TiO\u2082 particle. Which dye? (methylene blue is the usual choice)"],
      ["Sharadha T", "\u03B3-cyclodextrin MOF", "\u03B3-Cyclodextrin ring (8 glucose units) and the metal nodes (Co, Ni, Cu, Zn). The MOF template library in MolDraw helps with \u201Cbuilding in 3D\u201D."]]],
    ["USEFUL: one structure makes the poster stronger", C.accent2, [
      ["Nandini Gapchup (+ Aditya)", "same project", "Antimycin A, the drug used (20 \u00B5M, 1 hour), with a note that it blocks complex III."],
      ["Kalapi, Mithun, Arshika, Chinmayee", "LDPE / Winogradsky", "LDPE repeat unit \u2013(CH\u2082\u2013CH\u2082)\u2099\u2013 and the oxidised chain with C=O groups: what \u201Cmicrobes breaking the plastic\u201D looks like chemically."],
      ["Aaradhya Kapase", "river water", "Optional: only if you show the hardness titration (EDTA)."]]],
  ];
  let gy = 1.3;
  for (let g = 0; g < 2; g++) {
    txt(s, grp[g][0], { x: 0.6, y: gy, w: 12.1, h: 0.32, fontSize: 13, bold: true, color: grp[g][1], objectName: "grp" + g });
    gy += 0.38;
    for (let r = 0; r < 3; r++) {
      const row = grp[g][2][r], h = 0.68;
      card(s, 0.6, gy, 12.1, h, "who-card" + g + r, g === 0 ? C.background2 : C.background1);
      s.addShape(pres.shapes.RECTANGLE, { x: 0.6, y: gy, w: 0.08, h, fill: { color: grp[g][1] }, line: { type: "none" }, objectName: "who-bar" + g + r });
      txt(s, [{ text: row[0], options: { bold: true, breakLine: true, fontSize: 13 } }, { text: row[1], options: { color: C.text2, fontSize: 11, italic: true } }], { x: 0.85, y: gy + 0.06, w: 3.4, h: h - 0.12, valign: "middle", objectName: "who-name" + g + r });
      txt(s, row[2], { x: 4.35, y: gy + 0.06, w: 8.2, h: h - 0.12, fontSize: 12, valign: "middle", objectName: "who-what" + g + r });
      gy += h + 0.08;
    }
    gy += 0.12;
  }
  s.addNotes("Everyone else does not need structures; Canva shapes and icons are enough. Ask Anay and Aadit which dye they use.");

  // ======================= 6. Section: team rooms =======================
  pres.addSection({ title: "Day 2: Team rooms" });
  s = S("Title only Day 2", "Day 2: Team rooms");
  title(s, "Team rooms: 25 minutes to plan it");
  const rooms = [["TbRecycle", "Room 1", "Microbes + dye clean-up", "Kalapi, Mithun, Arshika, Chinmayee, Anay, Aadit"], ["TbTelescope", "Room 2", "Telescope + light", "Arnav, Aayush, Ishaan, Reyansh, Aarya, Atharv, Siddharth, Ankur, Shiven"], ["TbDroplet", "Room 3", "River water + glacier ice", "Sarthak, Arjun G., Paarth, Aaradhya, Unma, Kanishk"],
    ["TbMathFunction", "Room 4", "Maths, computing, city planning", "Abhiram, Riya, Sharanya, Tejas, Vedant, Zohair, Ira, Pratyush"], ["TbMicroscope", "Room 5", "Biology lab, chemistry, devices", "Hanika, Kavya, Aditya, Nandini, Sharadha, Deeptangshu, Soham, Arjun B."]];
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.47;
    card(s, x, 1.5, 2.27, 4.0, "room-card" + i);
    await iconCircle(s, rooms[i][0], x + 0.25, 1.75, 0.8, ACC[i], "room" + i);
    txt(s, rooms[i][1], { x: x + 0.25, y: 2.75, w: 1.85, h: 0.45, fontSize: 20, bold: true, fontFace: THEME.headFontFace, objectName: "room-name" + i });
    txt(s, rooms[i][2], { x: x + 0.25, y: 3.25, w: 1.85, h: 0.75, fontSize: 14, bold: true, objectName: "room-topic" + i });
    txt(s, rooms[i][3], { x: x + 0.25, y: 4.05, w: 1.85, h: 1.35, fontSize: 12, color: C.text2, objectName: "room-who" + i });
  }
  txt(s, "Students who haven't shared a plan yet: join the room closest to your project.", { x: 0.6, y: 5.8, w: 12.1, h: 0.5, fontSize: 16, color: C.text2, objectName: "rooms-note" });
  s.addNotes("Ask Amogh to set up 5 breakout rooms in advance. Visit each room for 3–4 minutes. Teams on the same project plan one matching series.");

  // ======================= 7. Planning sheet =======================
  s = S("Title only Day 2", "Day 2: Team rooms");
  title(s, "Your planning sheet");
  const sheet = [["TbEye", "Main picture", "What do people see first? Sketch it."], ["TbMessageCircle", "Hook", "Your title as a question or claim, 10 words max"], ["TbTarget", "Why?", "The problem, in one sentence"], ["TbFlask", "How?", "What you did, in 3 steps"], ["TbChartLine", "What we found", "Your result, or what you expect to find"], ["TbUsers", "Format + who does what", "Poster, model, video… and each person's part"]];
  for (let i = 0; i < 6; i++) {
    const x = 0.6 + (i % 2) * 6.15, y = 1.5 + Math.floor(i / 2) * 1.75;
    card(s, x, y, 5.9, 1.5, "sheet-card" + i);
    await iconCircle(s, sheet[i][0], x + 0.3, y + 0.32, 0.85, ACC[i], "sheet" + i);
    txt(s, [{ text: sheet[i][1], options: { bold: true, fontSize: 18, breakLine: true } }, { text: sheet[i][2], options: { color: C.text2 } }], { x: x + 1.45, y: y + 0.25, w: 4.2, h: 1.1, fontSize: 15, objectName: "sheet" + i + "-text" });
  }
  s.addNotes("Paste these six headings into each breakout room's chat. One person types, everyone sketches.");

  // ======================= 8. Break =======================
  pres.addSection({ title: "Day 2: Break" });
  s = S("Section dark", "Day 2: Break");
  title(s, "2-minute break");
  s.addText("Stand up, stretch, refill your water. Back at 5:33 pm.", { placeholder: "body" });
  await iconCircle(s, "TbCoffee", 10.3, 2.6, 2.0, C.accent3, "break");

  // ======================= 9. Gallery walk =======================
  pres.addSection({ title: "Day 2: Gallery walk" });
  s = S("Title only Day 2", "Day 2: Gallery walk");
  title(s, "Gallery walk: 1 minute per team");
  const gw = [["TbPresentation", "Show", "Hold up your main picture and read your hook"], ["TbRoute", "Explain", "Why · How · What we found in three sentences"], ["TbClock", "Stop", "One minute, then the next team"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 2.05;
    card(s, x, 1.5, 1.85, 3.3, "gw-card" + i);
    await iconCircle(s, gw[i][0], x + 0.25, 1.75, 0.75, ACC[i], "gw" + i);
    txt(s, gw[i][1], { x: x + 0.25, y: 2.7, w: 1.4, h: 0.45, fontSize: 18, bold: true, objectName: "gw-name" + i });
    txt(s, gw[i][2], { x: x + 0.25, y: 3.2, w: 1.45, h: 1.5, fontSize: 13, color: C.text2, objectName: "gw-desc" + i });
  }
  card(s, 7.0, 1.5, 5.7, 3.3, "fb-card", C.text1);
  txt(s, "Everyone else, in the chat:", { x: 7.35, y: 1.75, w: 5.0, h: 0.45, fontSize: 16, color: C.background1, objectName: "fb-head" });
  const fb = [["Clear:", "what you understood instantly", C.accent2], ["Confusing:", "what made you stop", C.accent1], ["One idea:", "something they could try", C.accent3]];
  for (let i = 0; i < 3; i++) {
    s.addShape(pres.shapes.OVAL, { x: 7.35, y: 2.45 + i * 0.75, w: 0.4, h: 0.4, fill: { color: fb[i][2] }, line: { type: "none" }, objectName: "fb-dot" + i });
    txt(s, [{ text: fb[i][0] + " ", options: { bold: true } }, { text: fb[i][1] }], { x: 7.95, y: 2.47 + i * 0.75, w: 4.5, h: 0.45, fontSize: 16, color: C.background1, objectName: "fb" + i });
  }
  txt(s, "Be kind and specific: \u201CI'd move the jar to the middle\u201D helps more than \u201CNice!\u201D", { x: 0.6, y: 5.2, w: 12.1, h: 0.6, fontSize: 18, italic: true, objectName: "gw-note" });
  s.addNotes("About 30 minutes for all teams. Add one improvement after each.");

  // ======================= 10. Beyond posters =======================
  pres.addSection({ title: "Day 2: Beyond posters" });
  s = S("Title only Day 2", "Day 2: Beyond posters");
  title(s, "Beyond posters: models, videos, interactives");
  const bp = [["TbCube", "3D models", ["Make it touchable and sturdy", "Label the parts people should notice", "Put a small poster next to it"], "MOF lattice, telescope mount, jars, occultation model"],
    ["TbMovie", "Animation / video", ["About 30 seconds, one idea", "Works without sound: use captions", "Loop it on a tablet or laptop"], "LDPE weeks, plasmid journey, glacier time-lapse"],
    ["TbHandClick", "Interactive", ["Show the rule first", "Let people discover the surprise", "Test it on a younger sibling"], "Tic-tac-toe, city planner, primes, light demo"]];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.15;
    card(s, x, 1.5, 3.9, 4.9, "bp-card" + i);
    await iconCircle(s, bp[i][0], x + 0.3, 1.8, 0.9, ACC[i + 3], "bp" + i);
    txt(s, bp[i][1], { x: x + 0.3, y: 2.9, w: 3.3, h: 0.5, fontSize: 22, bold: true, fontFace: THEME.headFontFace, objectName: "bp-name" + i });
    txt(s, bp[i][2].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 2 } })), { x: x + 0.3, y: 3.5, w: 3.3, h: 1.9, fontSize: 15, paraSpaceAfter: 6, objectName: "bp-tips" + i });
    txt(s, "e.g. " + bp[i][3], { x: x + 0.3, y: 5.5, w: 3.3, h: 0.7, fontSize: 12, italic: true, color: C.text2, objectName: "bp-eg" + i });
  }
  s.addNotes("11 of you picked 3D models, 7 animation. Most will combine a model or demo with a small poster.");

  // ======================= 11. Road to 28 Feb =======================
  pres.addSection({ title: "Day 2: Wrap-up" });
  s = S("Title only Day 2", "Day 2: Wrap-up");
  title(s, "The road to 28 February");
  const ms = [["Today", "Your plan", "Main picture, hook, 3 panels"], ["Early Jan", "Rough sketch", "Pencil version, shared on the app"], ["Late Jan", "First draft", "Digital draft, feedback from mentors"], ["Mid Feb", "Final", "Print, build, rehearse your 1-minute pitch"], ["28 Feb", "Showcase", "National Science Day"]];
  s.addShape(pres.shapes.LINE, { x: 1.2, y: 2.75, w: 10.9, h: 0, line: { color: HEX.dk2, width: 2 }, objectName: "timeline" });
  for (let i = 0; i < 5; i++) {
    const x = 0.6 + i * 2.47;
    s.addShape(pres.shapes.OVAL, { x: x + 0.65, y: 2.4, w: 0.7, h: 0.7, fill: { color: i === 4 ? C.accent1 : ACC[i + 1] }, line: { type: "none" }, objectName: "ms-dot" + i });
    txt(s, ms[i][0], { x, y: 1.6, w: 2.0, h: 0.5, fontSize: 18, bold: true, align: "center", fontFace: THEME.headFontFace, objectName: "ms-when" + i });
    txt(s, ms[i][1], { x, y: 3.4, w: 2.0, h: 0.45, fontSize: 18, bold: true, align: "center", objectName: "ms-what" + i });
    txt(s, ms[i][2], { x, y: 3.9, w: 2.0, h: 1.1, fontSize: 14, align: "center", color: C.text2, objectName: "ms-desc" + i });
  }
  txt(s, "Suggested milestones. Check the dates with your mentors.", { x: 0.6, y: 5.5, w: 12.1, h: 0.4, fontSize: 14, italic: true, color: C.text2, objectName: "ms-note" });
  s.addNotes("These dates are suggestions, not from IISER. The showcase on 28 Feb is from Amogh's programme email.");

  // ======================= 12. Thank you =======================
  s = S("Section dark", "Day 2: Wrap-up");
  title(s, "Thank you!");
  s.addText([
    { text: "Keep posting your progress and sketches on the app", options: { breakLine: true } },
    { text: "Comment on each other's plans: clear / confusing / one idea" },
  ], { placeholder: "body", fontSize: 18 });
  txt(s, "lgip-illustration-2026.rafeequemavoor.workers.dev", { x: 0.8, y: 6.3, w: 8, h: 0.4, fontSize: 16, color: C.accent3, objectName: "link" });
  await iconCircle(s, "TbSparkles", 10.3, 2.6, 2.0, C.accent1, "thanks");
  s.addNotes("Thank Amogh, Jasmine and the LGIP team. Ask for quick feedback in the chat.");

  }
  fs.mkdirSync("/home/user/lodhagenius/workshop", { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
