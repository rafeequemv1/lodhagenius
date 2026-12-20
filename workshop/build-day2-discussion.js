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
const OUT = "/home/user/lodhagenius/workshop/Illustrating-your-Science-Day2.pptx";

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Illustrating your Science – Day 2 discussion";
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
  // ======================= D2 Title =======================
  pres.addSection({ title: "Day 2: Discussion" });
  s = S("Section dark", "Day 2: Discussion");
  title(s, "Day 2: your first drafts");
  s.addText("Illustrating your Science \u00B7 Sun 20 Dec 2026 \u00B7 4:30\u20136:30 pm. Your drafts, your questions, and the road to 28 February.", { placeholder: "body" });
  await iconCircle(s, "TbMessageCircle", 10.3, 2.6, 2.0, C.accent2, "d2title");
  // ======================= D2 plan =======================
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "Today's plan");
  const agenda2 = ["Your first drafts: 6 posted overnight", "Feedback on each draft", "What the drafts have in common", "9 new plans since yesterday", "2-minute break", "Family spotlights and your sketches", "The road to 28 February", "Your second draft"];
  txt(s, agenda2.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < agenda2.length - 1 } })), { x: 0.8, y: 1.5, w: 9.5, h: 5.2, fontSize: 24, paraSpaceAfter: 12, objectName: "agenda2" });
  await iconCircle(s, "TbMessageCircle", 10.6, 2.4, 1.8, C.accent2, "agenda2-icon");
  s.addNotes("Today is a discussion day. Start with the drafts students posted in the app's comments; ask each student to say their project in one sentence before you give feedback.");

  // ======================= D2 drafts =======================
  const DR = "/tmp/claude-0/s/584542121378/scratchpad/drafts/";
  const drafts = [
    ["c4.jpg", "Pratyush B.", "Fair city planning: where to place the hospital (Dijkstra's algorithm)", null,
      ["Title is a question anyone can ask", "A real city map is the main picture", "Uses the hospital analogy: maths made concrete"],
      ["Draw what your last line says: the map turning into dots and lines, side by side", "Show Dijkstra as 3 numbered steps in a small strip", "Mark your answer: the best hospital spot on your map"]],
    ["c6.jpg", "Ved Pawar", "Identifying surface changes with occultations", "Font will be changed and the star size will be made smaller. Data is to be added.",
      ["Clean template: one hero picture, then info boxes", "Dark space background makes the asteroid stand out", "A QR box for sources is already planned"],
      ["Let the hero show the occultation: the star going behind the asteroid, with the brightness dip drawn under it", "Title as a question: \u201CHas this asteroid's surface changed?\u201D", "Two dips side by side (before / after) show a surface change in one glance"]],
    ["c7.jpg", "Sharadha T", "Metal-organic frameworks with \u03B3-cyclodextrin", null,
      ["A big 3D structure with labelled call-outs (Layout 4)", "The \u03B3CD cone and \u201Cring of 8 glucose\u201D make it concrete", "Synthesis methods drawn as real tubes, not text"],
      ["Put a hook in the title: \u201CCan sugar rings build a sponge for metals?\u201D", "Add your analogy line: a football field of surface in a ketchup sachet", "Drop the DNA helices in the corners: they are not part of your story"]],
    ["c8.jpg", "Anoop Jadhav", "City optimisation software: where to put a hospital", null,
      ["The title states the question", "A cycle around the map shows the whole process", "Advantages written in plain words"],
      ["Same topic as Pratyush and Ira: plan your posters as a matching series", "Mark the chosen point on the map: that is your result", "Fix small words: \u201CHospital built\u201D, \u201CSuccessful\u201D, Dijkstra's algorithm. Export from Canva instead of photographing the screen"]],
    ["c9.jpg", "Aarya Kuwar", "Occultations: hide and seek of the celestial bodies", "This is the template showing which info will be added where. Some of the content has already been added\u2026",
      ["The dancer in the spotlight is a great hook", "Why / How / What did you find / What for panels: principle 4", "A separate box for the advanced audience: principle 2"],
      ["Shorten the title and drop the underlined script font: it is hard to read from 1 metre", "Put text on plain dark panels; the star map behind competes with it", "Ved has the same topic: match colours and fonts as a series"]],
    ["c5.jpg", "Mithun Prabhu", "The Last Carbon: microbes and LDPE in a Winogradsky column", null,
      ["The labelled column is a strong main picture", "Day 0 \u2192 Week 8 strip shows change over time", "Method as 4 simple picture steps"],
      ["12 sections is too many for 5 seconds: make the jar the hero, one line per box", "The graph and conclusion must be your own data. Until you have it, mark them \u201Cexpected\u201D or leave them empty", "Credit every picture; match with Kalapi, Arshika, Chinmayee, Anvi"]]];
  // overview
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "6 first drafts, posted before today's session");
  for (let i = 0; i < drafts.length; i++) {
    const p = DR + drafts[i][0], m = await sharp(p).metadata();
    const bx = 0.6 + i * 2.05, by = 1.5, bw = 1.9, bh = 3.9;
    let w = bw, h = bw * m.height / m.width; if (h > bh) { h = bh; w = bh * m.width / m.height; }
    s.addShape(pres.shapes.RECTANGLE, { x: bx, y: by, w: bw, h: bh, fill: { color: C.background2 }, line: { type: "none" }, objectName: "ov-bg" + i });
    s.addImage({ path: p, x: bx + (bw - w) / 2, y: by + (bh - h) / 2, w, h, altText: "First draft by " + drafts[i][1], objectName: "ov-img" + i });
    txt(s, [{ text: drafts[i][1], options: { bold: true, breakLine: true, fontSize: 13 } }, { text: drafts[i][2], options: { color: C.text2, fontSize: 10.5 } }], { x: bx, y: 5.5, w: bw, h: 1.2, valign: "top", objectName: "ov-t" + i });
  }
  s.addNotes("Posted as comments on the app between 8:30 am and 1:30 pm today. Thank them: a rough draft is exactly what we need for today.");
  // one slide per draft
  for (let i = 0; i < drafts.length; i++) {
    const [file, who, what, note, good, tryit] = drafts[i];
    const p = DR + file, m = await sharp(p).metadata();
    s = S("Title only Day 2", "Day 2: Discussion");
    title(s, "First draft: " + who);
    const bx = 0.6, by = 1.35, bw = m.width > m.height ? 5.5 : 4.2, bh = 5.4;
    let w = bw, h = bw * m.height / m.width; if (h > bh) { h = bh; w = bh * m.width / m.height; }
    const y = by + (bh - h) / 2;
    s.addShape(pres.shapes.RECTANGLE, { x: bx - 0.04, y: y - 0.04, w: w + 0.08, h: h + 0.08, fill: { color: C.background1 }, line: { color: "D9D7E3", width: 1 }, objectName: "dr-frame" });
    s.addImage({ path: p, x: bx, y, w, h, altText: "First draft by " + who + ": " + what, objectName: "dr-img" });
    const rx = bx + w + 0.45, rw = 12.73 - rx;
    txt(s, what, { x: rx, y: 1.35, w: rw, h: 0.55, fontSize: 15, italic: true, color: C.text2, objectName: "dr-what" });
    let ry = 1.95;
    if (note) { txt(s, [{ text: who.split(" ")[0] + ": ", options: { bold: true } }, { text: "\u201C" + note + "\u201D", options: { italic: true } }], { x: rx, y: ry, w: rw, h: 0.6, fontSize: 11.5, color: C.text2, objectName: "dr-note" }); ry += 0.65; }
    const ch = (6.75 - ry - 0.15) / 2;
    card(s, rx, ry, rw, ch, "dr-good");
    txt(s, [{ text: "What works", options: { bold: true, fontSize: 15, color: C.accent2, breakLine: true } }].concat(good.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < good.length - 1 } }))), { x: rx + 0.2, y: ry + 0.08, w: rw - 0.35, h: ch - 0.16, fontSize: 15.5, paraSpaceAfter: 6, valign: "top", objectName: "dr-good-t" });
    card(s, rx, ry + ch + 0.15, rw, ch, "dr-try");
    txt(s, [{ text: "Try next", options: { bold: true, fontSize: 15, color: C.accent1, breakLine: true } }].concat(tryit.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < tryit.length - 1 } }))), { x: rx + 0.2, y: ry + ch + 0.23, w: rw - 0.35, h: ch - 0.16, fontSize: 15.5, paraSpaceAfter: 6, valign: "top", objectName: "dr-try-t" });
    s.addNotes("Ask " + who.split(" ")[0] + " for one sentence on the project, then do the 5-second test with the class: what is this poster about? Then go through What works before Try next." + (file === "c5.jpg" ? " Be gentle on the data point: ask whether the graph shows their own measurements. If a tool filled it in, it must be marked as expected or removed until they measure." : ""));
  }
  // patterns
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "What the drafts have in common");
  const pat = [["TbCheck", C.accent2, "Doing well", ["Question titles (Pratyush, Anoop)", "One main picture: map, column, MOF, asteroid", "Why / How / Found panels (Aarya, Mithun)", "Templates with placeholders: fine for a first draft (Ved, Aarya)"]],
    ["TbArrowRight", C.accent1, "Next step for most of you", ["Make the main picture show YOUR result, not just the topic", "Cut text: one line per box, big enough to read from 1 metre", "Same project = matching series: same colours, fonts, layout", "Real data only. Mark anything not measured yet as \u201Cexpected\u201D"]]];
  for (let i = 0; i < 2; i++) {
    const x = 0.6 + i * 6.15;
    card(s, x, 1.5, 5.9, 4.6, "pat-card" + i);
    await iconCircle(s, pat[i][0], x + 0.3, 1.75, 0.75, pat[i][1], "pat" + i);
    txt(s, pat[i][2], { x: x + 1.25, y: 1.85, w: 4.4, h: 0.55, fontSize: 20, bold: true, color: pat[i][1], fontFace: THEME.headFontFace, objectName: "pat-h" + i });
    txt(s, pat[i][3].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })), { x: x + 0.3, y: 2.75, w: 5.3, h: 3.2, fontSize: 16, paraSpaceAfter: 10, objectName: "pat-t" + i });
  }
  txt(s, "If an AI tool helped: check every number, picture and reference. Your poster must show what YOU did.", { x: 0.6, y: 6.25, w: 12.1, h: 0.45, fontSize: 14, italic: true, color: C.text2, objectName: "pat-ai" });
  s.addNotes("Draw this out of the class: ask the chat what they noticed across the six drafts before showing the right-hand card.");

  // ======================= D2 new plans =======================
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "9 new plans since yesterday: welcome!");
  const np = [["Sachi Devshatwar", "River water quality in Pune", "River water", 2], ["Anvi Thakur", "The Last Carbon: plastic-eating microbes", "Plastic-eating microbes", 0], ["Ved Pawar", "Surface changes seen through occultations", "Telescope & occultations", 1],
    ["Anamitro Dey", "Automated telescope tracking (+ sketch)", "Telescope & occultations", 1], ["Neel Iyer", "Spectroscopy: light to spectrum", "Light", 3], ["Ojas Sardesai", "Mathematical curves", "Maths & computing", 4],
    ["Arjun Bhatavadekar", "Now: mathematical curves in nature", "Maths & computing", 4], ["Anoop Jadhav", "City optimisation software", "Fair city planning", 5], ["Ira Patkar", "Benzoin oxime: a molecule that detects metals", "Chemistry & devices", 0]];
  for (let i = 0; i < np.length; i++) {
    const x = 0.6 + (i % 3) * 4.1, y = 1.45 + Math.floor(i / 3) * 1.7;
    card(s, x, y, 3.95, 1.5, "np-card" + i);
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h: 1.5, fill: { color: ACC[np[i][3]] }, line: { type: "none" }, objectName: "np-bar" + i });
    txt(s, [{ text: np[i][0], options: { bold: true, fontSize: 15, breakLine: true } }, { text: np[i][1], options: { fontSize: 12.5, breakLine: true } }, { text: np[i][2], options: { fontSize: 11, italic: true, color: C.text2 } }], { x: x + 0.25, y: y + 0.1, w: 3.6, h: 1.3, valign: "middle", objectName: "np-t" + i });
  }
  txt(s, "46 plans on the app now. Arjun B. switched topic from plant watering to mathematical curves.", { x: 0.6, y: 6.6, w: 12.1, h: 0.35, fontSize: 12, italic: true, color: C.text2, objectName: "np-note" });
  s.addNotes("Welcome the new students by name and point them to their project family. Ira Patkar (benzoin oxime) is new; Anvi joins the LDPE team; Neel the light team; Ojas and Arjun B. are both on mathematical curves and could work together.");

  // ======================= D2 break =======================
  s = S("Section dark", "Day 2: Discussion");
  title(s, "2-minute break");
  s.addText("Stand up, stretch, refill your water. Back in 2 minutes.", { placeholder: "body" });
  await iconCircle(s, "TbCoffee", 10.3, 2.6, 2.0, C.accent3, "d2break");

  // ======================= 17. Spotlight: Winogradsky =======================
  s = S("Title only Day 2", "Day 2: Discussion");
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
  s = S("Title only Day 2", "Day 2: Discussion");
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
  s = S("Title only Day 2", "Day 2: Discussion");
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
  s = S("Title only Day 2", "Day 2: Discussion");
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
  s = S("Title only Day 2", "Day 2: Discussion");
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
    ["/tmp/claude-0/s/584542121378/scratchpad/drafts/sk45.jpg", 792, 431, "Anamitro Dey", "Occultation model: an LED star and a moving cardboard asteroid",
      ["A working model people look into: the best kind of hook", "Each part is labelled", "Viewing holes put the visitor in the observer's place"],
      ["Add a light sensor and a small screen that draws the brightness dip as the asteroid passes", "A label card beside it: question + 3 lines (Layout 5)"]],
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
    s = S("Title only Day 2", "Day 2: Discussion");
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


  {
    const CH = "/tmp/claude-0/s/584542121378/scratchpad/chem/";
  // ======================= 11. Road to 28 Feb =======================
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "The road to 28 February");
  const ms = [["Today", "First draft", "Feedback in this session"], ["Early Jan", "Second draft", "Posted on the app, matched with your team"], ["Late Jan", "Mentor check", "Real data and images in, feedback from mentors"], ["Mid Feb", "Final", "Print, build, rehearse your 1-minute pitch"], ["28 Feb", "Showcase", "National Science Day"]];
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

  }

  // ======================= D2 second draft + thanks =======================
  s = S("Section dark", "Day 2: Discussion");
  title(s, "Next: your second draft");
  s.addText([
    { text: "Use today's feedback and post your second draft on the app", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Same project? Agree colours, fonts and layout as a team", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Show your mentor, then keep posting progress until 28 Feb", options: { bullet: { type: "number" }, breakLine: true } },
    { text: "Comment on two classmates' drafts: clear / confusing / one idea", options: { bullet: { type: "number" } } },
  ], { placeholder: "body", fontSize: 18, paraSpaceAfter: 8 });
  txt(s, "lgip-illustration-2026.rafeequemavoor.workers.dev", { x: 0.8, y: 6.3, w: 8, h: 0.4, fontSize: 16, color: C.accent3, objectName: "link" });
  await iconCircle(s, "TbSparkles", 10.3, 2.6, 2.0, C.accent1, "thanks");
  txt(s, "Thank you!", { x: 9.8, y: 4.8, w: 3, h: 0.6, fontSize: 24, bold: true, align: "center", color: C.background1, fontFace: THEME.headFontFace, objectName: "thanks-label" });
  s.addNotes("Thank Amogh, Jasmine and the LGIP team. Ask for quick feedback on the two days in the chat.");

  }
  fs.mkdirSync("/home/user/lodhagenius/workshop", { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
