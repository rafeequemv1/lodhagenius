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
  const agenda2 = ["Your first drafts: 8 posted so far", "Feedback on each draft", "What the drafts have in common", "10 new plans since yesterday", "2-minute break", "A new sketch: Anamitro's model", "The road to 28 February", "Your second draft"];
  txt(s, agenda2.map((t, i) => ({ text: t, options: { bullet: { type: "number" }, breakLine: i < agenda2.length - 1 } })), { x: 0.8, y: 1.5, w: 9.5, h: 5.2, fontSize: 24, paraSpaceAfter: 12, objectName: "agenda2" });
  await iconCircle(s, "TbMessageCircle", 10.6, 2.4, 1.8, C.accent2, "agenda2-icon");
  s.addNotes("Today is a discussion day. Start with the drafts students posted in the app's comments; ask each student to say their project in one sentence before you give feedback.");

  // ======================= D2 drafts =======================
  const DR = "/tmp/claude-0/s/584542121378/scratchpad/drafts/";
  const drafts = [
    ["c4.jpg", "Pratyush B.", "Fair city planning: where to place the hospital (Dijkstra's algorithm)", null,
      ["Title is a question anyone can ask", "A real city map is the main picture", "Uses the hospital analogy: maths made concrete"],
      ["Draw what your last line says: the map turning into dots and lines, side by side", "Show Dijkstra as 3 numbered steps in a small strip", "Mark your answer: the best hospital spot on your map"]],
    ["c6.jpg", "Ved Pawar", "Detecting surface changes via occultations (main output: animation + 3D model)", "Font will be changed and the star size will be made smaller. Data is to be added.",
      ["Clean plan: one hero picture, then three boxes", "The orange star already sits at the asteroid's edge: the moment of the occultation", "A QR box for sources is planned from the start"],
      ["Hero = the timing: star goes, star returns, brightness dip drawn under it", "Each dip's length is one line across the asteroid; many lines build its outline", "Careful: a different path or spin also changes the dip. Say what you compared"]],
    ["c7.jpg", "Sharadha T", "Metal-organic frameworks with \u03B3-cyclodextrin", null,
      ["A big 3D structure with labelled call-outs (Layout 4)", "The \u03B3CD cone and \u201Cring of 8 glucose\u201D make it concrete", "Synthesis methods drawn as real tubes, not text"],
      ["Put a hook in the title: \u201CCan sugar rings build a sponge for metals?\u201D", "Add your analogy line: a football field of surface in a ketchup sachet", "Drop the DNA helices in the corners: they are not part of your story"]],
    ["c8.jpg", "Anoop Jadhav", "City optimisation software: where to put a hospital", null,
      ["The title states the question", "A cycle around the map shows the whole process", "Advantages written in plain words"],
      ["Same topic as Pratyush and Ira: plan your posters as a matching series", "Mark the chosen point on the map: that is your result", "Fix small words: \u201CHospital built\u201D, \u201CSuccessful\u201D, Dijkstra's algorithm. Export from Canva instead of photographing the screen"]],
    ["c10.jpg", "Ira Swar", "Minimax urban planning: where is the best place to build a hospital?", null,
      ["The question subtitle hooks you straight away", "A real number up top makes it matter: help within the first hour", "Clear flow: two methods point into the Pune map, then one answer"],
      ["Mark your answer on the map: the best hospital spot and the roads to it", "Fill the two placeholder boxes with a 3-step picture each, not a paragraph", "Add a small source line for the 30% and 79.4% figures. Plan it as a series with Pratyush and Anoop"]],
    ["c9.jpg", "Aarya Kuwar", "Occultations: hide and seek of the celestial bodies", "This is the template showing which info will be added where. Some of the content has already been added\u2026",
      ["The dancer in the spotlight is a great hook", "Why / How / What did you find / What for panels: principle 4", "A separate box for the advanced audience: principle 2"],
      ["Shorten the title and drop the underlined script font: it is hard to read from 1 metre", "Put text on plain dark panels; the star map behind competes with it", "Ved has the same topic: match colours and fonts as a series"]],
    ["c5.jpg", "Mithun Prabhu", "The Last Carbon: microbes and LDPE in a Winogradsky column", null,
      ["The labelled column is a strong main picture", "Day 0 \u2192 Week 8 strip shows change over time", "Method as 4 simple picture steps"],
      ["12 sections is too many for 5 seconds: make the jar the hero, one line per box", "The graph and conclusion must be your own data. Until you have it, mark them \u201Cexpected\u201D or leave them empty", "Credit every picture; match with Kalapi, Arshika, Chinmayee, Anvi"]],
    ["sk48.jpg", "Aaradhya Kapase", "Mutha, a river explored scientifically: 7 water tests at sites along the river", null,
      ["The map with red dots shows exactly where you sampled", "The objective fits in one line", "Your own photo of the river bank feels real and local"],
      ["Swap the city skyline at the top for your own photo of the Mutha: the skyline does not look like Pune", "Put text on plain panels; the water texture behind makes it hard to read", "Save space for results: a heatmap with one row per site and one column per test (Layout 6)"]]];
  // overview
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "8 first drafts, posted before today's session");
  for (let i = 0; i < drafts.length; i++) {
    const p = DR + drafts[i][0], m = await sharp(p).metadata();
    const bx = 0.55 + i * 1.54, by = 1.5, bw = 1.44, bh = 3.9;
    let w = bw, h = bw * m.height / m.width; if (h > bh) { h = bh; w = bh * m.width / m.height; }
    s.addShape(pres.shapes.RECTANGLE, { x: bx, y: by, w: bw, h: bh, fill: { color: C.background2 }, line: { type: "none" }, objectName: "ov-bg" + i });
    s.addImage({ path: p, x: bx + (bw - w) / 2, y: by + (bh - h) / 2, w, h, altText: "First draft by " + drafts[i][1], objectName: "ov-img" + i });
    txt(s, [{ text: drafts[i][1], options: { bold: true, breakLine: true, fontSize: 12 } }, { text: drafts[i][2], options: { color: C.text2, fontSize: 9.5 } }], { x: bx, y: 5.5, w: bw, h: 1.2, valign: "top", objectName: "ov-t" + i });
  }
  s.addNotes("Posted on the app between 8:30 am and 4 pm today: seven as comments, and Aaradhya's with her new plan. Thank them: a rough draft is exactly what we need for today.");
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
    s.addNotes("Ask " + who.split(" ")[0] + " for one sentence on the project, then do the 5-second test with the class: what is this poster about? Then go through What works before Try next." + (file === "c6.jpg" ? " Ved's main output is an animation and a 3D model, so this poster is the companion piece. Ask what the video shows in its first 5 seconds. If the asteroid picture is not his own, he should credit it." : "") + (file === "c5.jpg" ? " Be gentle on the data point: ask whether the graph shows their own measurements. If a tool filled it in, it must be marked as expected or removed until they measure." : ""));
  }
  // patterns
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "What the drafts have in common");
  const pat = [["TbCheck", C.accent2, "Doing well", ["Question titles (Pratyush, Anoop, Ira)", "One main picture: map, column, MOF, asteroid, river", "Why / How / Found panels (Aarya, Mithun)", "Templates with placeholders: fine for a first draft (Ved, Aarya)"]],
    ["TbArrowRight", C.accent1, "Next step for most of you", ["Make the main picture show YOUR result, not just the topic", "Cut text: one line per box, big enough to read from 1 metre", "Same project = matching series: same colours, fonts, layout", "Real data only. Mark anything not measured yet as \u201Cexpected\u201D"]]];
  for (let i = 0; i < 2; i++) {
    const x = 0.6 + i * 6.15;
    card(s, x, 1.5, 5.9, 4.6, "pat-card" + i);
    await iconCircle(s, pat[i][0], x + 0.3, 1.75, 0.75, pat[i][1], "pat" + i);
    txt(s, pat[i][2], { x: x + 1.25, y: 1.85, w: 4.4, h: 0.55, fontSize: 20, bold: true, color: pat[i][1], fontFace: THEME.headFontFace, objectName: "pat-h" + i });
    txt(s, pat[i][3].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })), { x: x + 0.3, y: 2.75, w: 5.3, h: 3.2, fontSize: 16, paraSpaceAfter: 10, objectName: "pat-t" + i });
  }
  txt(s, "If an AI tool helped: check every number, picture and reference. Your poster must show what YOU did.", { x: 0.6, y: 6.25, w: 12.1, h: 0.45, fontSize: 14, italic: true, color: C.text2, objectName: "pat-ai" });
  s.addNotes("Draw this out of the class: ask the chat what they noticed across the eight drafts before showing the right-hand card.");

  // ======================= D2 new plans =======================
  s = S("Title only Day 2", "Day 2: Discussion");
  title(s, "10 new plans since yesterday: welcome!");
  const np = [["Sachi Devshatwar", "River water quality in Pune", "River water", 2], ["Anvi Thakur", "The Last Carbon: plastic-eating microbes", "Plastic-eating microbes", 0], ["Ved Pawar", "Surface changes seen through occultations", "Telescope & occultations", 1],
    ["Anamitro Dey", "Automated telescope tracking (+ sketch)", "Telescope & occultations", 1], ["Neel Iyer", "Spectroscopy: light to spectrum", "Light", 3], ["Ojas Sardesai", "Mathematical curves", "Maths & computing", 4],
    ["Arjun Bhatavadekar", "Now: mathematical curves in nature", "Maths & computing", 4], ["Anoop Jadhav", "City optimisation software", "Fair city planning", 5], ["Ira Patkar", "Benzoin oxime: a molecule that detects metals", "Chemistry & devices", 0], ["Aaradhya Kapase", "Mutha River pollution: 7 water tests (+ draft)", "River water", 2]];
  for (let i = 0; i < np.length; i++) {
    const x = 0.6 + (i % 4) * 3.05, y = 1.45 + Math.floor(i / 4) * 1.68;
    card(s, x, y, 2.9, 1.5, "np-card" + i);
    s.addShape(pres.shapes.RECTANGLE, { x, y, w: 0.07, h: 1.5, fill: { color: ACC[np[i][3]] }, line: { type: "none" }, objectName: "np-bar" + i });
    txt(s, [{ text: np[i][0], options: { bold: true, fontSize: 14, breakLine: true } }, { text: np[i][1], options: { fontSize: 11.5, breakLine: true } }, { text: np[i][2], options: { fontSize: 10.5, italic: true, color: C.text2 } }], { x: x + 0.22, y: y + 0.1, w: 2.6, h: 1.3, valign: "middle", objectName: "np-t" + i });
  }
  txt(s, "47 plans on the app now. Arjun B. switched topic from plant watering to mathematical curves.", { x: 0.6, y: 6.6, w: 12.1, h: 0.35, fontSize: 12, italic: true, color: C.text2, objectName: "np-note" });
  s.addNotes("Welcome the new students by name and point them to their project family. Ira Patkar (benzoin oxime) is new; Anvi joins the LDPE team; Neel the light team; Aaradhya joins Sachi on river water; Ojas and Arjun B. are both on mathematical curves and could work together.");

  // ======================= D2 break =======================
  s = S("Section dark", "Day 2: Discussion");
  title(s, "2-minute break");
  s.addText("Stand up, stretch, refill your water. Back in 2 minutes.", { placeholder: "body" });
  await iconCircle(s, "TbCoffee", 10.3, 2.6, 2.0, C.accent3, "d2break");

  // ======================= 5c. One slide per sketch =======================
  const SKD = "/tmp/claude-0/s/584542121378/scratchpad/sketches/";
  const each = [
    ["/tmp/claude-0/s/584542121378/scratchpad/drafts/sk45.jpg", 792, 431, "Anamitro Dey", "Occultation model: an LED star and a moving cardboard asteroid",
      ["A working model people look into: the best kind of hook", "Each part is labelled", "Viewing holes put the visitor in the observer's place"],
      ["Add a light sensor and a small screen that draws the brightness dip as the asteroid passes", "A label card beside it: question + 3 lines (Layout 5)"]],
  ];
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
