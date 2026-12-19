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
  pres.title = "Illustrating your Science – Day 2";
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
      { text: { text: "Illustrating your Science · Day 2", options: { x: 0.6, y: 6.95, w: 6, h: 0.3, fontSize: 10, color: C.text2, margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 6.95, w: 0.6, h: 0.3, fontSize: 10, color: C.text2, align: "right" },
  });

  const S = (master, section) => pres.addSlide({ masterName: master, sectionTitle: section });
  const title = (s, t) => s.addText(t, { placeholder: "title" });

  // ======================= 1. Title =======================
  pres.addSection({ title: "Welcome" });
  let s = S("Title dark", "Welcome");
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
  s = S("Title only", "Welcome");
  title(s, "Today's plan");
  const agenda = [
    ["4:30", "Recap + your hooks", "TbMessageCircle"], ["4:40", "Live makeover", "TbBrush"], ["5:05", "Team rooms: plan it", "TbUsers"], ["5:30", "2-minute break", "TbCoffee"],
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
  s = S("Title only", "Welcome");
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
  pres.addSection({ title: "Live makeover" });
  s = S("Section dark", "Live makeover");
  title(s, "Live makeover");
  s.addText("Watch one real plan turn from a wall of text into a poster plan", { placeholder: "body" });
  await iconCircle(s, "TbBrush", 10.3, 2.6, 2.0, C.accent4, "makeover");

  // ======================= 5. Before / after =======================
  s = S("Title only", "Live makeover");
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
  s.addNotes("Do this live on screen in Canva or Slides: 1) find the main picture, 2) rewrite the title as a question, 3) split the rest into Why / How / What we found. About 20 minutes. Kalapi's summary used with her plan from the app.");

  // ======================= 6. Section: team rooms =======================
  pres.addSection({ title: "Team rooms" });
  s = S("Title only", "Team rooms");
  title(s, "Team rooms: 25 minutes to plan it");
  const rooms = [["TbRecycle", "Room 1", "Microbes + dye clean-up", "Kalapi, Mithun, Arshika, Chinmayee, Anay, Aadit"], ["TbTelescope", "Room 2", "Telescope + light", "Arnav, Aayush, Ishaan, Reyansh, Atharv, Siddharth, Ankur"], ["TbDroplet", "Room 3", "River water + glacier ice", "Sarthak, Arjun G., Paarth, Unma, Kanishk"],
    ["TbMathFunction", "Room 4", "Maths, computing, city planning", "Abhiram, Riya, Sharanya, Tejas, Vedant, Zohair, Ira, Pratyush"], ["TbMicroscope", "Room 5", "Biology lab, chemistry, devices", "Hanika, Kavya, Aditya, Sharadha, Deeptangshu, Arjun B."]];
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
  s = S("Title only", "Team rooms");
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
  pres.addSection({ title: "Break" });
  s = S("Section dark", "Break");
  title(s, "2-minute break");
  s.addText("Stand up, stretch, refill your water. Back at 5:33 pm.", { placeholder: "body" });
  await iconCircle(s, "TbCoffee", 10.3, 2.6, 2.0, C.accent3, "break");

  // ======================= 9. Gallery walk =======================
  pres.addSection({ title: "Gallery walk" });
  s = S("Title only", "Gallery walk");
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
  pres.addSection({ title: "Beyond posters" });
  s = S("Title only", "Beyond posters");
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
  pres.addSection({ title: "Wrap-up" });
  s = S("Title only", "Wrap-up");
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
  s = S("Section dark", "Wrap-up");
  title(s, "Thank you!");
  s.addText([
    { text: "Keep posting your progress and sketches on the app", options: { breakLine: true } },
    { text: "Comment on each other's plans: clear / confusing / one idea" },
  ], { placeholder: "body", fontSize: 18 });
  txt(s, "lgip-illustration-2026.rafeequemavoor.workers.dev", { x: 0.8, y: 6.3, w: 8, h: 0.4, fontSize: 16, color: C.accent3, objectName: "link" });
  await iconCircle(s, "TbSparkles", 10.3, 2.6, 2.0, C.accent1, "thanks");
  s.addNotes("Thank Amogh, Jasmine and the LGIP team. Ask for quick feedback in the chat.");

  fs.mkdirSync("/home/user/lodhagenius/workshop", { recursive: true });
  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
