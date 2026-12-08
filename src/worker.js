// LGIP Advanced Science Circle 2026-27: "Illustrating your Science" pre-workshop form.
// One Cloudflare Worker + one D1 database. No sign-in for students.
// Facilitator view: /admin?key=ADMIN_KEY  (CSV: /admin.csv?key=ADMIN_KEY)

const GROUPS = [
  "Advanced Science Circle",
  "Project Student (Pune)",
  "Project Student (Outstation)",
];
const FORMATS = [
  "Poster", "Infographic", "Comic strip / story", "Diagram / schematic",
  "Graphical abstract", "Slides", "Animation / GIF / video",
  "3D model / physical model", "Hand-drawn sketch", "Other",
];
const TOOLS = [
  "Paper & pencil / pens", "Canva", "PowerPoint / Google Slides", "BioRender",
  "MolDraw", "Inkscape / Illustrator", "Tablet app (Procreate, Sketchbook…)",
  "Blender / 3D software", "Not sure yet",
];
const AUDIENCES = [
  "Classmates / other students", "Judges at National Science Day",
  "General public / family", "Younger school children", "Scientists in my field",
];

const LIMITS = { short: 200, long: 2000, sketch: 1_400_000 };

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const path = url.pathname;

    try {
      if (request.method === "GET" && (path === "/" || path === "/index.html")) {
        return html(formPage());
      }
      if (request.method === "POST" && path === "/api/submit") {
        return await submit(request, env);
      }
      if (path.startsWith("/admin")) {
        if (!env.ADMIN_KEY || url.searchParams.get("key") !== env.ADMIN_KEY) {
          return new Response("Not found", { status: 404 });
        }
        if (path === "/admin") return await adminPage(env, url.searchParams.get("key"));
        if (path === "/admin.csv") return await adminCsv(env);
        const m = path.match(/^\/admin\/sketch\/(\d+)$/);
        if (m) return await sketch(env, Number(m[1]));
      }
      return new Response("Not found", { status: 404 });
    } catch (err) {
      console.error(err);
      return json({ ok: false, error: "Something went wrong. Please try again." }, 500);
    }
  },
};

// ---------- submit ----------
async function submit(request, env) {
  const len = Number(request.headers.get("content-length") || 0);
  if (len > 2_000_000) return json({ ok: false, error: "Submission too large." }, 413);

  let b;
  try { b = await request.json(); } catch { return json({ ok: false, error: "Bad request." }, 400); }
  if (b.website) return json({ ok: true }); // honeypot: bots fill it, people don't see it

  const s = (v, max) => (typeof v === "string" ? v.trim().slice(0, max) : "");
  const list = (v, allowed) =>
    (Array.isArray(v) ? v : []).filter((x) => allowed.includes(x)).join("; ");

  const row = {
    name: s(b.name, LIMITS.short),
    grp: GROUPS.includes(b.grp) ? b.grp : "",
    school: s(b.school, LIMITS.short),
    email: s(b.email, LIMITS.short),
    team: s(b.team, LIMITS.long),
    title: s(b.title, LIMITS.short),
    summary: s(b.summary, LIMITS.long),
    key_idea: s(b.key_idea, LIMITS.long),
    audience: list(b.audience, AUDIENCES),
    formats: list(b.formats, FORMATS),
    plan: s(b.plan, LIMITS.long),
    tools: list(b.tools, TOOLS),
    comfort: Math.min(5, Math.max(1, Number(b.comfort) || 3)),
    challenge: s(b.challenge, LIMITS.long),
    sketch_link: s(b.sketch_link, 500),
    sketch: "",
  };
  if (typeof b.sketch === "string" && b.sketch.startsWith("data:image/") && b.sketch.length <= LIMITS.sketch) {
    row.sketch = b.sketch;
  }
  if (row.sketch_link && !/^https?:\/\//i.test(row.sketch_link)) row.sketch_link = "";

  const missing = ["name", "grp", "title", "summary", "key_idea", "plan"].filter((k) => !row[k]);
  if (missing.length) return json({ ok: false, error: "Please fill in all required fields." }, 400);

  const cols = Object.keys(row);
  const res = await env.DB.prepare(
    "INSERT INTO submissions (" + cols.join(",") + ") VALUES (" + cols.map(() => "?").join(",") + ")"
  ).bind(...cols.map((c) => row[c])).run();

  return json({ ok: true, id: res.meta.last_row_id });
}

// ---------- admin ----------
const FIELDS = [
  ["id", "#"], ["created_at", "Submitted (UTC)"], ["name", "Name"], ["grp", "Group"],
  ["school", "School / class"], ["email", "Email"], ["team", "Team members"],
  ["title", "Project title"], ["summary", "Project in 2–3 sentences"],
  ["key_idea", "One key idea"], ["audience", "Audience"], ["formats", "Formats"],
  ["plan", "Illustration plan"], ["tools", "Tools"], ["comfort", "Drawing comfort (1–5)"],
  ["challenge", "Question / challenge"], ["sketch_link", "Sketch link"],
];

async function rows(env) {
  const { results } = await env.DB.prepare(
    "SELECT " + FIELDS.map((f) => f[0]).join(",") + ", (sketch IS NOT NULL AND sketch <> '') AS has_sketch FROM submissions ORDER BY id DESC"
  ).all();
  return results;
}

async function adminCsv(env) {
  const r = await rows(env);
  const esc = (v) => '"' + String(v ?? "").replace(/"/g, '""') + '"';
  const lines = [FIELDS.map((f) => esc(f[1])).join(",")];
  for (const x of r) lines.push(FIELDS.map((f) => esc(x[f[0]])).join(","));
  return new Response("﻿" + lines.join("\r\n"), {
    headers: {
      "content-type": "text/csv; charset=utf-8",
      "content-disposition": 'attachment; filename="lgip-illustration-plans.csv"',
    },
  });
}

async function sketch(env, id) {
  const r = await env.DB.prepare("SELECT sketch FROM submissions WHERE id = ?").bind(id).first();
  if (!r || !r.sketch) return new Response("No sketch", { status: 404 });
  const m = r.sketch.match(/^data:(image\/[a-z+.-]+);base64,(.*)$/);
  if (!m) return new Response("Bad image", { status: 500 });
  const bin = Uint8Array.from(atob(m[2]), (c) => c.charCodeAt(0));
  return new Response(bin, { headers: { "content-type": m[1], "cache-control": "private, max-age=3600" } });
}

async function adminPage(env, key) {
  const r = await rows(env);
  const k = encodeURIComponent(key);
  const counts = GROUPS.map((g) => [g, r.filter((x) => x.grp === g).length]);
  const cards = r.map((x) => `
    <article class="card">
      <header>
        <div><h3>${e(x.title)}</h3>
        <p class="meta">#${x.id} · <b>${e(x.name)}</b> · ${e(x.grp)}${x.school ? " · " + e(x.school) : ""} · ${e(x.created_at)} UTC</p></div>
        <span class="pill">Comfort ${x.comfort}/5</span>
      </header>
      ${dl([
        ["Team", x.team], ["Email", x.email], ["Project", x.summary], ["Key idea", x.key_idea],
        ["Audience", x.audience], ["Formats", x.formats], ["Plan", x.plan], ["Tools", x.tools],
        ["Question / challenge", x.challenge],
      ])}
      ${x.sketch_link ? `<p><a href="${e(x.sketch_link)}" target="_blank" rel="noopener">Open sketch link ↗</a></p>` : ""}
      ${x.has_sketch ? `<a href="/admin/sketch/${x.id}?key=${k}" target="_blank"><img loading="lazy" src="/admin/sketch/${x.id}?key=${k}" alt="Sketch from ${e(x.name)}"></a>` : ""}
    </article>`).join("");

  return html(`<!doctype html><html lang="en"><head>${head("Responses · Illustrating your Science")}
  <meta name="robots" content="noindex"></head><body><main class="wide">
  <h1>Responses <span class="muted">(${r.length} of 55)</span></h1>
  <p class="stats">${counts.map(([g, n]) => `<span class="pill">${e(g)}: <b>${n}</b></span>`).join(" ")}</p>
  <p><a class="btn" href="/admin.csv?key=${k}">Download CSV</a>
     <input id="q" type="search" placeholder="Filter by name, title, tool…" oninput="f(this.value)"></p>
  <section id="list">${cards || "<p class='muted'>No submissions yet.</p>"}</section>
  </main><script>
  function f(q){q=q.toLowerCase();document.querySelectorAll('.card').forEach(function(c){c.style.display=c.textContent.toLowerCase().indexOf(q)>-1?'':'none'})}
  </script></body></html>`);
}

function dl(pairs) {
  return "<dl>" + pairs.filter((p) => p[1]).map((p) =>
    `<dt>${e(p[0])}</dt><dd>${e(p[1]).replace(/\n/g, "<br>")}</dd>`).join("") + "</dl>";
}

// ---------- student form ----------
function checks(name, items) {
  return `<div class="chips">${items.map((it) =>
    `<label class="chip"><input type="checkbox" name="${name}" value="${e(it)}"><span>${e(it)}</span></label>`).join("")}</div>`;
}

function formPage() {
  return `<!doctype html><html lang="en"><head>${head("Illustrating your Science · Plan your illustration")}</head><body>
<main>
  <header class="hero">
    <p class="eyebrow">Lodha Genius Programme with IISER Pune · Advanced Science Circle 2026–27</p>
    <h1>Illustrating your Science</h1>
    <p class="lead">How to present your project ideas creatively</p>
    <ul class="when">
      <li><b>Sat 19 &amp; Sun 20 December 2026</b></li>
      <li>4:30 – 6:30 pm IST · Online (Zoom)</li>
    </ul>
    <p>Before the workshop, tell us about your project and how you would like to illustrate it.
      There are no wrong answers. Rough ideas are perfect: we will build on them together in the sessions.
      It takes about 10 minutes. Please submit by <b>Thursday 17 December</b>.</p>
  </header>

  <form id="f" novalidate>
    <fieldset><legend>About you</legend>
      <label>Full name <em>*</em><input name="name" required maxlength="200" autocomplete="name"></label>
      <div class="field"><span class="lbl">Your group <em>*</em></span>
        <div class="chips">${GROUPS.map((g) =>
          `<label class="chip"><input type="radio" name="grp" value="${e(g)}" required><span>${e(g)}</span></label>`).join("")}</div>
      </div>
      <div class="row">
        <label>School and class<input name="school" maxlength="200" placeholder="e.g. ABC School, Class 11"></label>
        <label>Email <span class="opt">(optional)</span><input name="email" type="email" maxlength="200" autocomplete="email"></label>
      </div>
      <label>Team members <span class="opt">(if it is a group project)</span>
        <input name="team" maxlength="500" placeholder="Names of your teammates"></label>
    </fieldset>

    <fieldset><legend>Your project</legend>
      <label>Project title (a working title is fine) <em>*</em><input name="title" required maxlength="200"></label>
      <label>Explain your project in 2–3 sentences, as if to a friend <em>*</em>
        <textarea name="summary" required maxlength="2000" rows="4" placeholder="What question are you asking? What are you doing to answer it?"></textarea></label>
      <label>If people remember only ONE thing from your illustration, what should it be? <em>*</em>
        <textarea name="key_idea" required maxlength="2000" rows="2"></textarea></label>
      <div class="field"><span class="lbl">Who is it for?</span>${checks("audience", AUDIENCES)}</div>
    </fieldset>

    <fieldset><legend>Your illustration plan</legend>
      <div class="field"><span class="lbl">What would you like to make? Pick any.</span>${checks("formats", FORMATS)}</div>
      <label>Describe what you plan to draw <em>*</em>
        <textarea name="plan" required maxlength="2000" rows="5" placeholder="What is the main picture? What objects, steps, or data will it show? Where should the viewer look first?"></textarea></label>
      <div class="field"><span class="lbl">Which tools do you plan to use?</span>${checks("tools", TOOLS)}</div>
      <div class="field"><span class="lbl">How comfortable are you with drawing or designing?</span>
        <div class="scale">${[1, 2, 3, 4, 5].map((n) =>
          `<label class="chip"><input type="radio" name="comfort" value="${n}"${n === 3 ? " checked" : ""}><span>${n}</span></label>`).join("")}</div>
        <div class="scale-lbl"><span>Just starting</span><span>Very confident</span></div>
      </div>
      <label>What would you most like help with, or what is your biggest question?
        <textarea name="challenge" maxlength="2000" rows="3"></textarea></label>
    </fieldset>

    <fieldset><legend>Rough sketch <span class="opt">(optional, but very welcome)</span></legend>
      <p class="hint">A phone photo of a pencil sketch is perfect. Or paste a link (Google Drive, Canva, etc., shared as “anyone with the link”).</p>
      <label class="drop" id="drop"><input type="file" id="file" accept="image/*">
        <span id="droptext">Tap to add a photo of your sketch</span>
        <img id="preview" alt="" hidden></label>
      <label>Or a link to your sketch<input name="sketch_link" type="url" maxlength="500" placeholder="https://"></label>
    </fieldset>

    <input name="website" class="hp" tabindex="-1" autocomplete="off" aria-hidden="true">
    <p id="err" class="err" role="alert" hidden></p>
    <button id="btn" type="submit">Submit my plan</button>
  </form>

  <section id="done" hidden>
    <h2>Thank you! 🎨</h2>
    <p>Your plan has been received. See you on 19 December. Keep your sketch, pencils and colours handy for the session.</p>
    <p><a href="/">Submit another response</a> (for example, for a teammate)</p>
  </section>
  <footer>Facilitator: Rafeeque Mavoor · Questions? Ask your LGIP coordinator.</footer>
</main>
<script>
(function(){
  var form=document.getElementById('f'), file=document.getElementById('file'),
      prev=document.getElementById('preview'), dt=document.getElementById('droptext'),
      err=document.getElementById('err'), btn=document.getElementById('btn'), sketch='';

  file.addEventListener('change', function(){
    var fl=file.files[0]; if(!fl) return;
    dt.textContent='Processing…';
    var img=new Image(), r=new FileReader();
    r.onload=function(){ img.src=r.result; };
    img.onload=function(){
      var max=1400, w=img.width, h=img.height, s=Math.min(1, max/Math.max(w,h));
      var c=document.createElement('canvas'); c.width=Math.round(w*s); c.height=Math.round(h*s);
      var x=c.getContext('2d'); x.fillStyle='#fff'; x.fillRect(0,0,c.width,c.height); x.drawImage(img,0,0,c.width,c.height);
      var q=0.8; sketch=c.toDataURL('image/jpeg',q);
      while(sketch.length>1300000 && q>0.3){ q-=0.1; sketch=c.toDataURL('image/jpeg',q); }
      prev.src=sketch; prev.hidden=false; dt.textContent='Tap to change the photo';
    };
    img.onerror=function(){ dt.textContent='Could not read that image. Try a JPG or PNG.'; sketch=''; };
    r.readAsDataURL(fl);
  });

  function vals(n){ return Array.prototype.map.call(form.querySelectorAll('input[name="'+n+'"]:checked'), function(i){return i.value;}); }

  form.addEventListener('submit', function(ev){
    ev.preventDefault(); err.hidden=true;
    var fd=new FormData(form), b={};
    ['name','grp','school','email','team','title','summary','key_idea','plan','comfort','challenge','sketch_link','website']
      .forEach(function(k){ b[k]=(fd.get(k)||'').toString(); });
    b.audience=vals('audience'); b.formats=vals('formats'); b.tools=vals('tools'); b.sketch=sketch;
    var miss=[];
    if(!b.name.trim()) miss.push('name'); if(!b.grp) miss.push('group');
    if(!b.title.trim()) miss.push('project title'); if(!b.summary.trim()) miss.push('project summary');
    if(!b.key_idea.trim()) miss.push('key idea'); if(!b.plan.trim()) miss.push('illustration plan');
    if(miss.length){ err.textContent='Please fill in: '+miss.join(', ')+'.'; err.hidden=false; return; }
    btn.disabled=true; btn.textContent='Sending…';
    fetch('/api/submit',{method:'POST',headers:{'content-type':'application/json'},body:JSON.stringify(b)})
      .then(function(r){ return r.json(); })
      .then(function(j){
        if(!j.ok) throw new Error(j.error||'Failed');
        form.hidden=true; document.getElementById('done').hidden=false; window.scrollTo(0,0);
      })
      .catch(function(e){ err.textContent=e.message||'Could not send. Check your connection and try again.'; err.hidden=false; })
      .then(function(){ btn.disabled=false; btn.textContent='Submit my plan'; });
  });
})();
</script>
</body></html>`;
}

// ---------- shared ----------
function head(title) {
  return `<meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>${e(title)}</title>
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>🎨</text></svg>">
<style>
:root{--ink:#1d2433;--muted:#667085;--line:#e4e7ec;--bg:#f7f6f2;--card:#fff;--accent:#e4572e;--accent2:#2a6f97;--soft:#fdf0eb}
*{box-sizing:border-box}
body{margin:0;font:16px/1.55 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--ink);background:var(--bg)}
main{max-width:720px;margin:0 auto;padding:24px 16px 48px}
main.wide{max-width:1100px}
.hero{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:24px;margin-bottom:20px;border-top:6px solid var(--accent)}
.eyebrow{margin:0;color:var(--accent2);font-size:13px;font-weight:600;letter-spacing:.02em}
h1{margin:6px 0 2px;font-size:30px;line-height:1.2}
.lead{margin:0 0 12px;color:var(--muted);font-size:18px}
.when{list-style:none;padding:12px 14px;margin:0 0 12px;background:var(--soft);border-radius:10px}
fieldset{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:20px;margin:0 0 16px}
legend{font-weight:700;font-size:18px;padding:0 6px}
label,.field{display:block;margin:0 0 16px;font-weight:600}
.lbl{display:block;margin-bottom:8px}
em{color:var(--accent);font-style:normal}
.opt,.hint,.muted{color:var(--muted);font-weight:400}
.hint{margin:0 0 12px;font-size:14px}
input[type=text],input:not([type]),input[type=email],input[type=url],input[type=search],textarea{
  display:block;width:100%;margin-top:6px;padding:10px 12px;font:inherit;font-weight:400;color:inherit;
  border:1px solid #cfd4dc;border-radius:10px;background:#fff}
input:focus,textarea:focus{outline:2px solid var(--accent2);outline-offset:1px;border-color:transparent}
.row{display:grid;grid-template-columns:1fr 1fr;gap:12px}
@media (max-width:560px){.row{grid-template-columns:1fr}h1{font-size:26px}}
.chips,.scale{display:flex;flex-wrap:wrap;gap:8px}
.chip{margin:0;font-weight:400;cursor:pointer}
.chip input{position:absolute;opacity:0;pointer-events:none}
.chip span{display:inline-block;padding:7px 12px;border:1px solid #cfd4dc;border-radius:999px;background:#fff;user-select:none}
.chip input:checked+span{background:var(--accent2);border-color:var(--accent2);color:#fff}
.chip input:focus-visible+span{outline:2px solid var(--accent);outline-offset:2px}
.scale .chip span{width:44px;text-align:center}
.scale-lbl{display:flex;justify-content:space-between;max-width:252px;font-size:13px;color:var(--muted);font-weight:400;margin-top:4px}
.drop{border:2px dashed #cfd4dc;border-radius:12px;padding:20px;text-align:center;font-weight:400;color:var(--muted);cursor:pointer}
.drop input{display:none}
.drop img{display:block;max-width:100%;max-height:320px;margin:12px auto 0;border-radius:8px}
.hp{position:absolute;left:-9999px}
button,.btn{display:inline-block;background:var(--accent);color:#fff;border:0;border-radius:12px;padding:14px 22px;font:inherit;font-weight:700;cursor:pointer;text-decoration:none}
button{width:100%;font-size:17px}
button:disabled{opacity:.6;cursor:wait}
.err{background:#fef3f2;color:#b42318;border:1px solid #fecdca;padding:10px 12px;border-radius:10px}
#done{background:var(--card);border:1px solid var(--line);border-radius:16px;padding:24px}
footer{margin-top:24px;text-align:center;color:var(--muted);font-size:14px}
.stats{display:flex;flex-wrap:wrap;gap:8px}
.pill{display:inline-block;background:var(--soft);border-radius:999px;padding:4px 10px;font-size:14px;white-space:nowrap}
#q{display:inline-block;width:auto;min-width:260px;margin-left:8px;vertical-align:middle}
.card{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:18px;margin:14px 0}
.card header{display:flex;justify-content:space-between;gap:12px;align-items:flex-start}
.card h3{margin:0;font-size:19px}
.meta{margin:2px 0 0;color:var(--muted);font-size:14px}
dl{display:grid;grid-template-columns:170px 1fr;gap:6px 14px;margin:12px 0}
dt{color:var(--muted);font-size:14px}dd{margin:0}
@media (max-width:640px){dl{grid-template-columns:1fr}dt{margin-top:6px}}
.card img{max-width:320px;max-height:320px;border-radius:8px;border:1px solid var(--line)}
</style>`;
}

function e(s) {
  return String(s ?? "").replace(/[&<>"']/g, (c) =>
    ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]);
}
function html(body) {
  return new Response(body, {
    headers: { "content-type": "text/html; charset=utf-8", "x-content-type-options": "nosniff", "referrer-policy": "no-referrer" },
  });
}
function json(obj, status = 200) {
  return new Response(JSON.stringify(obj), { status, headers: { "content-type": "application/json" } });
}
