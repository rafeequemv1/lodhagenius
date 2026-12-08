// LGIP Advanced Science Circle 2026-27: "Illustrating your Science" workshop app.
// One Cloudflare Worker + one D1 database. No sign-in.
//   /            student page: "Share your plan" tab + "Everyone's plans" tab (comments & replies)
//   /?key=KEY    opens the same page in facilitator mode (badge on comments, delete, CSV)

const GROUPS = ["Advanced Science Circle", "Project (Pune)", "Project (Outstation)"];
const FORMATS = ["Poster", "Comic", "Infographic", "Diagram", "Slides", "Animation / video", "3D model", "Not sure yet"];
const MAX_SKETCH = 1_400_000;

export default {
  async fetch(request, env) {
    const url = new URL(request.url);
    const p = url.pathname;
    const m = request.method;
    try {
      if (m === "GET" && (p === "/" || p === "/index.html")) return page();
      if (m === "GET" && p === "/api/submissions") return listSubmissions(env);
      let r;
      if (m === "GET" && (r = p.match(/^\/api\/submissions\/(\d+)$/))) return getSubmission(env, +r[1]);
      if (m === "GET" && (r = p.match(/^\/img\/(\d+)$/))) return sketch(env, +r[1]);
      if (m === "POST" && p === "/api/submit") return submit(request, env);
      if (m === "POST" && p === "/api/comments") return addComment(request, env);

      // facilitator-only
      const isAdmin = env.ADMIN_KEY && (url.searchParams.get("key") || request.headers.get("x-key")) === env.ADMIN_KEY;
      if (m === "GET" && p === "/api/check") return json({ ok: isAdmin });
      if (!isAdmin) return new Response("Not found", { status: 404 });
      if (m === "GET" && p === "/admin.csv") return csv(env);
      if (m === "DELETE" && (r = p.match(/^\/api\/comments\/(\d+)$/))) {
        await env.DB.prepare("DELETE FROM comments WHERE id = ?1 OR parent_id = ?1").bind(+r[1]).run();
        return json({ ok: true });
      }
      if (m === "DELETE" && (r = p.match(/^\/api\/submissions\/(\d+)$/))) {
        await env.DB.batch([
          env.DB.prepare("DELETE FROM comments WHERE submission_id = ?").bind(+r[1]),
          env.DB.prepare("DELETE FROM submissions WHERE id = ?").bind(+r[1]),
        ]);
        return json({ ok: true });
      }
      return new Response("Not found", { status: 404 });
    } catch (err) {
      console.error(err);
      return json({ ok: false, error: "Something went wrong. Please try again." }, 500);
    }
  },
};

const str = (v, max) => (typeof v === "string" ? v.trim().slice(0, max) : "");

async function readJson(request, maxBytes) {
  if (Number(request.headers.get("content-length") || 0) > maxBytes) return null;
  try { return await request.json(); } catch { return null; }
}

async function submit(request, env) {
  const b = await readJson(request, 2_000_000);
  if (!b) return json({ ok: false, error: "Could not read your submission." }, 400);
  if (b.website) return json({ ok: true, id: 0 }); // honeypot
  const row = {
    name: str(b.name, 100),
    grp: GROUPS.includes(b.grp) ? b.grp : "",
    title: str(b.title, 200),
    summary: str(b.summary, 1500),
    formats: (Array.isArray(b.formats) ? b.formats : []).filter((x) => FORMATS.includes(x)).join(", "),
    plan: str(b.plan, 2000),
    question: str(b.question, 1000),
    sketch: typeof b.sketch === "string" && b.sketch.startsWith("data:image/") && b.sketch.length <= MAX_SKETCH ? b.sketch : "",
  };
  if (!row.name || !row.grp || !row.title || !row.summary || !row.plan)
    return json({ ok: false, error: "Please fill in the required fields." }, 400);
  const cols = Object.keys(row);
  const res = await env.DB.prepare(
    `INSERT INTO submissions (${cols.join(",")}) VALUES (${cols.map(() => "?").join(",")})`
  ).bind(...cols.map((c) => row[c])).run();
  return json({ ok: true, id: res.meta.last_row_id });
}

async function listSubmissions(env) {
  const { results } = await env.DB.prepare(
    `SELECT s.id, s.created_at, s.name, s.grp, s.title, s.summary, s.formats,
            (s.sketch IS NOT NULL AND s.sketch <> '') AS has_sketch,
            (SELECT COUNT(*) FROM comments c WHERE c.submission_id = s.id) AS comments
       FROM submissions s ORDER BY s.id DESC`
  ).all();
  return json({ ok: true, items: results });
}

async function getSubmission(env, id) {
  const s = await env.DB.prepare(
    `SELECT id, created_at, name, grp, title, summary, formats, plan, question,
            (sketch IS NOT NULL AND sketch <> '') AS has_sketch FROM submissions WHERE id = ?`
  ).bind(id).first();
  if (!s) return json({ ok: false, error: "Not found" }, 404);
  const { results } = await env.DB.prepare(
    "SELECT id, created_at, parent_id, name, body, is_facilitator FROM comments WHERE submission_id = ? ORDER BY id"
  ).bind(id).all();
  return json({ ok: true, item: s, comments: results });
}

async function addComment(request, env) {
  const b = await readJson(request, 20_000);
  if (!b) return json({ ok: false, error: "Could not read your comment." }, 400);
  if (b.website) return json({ ok: true });
  const sid = Number(b.submission_id);
  const name = str(b.name, 80);
  const body = str(b.body, 1500);
  if (!sid || !name || !body) return json({ ok: false, error: "Please add your name and a comment." }, 400);
  if (!(await env.DB.prepare("SELECT 1 FROM submissions WHERE id = ?").bind(sid).first()))
    return json({ ok: false, error: "That plan no longer exists." }, 404);
  let parent = null;
  if (b.parent_id) {
    // replies are one level deep: a reply to a reply attaches to the top comment
    const pc = await env.DB.prepare("SELECT id, parent_id FROM comments WHERE id = ? AND submission_id = ?")
      .bind(Number(b.parent_id), sid).first();
    if (pc) parent = pc.parent_id || pc.id;
  }
  const fac = env.ADMIN_KEY && b.key === env.ADMIN_KEY ? 1 : 0;
  await env.DB.prepare(
    "INSERT INTO comments (submission_id, parent_id, name, body, is_facilitator) VALUES (?, ?, ?, ?, ?)"
  ).bind(sid, parent, name, body, fac).run();
  return json({ ok: true });
}

async function sketch(env, id) {
  const r = await env.DB.prepare("SELECT sketch FROM submissions WHERE id = ?").bind(id).first();
  const m = r && r.sketch && r.sketch.match(/^data:(image\/[a-z+.-]+);base64,(.*)$/);
  if (!m) return new Response("No sketch", { status: 404 });
  const bin = Uint8Array.from(atob(m[2]), (c) => c.charCodeAt(0));
  return new Response(bin, { headers: { "content-type": m[1], "cache-control": "public, max-age=86400" } });
}

async function csv(env) {
  const { results } = await env.DB.prepare(
    `SELECT s.id, s.created_at, s.name, s.grp, s.title, s.summary, s.formats, s.plan, s.question,
            (s.sketch IS NOT NULL AND s.sketch <> '') AS has_sketch,
            (SELECT COUNT(*) FROM comments c WHERE c.submission_id = s.id) AS comments
       FROM submissions s ORDER BY s.id`
  ).all();
  const head = ["#", "Submitted (UTC)", "Name", "Group", "Project title", "About the project",
    "Formats", "Illustration idea", "Question", "Has sketch", "Comments"];
  const keys = ["id", "created_at", "name", "grp", "title", "summary", "formats", "plan", "question", "has_sketch", "comments"];
  const q = (v) => '"' + String(v ?? "").replace(/"/g, '""') + '"';
  const lines = [head.map(q).join(","), ...results.map((r) => keys.map((k) => q(r[k])).join(","))];
  return new Response("\ufeff" + lines.join("\r\n"), {
    headers: {
      "content-type": "text/csv; charset=utf-8",
      "content-disposition": 'attachment; filename="lgip-illustration-plans.csv"',
    },
  });
}

function json(obj, status = 200) {
  return new Response(JSON.stringify(obj), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
}

function page() {
  const html = PAGE
    .replace("__GROUPS__", JSON.stringify(GROUPS))
    .replace("__FORMATS__", JSON.stringify(FORMATS));
  return new Response(html, {
    headers: {
      "content-type": "text/html; charset=utf-8",
      "x-content-type-options": "nosniff",
      "referrer-policy": "no-referrer",
      "x-robots-tag": "noindex",
    },
  });
}

// The page below is plain HTML/CSS/JS (no template substitutions except the two markers above).
const PAGE = `<!doctype html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex">
<title>Illustrating your Science · LGIP workshop</title>
<link rel="icon" href="data:image/svg+xml,<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 100 100'><text y='.9em' font-size='90'>🎨</text></svg>">
<style>
:root{--ink:#1f2430;--muted:#6b7280;--line:#e5e7eb;--bg:#faf8f4;--card:#fff;--accent:#e4572e;--blue:#2563eb;--soft:#fff1ec;--chip:#f3f4f6}
*{box-sizing:border-box}
body{margin:0;font:16px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--ink);background:var(--bg)}
.wrap{max-width:760px;margin:0 auto;padding:0 16px 56px}
.top{background:var(--card);border-bottom:1px solid var(--line);position:sticky;top:0;z-index:5}
.top .wrap{padding-bottom:0}
.brand{display:flex;align-items:center;gap:10px;padding:14px 0 6px}
.brand b{font-size:18px}
.brand small{display:block;color:var(--muted);font-size:13px}
.logo{font-size:28px}
.tabs{display:flex;gap:4px}
.tabs a{flex:1;text-align:center;padding:12px 8px;color:var(--muted);text-decoration:none;font-weight:600;border-bottom:3px solid transparent}
.tabs a.on{color:var(--ink);border-color:var(--accent)}
.fac{display:none;margin-left:auto;background:#ecfdf5;color:#047857;border-radius:999px;padding:3px 10px;font-size:12px;font-weight:600}
.is-fac .fac{display:inline-block}
section{display:none;padding-top:20px}
section.on{display:block}
.intro{background:var(--soft);border-radius:14px;padding:16px 18px;margin-bottom:18px}
.intro p{margin:4px 0}
.box{background:var(--card);border:1px solid var(--line);border-radius:14px;padding:18px;margin-bottom:14px}
.q{margin:0 0 18px}
.q:last-child{margin-bottom:0}
.q>label,.q>.lbl{display:block;font-weight:600;margin-bottom:6px}
.q .help{display:block;color:var(--muted);font-size:14px;font-weight:400;margin-top:-2px;margin-bottom:6px}
.num{display:inline-grid;place-items:center;width:22px;height:22px;border-radius:50%;background:var(--accent);color:#fff;font-size:12px;margin-right:6px;vertical-align:1px}
.opt{color:var(--muted);font-weight:400;font-size:14px}
input[type=text],textarea{width:100%;padding:11px 12px;font:inherit;color:inherit;border:1px solid #d1d5db;border-radius:10px;background:#fff}
textarea{resize:vertical;min-height:84px}
input:focus,textarea:focus{outline:2px solid var(--blue);outline-offset:0;border-color:transparent}
.chips{display:flex;flex-wrap:wrap;gap:8px}
.chip{position:relative;cursor:pointer}
.chip input{position:absolute;opacity:0;pointer-events:none}
.chip span{display:inline-block;padding:8px 14px;border:1px solid #d1d5db;border-radius:999px;background:#fff;user-select:none}
.chip input:checked+span{background:var(--ink);border-color:var(--ink);color:#fff}
.chip input:focus-visible+span{outline:2px solid var(--blue);outline-offset:2px}
.drop{display:block;border:2px dashed #d1d5db;border-radius:12px;padding:18px;text-align:center;color:var(--muted);cursor:pointer;background:#fff}
.drop input{display:none}
.drop img{display:block;max-width:100%;max-height:300px;margin:10px auto 0;border-radius:8px}
.hp{position:absolute;left:-9999px}
.btn{display:inline-block;background:var(--accent);color:#fff;border:0;border-radius:12px;padding:13px 20px;font:inherit;font-weight:700;cursor:pointer;text-decoration:none}
.btn.wide{width:100%;font-size:17px}
.btn.ghost{background:#fff;color:var(--ink);border:1px solid #d1d5db}
.btn.small{padding:8px 14px;font-size:14px}
.btn:disabled{opacity:.6;cursor:wait}
.err{background:#fef2f2;color:#b91c1c;border-radius:10px;padding:10px 12px;margin:0 0 12px}
.done{text-align:center;padding:28px 18px}
.done h2{margin:0 0 6px}
.done .row{display:flex;gap:10px;justify-content:center;flex-wrap:wrap;margin-top:16px}
.bar{display:flex;gap:8px;flex-wrap:wrap;align-items:center;margin-bottom:14px}
.bar input{flex:1;min-width:180px}
.count{color:var(--muted);font-size:14px;margin:0 0 10px}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(220px,1fr));gap:14px}
.card{display:flex;flex-direction:column;background:var(--card);border:1px solid var(--line);border-radius:14px;overflow:hidden;text-decoration:none;color:inherit;transition:transform .1s,box-shadow .1s}
.card:hover{transform:translateY(-2px);box-shadow:0 6px 18px rgba(0,0,0,.07)}
.thumb{aspect-ratio:4/3;background:#f3f4f6 center/cover no-repeat;display:grid;place-items:center;font-size:40px;color:#c4c8cf}
.card .in{padding:12px 14px 14px;display:flex;flex-direction:column;gap:4px;flex:1}
.card h3{margin:0;font-size:16px;line-height:1.3}
.who{color:var(--muted);font-size:13px}
.foot{margin-top:auto;padding-top:6px;display:flex;justify-content:space-between;color:var(--muted);font-size:13px}
.tag{display:inline-block;background:var(--chip);border-radius:999px;padding:2px 9px;font-size:12px;margin:0 4px 4px 0}
.empty{text-align:center;color:var(--muted);padding:40px 10px}
.back{display:inline-block;margin-bottom:12px;color:var(--muted);text-decoration:none;font-weight:600}
.detail h2{margin:0 0 4px;font-size:24px;line-height:1.25}
.detail .big{display:block;width:100%;max-height:520px;object-fit:contain;background:#f3f4f6;border-radius:12px;margin:14px 0}
.detail h4{margin:16px 0 4px;font-size:13px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted)}
.detail p{margin:0;white-space:pre-wrap}
.cm{border-top:1px solid var(--line);padding:12px 0}
.cm:first-child{border-top:0}
.cm .meta{font-size:14px}
.cm .meta b{margin-right:6px}
.cm .meta time{color:var(--muted);font-size:13px}
.badge{display:inline-block;background:#ecfdf5;color:#047857;border-radius:999px;padding:1px 8px;font-size:12px;font-weight:600;margin-right:6px}
.cm .body{white-space:pre-wrap;margin:3px 0 4px}
.cm .acts button{background:none;border:0;color:var(--blue);font:inherit;font-size:14px;font-weight:600;padding:0;margin-right:14px;cursor:pointer}
.cm .acts button.del{color:#b91c1c}
.replies{margin:8px 0 0 18px;padding-left:12px;border-left:2px solid var(--line)}
.replies .cm{padding:8px 0}
.cform{display:grid;gap:8px;margin-top:10px}
.cform .row{display:flex;gap:8px;align-items:center;flex-wrap:wrap}
.cform input{max-width:240px}
.cform textarea{min-height:64px}
footer{text-align:center;color:var(--muted);font-size:13px;margin-top:28px}
</style>
</head>
<body>
<div class="top"><div class="wrap">
  <div class="brand"><span class="logo">🎨</span><div><b>Illustrating your Science</b><small>LGIP with IISER Pune · Sat 19 &amp; Sun 20 Dec, 4:30–6:30 pm (Zoom)</small></div><span class="fac">Facilitator mode</span></div>
  <nav class="tabs"><a href="#share" id="t-share">✏️ Share your plan</a><a href="#plans" id="t-plans">🖼️ Everyone's plans</a></nav>
</div></div>

<div class="wrap">
<section id="v-share">
  <div class="intro">
    <p><b>Tell us what your project is about and how you'd like to draw it.</b></p>
    <p>Rough ideas are perfect. It takes about 5 minutes. Please share by <b>Thursday 17 December</b>.</p>
    <p class="opt">Your plan will be visible to everyone in the workshop, so we can all learn from each other.</p>
  </div>
  <form id="f" novalidate>
    <div class="box">
      <div class="q"><label for="name"><span class="num">1</span>Your name</label><input type="text" id="name" name="name" maxlength="100" autocomplete="name"></div>
      <div class="q"><span class="lbl"><span class="num">2</span>Your group</span><div class="chips" id="groups"></div></div>
    </div>
    <div class="box">
      <div class="q"><label for="title"><span class="num">3</span>Project title</label><span class="help">A working title is fine.</span><input type="text" id="title" name="title" maxlength="200"></div>
      <div class="q"><label for="summary"><span class="num">4</span>What is your project about?</label><span class="help">One or two sentences, as if telling a friend.</span><textarea id="summary" name="summary" maxlength="1500"></textarea></div>
    </div>
    <div class="box">
      <div class="q"><span class="lbl"><span class="num">5</span>How would you like to show it? <span class="opt">(pick any)</span></span><div class="chips" id="formats"></div></div>
      <div class="q"><label for="plan"><span class="num">6</span>Describe your illustration idea</label><span class="help">What would people see? What is the main picture, and what should they notice first?</span><textarea id="plan" name="plan" maxlength="2000" rows="4"></textarea></div>
      <div class="q"><span class="lbl">Rough sketch <span class="opt">(optional)</span></span>
        <label class="drop"><input type="file" id="file" accept="image/*"><span id="droptext">📷 Add a photo of your sketch</span><img id="preview" alt="" hidden></label></div>
      <div class="q"><label for="question">Anything you'd like help with? <span class="opt">(optional)</span></label><textarea id="question" name="question" maxlength="1000" rows="2"></textarea></div>
    </div>
    <input name="website" class="hp" tabindex="-1" autocomplete="off" aria-hidden="true">
    <p id="err" class="err" role="alert" hidden></p>
    <button id="btn" class="btn wide" type="submit">Share my plan</button>
  </form>
  <div id="done" class="box done" hidden>
    <div style="font-size:44px">🎉</div>
    <h2>Thank you!</h2>
    <p>Your plan is shared. Have a look at what others are planning and leave them a kind, helpful comment.</p>
    <div class="row"><a class="btn" id="mine" href="#plans">See my plan</a><a class="btn ghost" href="#plans">Everyone's plans</a></div>
    <p style="margin-top:14px"><a href="#share" id="again">Share another plan</a></p>
  </div>
</section>

<section id="v-plans">
  <div class="bar">
    <input type="text" id="search" placeholder="Search by name, title or idea…">
    <a class="btn ghost small" id="csv" href="#" hidden>⬇ CSV</a>
  </div>
  <div class="chips" id="gfilter" style="margin-bottom:12px"></div>
  <p class="count" id="count"></p>
  <div class="grid" id="grid"></div>
  <div class="empty" id="empty" hidden>No plans yet. <a href="#share">Be the first to share yours!</a></div>
</section>

<section id="v-plan"><div id="plan-body"></div></section>

<footer>Facilitator: Rafeeque Mavoor · Questions? Ask your LGIP coordinator.</footer>
</div>

<script>
(function(){
var GROUPS=__GROUPS__, FORMATS=__FORMATS__;
var KEY=(function(){
  var u=new URL(location.href), k=u.searchParams.get('key');
  if(k){ localStorage.setItem('lgip-key',k); history.replaceState(null,'',location.pathname+location.hash); }
  return localStorage.getItem('lgip-key')||'';
})();
var IS_FAC=false;
var all=[], groupFilter='';

function $(id){ return document.getElementById(id); }
function el(tag, attrs, kids){
  var n=document.createElement(tag);
  if(attrs) for(var a in attrs){
    if(a==='text') n.textContent=attrs[a];
    else if(a==='on') for(var ev in attrs.on) n.addEventListener(ev, attrs.on[ev]);
    else if(attrs[a]!==null && attrs[a]!==undefined && attrs[a]!==false) n.setAttribute(a, attrs[a]);
  }
  (kids||[]).forEach(function(k){ if(k!==null && k!==undefined && k!==false) n.appendChild(typeof k==='string'?document.createTextNode(k):k); });
  return n;
}
function when(s){
  var d=new Date(s.replace(' ','T')+'Z');
  return d.toLocaleString([], {day:'numeric', month:'short', hour:'numeric', minute:'2-digit'});
}
function api(path, opts){
  opts=opts||{};
  opts.headers=Object.assign({'content-type':'application/json'}, KEY?{'x-key':KEY}:{}, opts.headers||{});
  return fetch(path, opts).then(function(r){ return r.json().catch(function(){ return {ok:false,error:'Network error'}; }); });
}

// facilitator check
var ready = KEY ? api('/api/check').then(function(j){ if(j.ok){ IS_FAC=true; document.body.classList.add('is-fac'); var c=$('csv'); c.hidden=false; c.href='/admin.csv?key='+encodeURIComponent(KEY); } }) : Promise.resolve();

// ---------- share form ----------
function chip(type, name, value){
  return el('label',{class:'chip'},[el('input',{type:type,name:name,value:value}), el('span',{text:value})]);
}
GROUPS.forEach(function(g){ $('groups').appendChild(chip('radio','grp',g)); });
FORMATS.forEach(function(f){ $('formats').appendChild(chip('checkbox','formats',f)); });
$('name').value=localStorage.getItem('lgip-name')||'';

var sketch='';
$('file').addEventListener('change', function(){
  var fl=this.files[0]; if(!fl) return;
  $('droptext').textContent='Processing…';
  var img=new Image(), r=new FileReader();
  r.onload=function(){ img.src=r.result; };
  img.onload=function(){
    var max=1400, s=Math.min(1, max/Math.max(img.width,img.height));
    var c=document.createElement('canvas'); c.width=Math.round(img.width*s); c.height=Math.round(img.height*s);
    var x=c.getContext('2d'); x.fillStyle='#fff'; x.fillRect(0,0,c.width,c.height); x.drawImage(img,0,0,c.width,c.height);
    var q=0.8; sketch=c.toDataURL('image/jpeg',q);
    while(sketch.length>1300000 && q>0.3){ q-=0.1; sketch=c.toDataURL('image/jpeg',q); }
    $('preview').src=sketch; $('preview').hidden=false; $('droptext').textContent='📷 Change photo';
  };
  img.onerror=function(){ $('droptext').textContent='Could not read that image. Try a JPG or PNG.'; sketch=''; };
  r.readAsDataURL(fl);
});

$('f').addEventListener('submit', function(ev){
  ev.preventDefault();
  var f=this, err=$('err'), btn=$('btn'); err.hidden=true;
  var g=f.querySelector('input[name=grp]:checked');
  var v=function(id){ return f.elements[id].value; };
  var b={ name:v('name'), grp:g?g.value:'', title:v('title'), summary:v('summary'), plan:v('plan'),
    question:v('question'), website:v('website'), sketch:sketch,
    formats:Array.prototype.map.call(f.querySelectorAll('input[name=formats]:checked'), function(i){ return i.value; }) };
  var miss=[];
  if(!b.name.trim()) miss.push('your name'); if(!b.grp) miss.push('your group');
  if(!b.title.trim()) miss.push('project title'); if(!b.summary.trim()) miss.push('what your project is about');
  if(!b.plan.trim()) miss.push('your illustration idea');
  if(miss.length){ err.textContent='Please add '+miss.join(', ')+'.'; err.hidden=false; err.scrollIntoView({block:'center'}); return; }
  btn.disabled=true; btn.textContent='Sharing…';
  api('/api/submit',{method:'POST', body:JSON.stringify(b)}).then(function(j){
    btn.disabled=false; btn.textContent='Share my plan';
    if(!j.ok){ err.textContent=j.error||'Could not send. Please try again.'; err.hidden=false; return; }
    localStorage.setItem('lgip-name', b.name.trim());
    f.hidden=true; $('done').hidden=false; $('mine').href='#p/'+j.id; window.scrollTo(0,0);
  });
});
$('again').addEventListener('click', function(){
  var f=$('f'); var n=$('name').value; f.reset(); $('name').value=n; sketch=''; $('preview').hidden=true;
  $('droptext').textContent='📷 Add a photo of your sketch'; f.hidden=false; $('done').hidden=true;
});

// ---------- everyone's plans ----------
['All'].concat(GROUPS).forEach(function(g){
  var c=el('label',{class:'chip'},[el('input',{type:'radio',name:'gf',value:g==='All'?'':g}), el('span',{text:g})]);
  $('gfilter').appendChild(c);
});
$('gfilter').querySelector('input').checked=true;
$('gfilter').addEventListener('change', function(e){ groupFilter=e.target.value; renderGrid(); });
$('search').addEventListener('input', renderGrid);

function loadPlans(){
  api('/api/submissions').then(function(j){ all=j.items||[]; renderGrid(); });
}
function renderGrid(){
  var q=$('search').value.toLowerCase().trim(), grid=$('grid'); grid.textContent='';
  var items=all.filter(function(s){
    if(groupFilter && s.grp!==groupFilter) return false;
    return !q || (s.name+' '+s.title+' '+s.summary+' '+(s.formats||'')).toLowerCase().indexOf(q)>-1;
  });
  $('count').textContent=items.length+(items.length===1?' plan':' plans')+(items.length!==all.length?' (of '+all.length+')':'');
  $('empty').hidden=all.length>0;
  items.forEach(function(s){
    var th=el('div',{class:'thumb'},[s.has_sketch?null:'🖍️']);
    if(s.has_sketch) th.style.backgroundImage='url(/img/'+s.id+')';
    grid.appendChild(el('a',{class:'card',href:'#p/'+s.id},[
      th,
      el('div',{class:'in'},[
        el('h3',{text:s.title}),
        el('div',{class:'who',text:s.name+' · '+s.grp}),
        el('div',{},(s.formats?s.formats.split(', '):[]).map(function(t){ return el('span',{class:'tag',text:t}); })),
        el('div',{class:'foot'},[el('span',{text:'💬 '+s.comments}), el('span',{text:when(s.created_at)})])
      ])
    ]));
  });
}

// ---------- one plan + comments ----------
function loadPlan(id){
  var box=$('plan-body'); box.textContent='Loading…';
  api('/api/submissions/'+id).then(function(j){
    box.textContent='';
    if(!j.ok){ box.appendChild(el('p',{},['This plan was not found. ', el('a',{href:'#plans',text:'Back to all plans'})])); return; }
    var s=j.item;
    var sec=function(label, text){ return text ? [el('h4',{text:label}), el('p',{text:text})] : []; };
    var d=el('div',{class:'box detail'},[
      el('h2',{text:s.title}),
      el('div',{class:'who',text:s.name+' · '+s.grp+' · '+when(s.created_at)}),
      s.has_sketch ? el('a',{href:'/img/'+s.id,target:'_blank'},[el('img',{class:'big',src:'/img/'+s.id,alt:'Sketch by '+s.name})]) : null
    ].concat(sec('About the project', s.summary), sec('How they want to show it', s.formats),
             sec('Illustration idea', s.plan), sec('Would like help with', s.question)));
    if(IS_FAC) d.appendChild(el('p',{style:'margin-top:16px'},[el('button',{class:'btn ghost small',on:{click:function(){
      if(confirm('Delete this plan and all its comments?')) api('/api/submissions/'+s.id,{method:'DELETE'}).then(function(){ location.hash='#plans'; });
    }}},['🗑 Delete plan'])]));

    var top=j.comments.filter(function(c){ return !c.parent_id; });
    var list=el('div',{});
    top.forEach(function(c){
      var replies=j.comments.filter(function(r){ return r.parent_id===c.id; });
      list.appendChild(comment(c, s.id, replies));
    });
    var cbox=el('div',{class:'box'},[
      el('h3',{style:'margin:0 0 6px',text:'💬 Comments ('+j.comments.length+')'}),
      top.length ? list : el('p',{class:'opt',text:'No comments yet. Be the first to give feedback!'}),
      commentForm(s.id, null, 'Write a kind, helpful comment…')
    ]);
    box.appendChild(el('a',{class:'back',href:'#plans',text:'← All plans'}));
    box.appendChild(d); box.appendChild(cbox);
  });
}
function comment(c, sid, replies){
  var replyHolder=el('div',{});
  var node=el('div',{class:'cm'},[
    el('div',{class:'meta'},[el('b',{text:c.name}), c.is_facilitator?el('span',{class:'badge',text:'Facilitator'}):null, el('time',{text:when(c.created_at)})]),
    el('div',{class:'body',text:c.body}),
    el('div',{class:'acts'},[
      el('button',{type:'button',on:{click:function(){
        if(replyHolder.firstChild){ replyHolder.textContent=''; return; }
        replyHolder.appendChild(commentForm(sid, c.parent_id||c.id, 'Reply to '+c.name+'…', true));
      }}},['Reply']),
      IS_FAC?el('button',{type:'button',class:'del',on:{click:function(){
        if(confirm('Delete this comment'+(replies&&replies.length?' and its replies':'')+'?')) api('/api/comments/'+c.id,{method:'DELETE'}).then(function(){ loadPlan(sid); });
      }}},['Delete']):null
    ]),
    replyHolder
  ]);
  if(replies && replies.length){
    var rl=el('div',{class:'replies'});
    replies.forEach(function(r){ rl.appendChild(comment(r, sid, null)); });
    node.appendChild(rl);
  }
  return node;
}
function commentForm(sid, parent, placeholder, focus){
  var name=el('input',{type:'text',placeholder:'Your name',maxlength:80});
  name.value=localStorage.getItem('lgip-name')||'';
  var body=el('textarea',{placeholder:placeholder,maxlength:1500});
  var err=el('p',{class:'err',hidden:true});
  var btn=el('button',{class:'btn small',type:'submit'},[parent?'Reply':'Post comment']);
  var f=el('form',{class:'cform'},[body, el('div',{class:'row'},[name, btn]), err]);
  f.addEventListener('submit', function(e){
    e.preventDefault(); err.hidden=true;
    if(!name.value.trim() || !body.value.trim()){ err.textContent='Please add your name and a comment.'; err.hidden=false; return; }
    btn.disabled=true;
    api('/api/comments',{method:'POST',body:JSON.stringify({submission_id:sid,parent_id:parent,name:name.value,body:body.value,key:KEY})}).then(function(j){
      btn.disabled=false;
      if(!j.ok){ err.textContent=j.error||'Could not post. Try again.'; err.hidden=false; return; }
      localStorage.setItem('lgip-name', name.value.trim());
      loadPlan(sid);
    });
  });
  if(focus) setTimeout(function(){ body.focus(); }, 0);
  return f;
}

// ---------- routing ----------
function route(){
  var h=location.hash||'#share', m=h.match(/^#p[/]([0-9]+)$/);
  var view = m ? 'plan' : (h==='#plans' ? 'plans' : 'share');
  ['share','plans','plan'].forEach(function(v){ $('v-'+v).classList.toggle('on', v===view); });
  $('t-share').classList.toggle('on', view==='share');
  $('t-plans').classList.toggle('on', view!=='share');
  if(view==='plans') loadPlans();
  if(view==='plan'){ loadPlan(m[1]); window.scrollTo(0,0); }
}
window.addEventListener('hashchange', route);
ready.then(route);
})();
</script>
</body>
</html>`;
