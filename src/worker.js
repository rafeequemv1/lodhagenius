// LGIP Advanced Science Circle 2026-27: "Illustrating your Science" workshop app.
// One Cloudflare Worker + one D1 database. No sign-in.
//   /            student page: "Share your plan" tab + "Everyone's plans" tab (comments & replies)
//   /?key=KEY    opens the same page in facilitator mode (badge on comments, delete, CSV)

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
      if (m === "GET" && p === "/api/names") return json({ ok: true, items: await studentNames(env) });
      let r;
      if (m === "GET" && (r = p.match(/^\/api\/submissions\/(\d+)$/))) return getSubmission(env, +r[1]);
      if (m === "GET" && (r = p.match(/^\/img\/(\d+)$/))) return sketch(env, +r[1]);
      if (m === "GET" && (r = p.match(/^\/cimg\/(\d+)$/))) return commentImage(env, +r[1]);
      if (m === "GET" && (r = p.match(/^\/logo\/(lodha-genius|iiser-pune)\.png$/))) return logo(r[1]);
      if (m === "GET" && (r = p.match(/^\/slides\/(day1\.pdf|day1\/s-\d\d\.jpg)$/))) return slides(r[1], url.searchParams.has("dl"));
      if (m === "POST" && p === "/api/submit") return submit(request, env);
      if (m === "POST" && p === "/api/comments") return addComment(request, env);
      if (m === "POST" && (r = p.match(/^\/api\/activity\/([a-z0-9-]{1,30})$/))) return saveActivity(request, env, r[1]);

      // facilitator-only
      const isAdmin = env.ADMIN_KEY && (url.searchParams.get("key") || request.headers.get("x-key")) === env.ADMIN_KEY;
      if (m === "GET" && p === "/api/check") return json({ ok: isAdmin });
      if (!isAdmin) return new Response("Not found", { status: 404 });
      if (m === "GET" && p === "/admin.csv") return csv(env);
      if (m === "GET" && (r = p.match(/^\/api\/activity\/([a-z0-9-]{1,30})$/))) {
        const { results } = await env.DB.prepare(
          "SELECT id, created_at, updated_at, name, data FROM activity_responses WHERE activity = ? ORDER BY updated_at DESC").bind(r[1]).all();
        return json({ ok: true, items: results.map((x) => ({ ...x, data: JSON.parse(x.data || "{}") })) });
      }
      if (m === "GET" && p === "/review")
        return new Response(REVIEW, { headers: { "content-type": "text/html; charset=utf-8", "cache-control": "no-store", "x-robots-tag": "noindex" } });
      if (m === "GET" && p === "/api/drafts") {
        const { results } = await env.DB.prepare(
          `SELECT d.submission_id, d.body, d.posted_at, d.comment_id, s.name, s.title,
                  h.body AS help_body, h.posted_at AS help_posted_at
           FROM drafts d JOIN submissions s ON s.id = d.submission_id
           LEFT JOIN help_drafts h ON h.submission_id = d.submission_id
           ORDER BY (d.posted_at IS NOT NULL AND (h.submission_id IS NULL OR h.posted_at IS NOT NULL)), s.name COLLATE NOCASE`).all();
        return json({ ok: true, items: results });
      }
      if (m === "POST" && (r = p.match(/^\/api\/drafts\/(\d+)\/(save|post)$/))) {
        const sid = +r[1], b = await readJson(request, 20_000);
        const body = str(b && b.body, 1500);
        const T = b && b.kind === "help" ? "help_drafts" : "drafts";
        if (!body) return json({ ok: false, error: "The comment is empty." }, 400);
        const d = await env.DB.prepare(`SELECT posted_at FROM ${T} WHERE submission_id = ?`).bind(sid).first();
        if (!d) return json({ ok: false, error: "No draft for this plan." }, 404);
        if (r[2] === "save") {
          await env.DB.prepare(`UPDATE ${T} SET body = ? WHERE submission_id = ?`).bind(body, sid).run();
          return json({ ok: true });
        }
        if (d.posted_at) return json({ ok: false, error: "Already posted." }, 409);
        const res = await env.DB.prepare(
          "INSERT INTO comments (submission_id, parent_id, name, body, is_facilitator) VALUES (?, NULL, 'Rafeeque Mavoor', ?, 1)"
        ).bind(sid, body).run();
        await env.DB.prepare(`UPDATE ${T} SET body = ?, posted_at = datetime('now'), comment_id = ? WHERE submission_id = ?`)
          .bind(body, res.meta.last_row_id, sid).run();
        return json({ ok: true });
      }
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

// Students who have shared a plan (latest title each). Comments and activities accept only these names.
async function studentNames(env) {
  const { results } = await env.DB.prepare(
    "SELECT name, title, formats FROM submissions WHERE is_facilitator = 0 ORDER BY created_at DESC").all();
  const seen = new Set(), out = [];
  for (const r of results) { const k = r.name.trim().toLowerCase(); if (!seen.has(k)) { seen.add(k); out.push({ name: r.name.trim(), title: r.title, formats: r.formats }); } }
  return out.sort((a, b) => a.name.localeCompare(b.name));
}
async function knownName(env, name) {
  const r = await env.DB.prepare("SELECT name FROM submissions WHERE is_facilitator = 0 AND lower(trim(name)) = lower(trim(?)) LIMIT 1").bind(name).first();
  return r ? r.name.trim() : "";
}
const NAME_ERR = "Pick your name from the list. Not there? Share your plan first in the Share your plan tab.";

// Activities: one saved answer per student per activity (re-submitting updates it).
async function saveActivity(request, env, activity) {
  const b = await readJson(request, 60_000);
  if (!b || b.website) return json({ ok: !!(b && b.website) });
  const name = await knownName(env, str(b.name, 100));
  if (!name) return json({ ok: false, error: NAME_ERR }, 400);
  const data = {};
  for (const [k, v] of Object.entries(b.data || {}).slice(0, 40)) data[str(k, 40)] = Array.isArray(v) ? v.slice(0, 10).map((x) => str(x, 600)) : str(v, 1500);
  await env.DB.prepare(
    `INSERT INTO activity_responses (activity, name, name_key, data) VALUES (?, ?, ?, ?)
     ON CONFLICT(activity, name_key) DO UPDATE SET name = excluded.name, data = excluded.data, updated_at = datetime('now')`
  ).bind(activity, name, name.trim().toLowerCase(), JSON.stringify(data)).run();
  return json({ ok: true });
}

async function submit(request, env) {
  const b = await readJson(request, 2_000_000);
  if (!b) return json({ ok: false, error: "Could not read your submission." }, 400);
  if (b.website) return json({ ok: true, id: 0 }); // honeypot
  const row = {
    name: str(b.name, 100),
    grp: "",
    title: str(b.title, 200),
    summary: str(b.summary, 1500),
    formats: (Array.isArray(b.formats) ? b.formats : []).filter((x) => FORMATS.includes(x)).join(", "),
    plan: str(b.plan, 2000),
    question: str(b.question, 1000),
    sketch: typeof b.sketch === "string" && b.sketch.startsWith("data:image/") && b.sketch.length <= MAX_SKETCH ? b.sketch : "",
  };
  if (!row.name || !row.title || !row.summary || !row.plan)
    return json({ ok: false, error: "Please fill in the required fields." }, 400);
  const cols = Object.keys(row);
  const res = await env.DB.prepare(
    `INSERT INTO submissions (${cols.join(",")}) VALUES (${cols.map(() => "?").join(",")})`
  ).bind(...cols.map((c) => row[c])).run();
  return json({ ok: true, id: res.meta.last_row_id });
}

async function listSubmissions(env) {
  // everything the feed needs in one go (55 students, so this stays small); sketches load separately via /img/:id
  const [posts, comments] = await env.DB.batch([
    env.DB.prepare(
      `SELECT s.id, s.created_at, s.name, s.title, s.summary, s.formats, s.plan, s.question, s.pinned, s.is_facilitator,
              (s.sketch IS NOT NULL AND s.sketch <> '') AS has_sketch,
              COALESCE((SELECT MAX(c.created_at) FROM comments c WHERE c.submission_id = s.id), s.created_at) AS last_activity
         FROM submissions s ORDER BY s.pinned DESC, last_activity DESC, s.id DESC`),
    env.DB.prepare("SELECT id, created_at, submission_id, parent_id, name, body, is_facilitator, (image IS NOT NULL AND image <> '') AS has_image FROM comments ORDER BY id"),
  ]);
  return json({ ok: true, items: posts.results, comments: comments.results });
}

async function getSubmission(env, id) {
  const s = await env.DB.prepare(
    `SELECT id, created_at, name, title, summary, formats, plan, question, pinned, is_facilitator,
            (sketch IS NOT NULL AND sketch <> '') AS has_sketch FROM submissions WHERE id = ?`
  ).bind(id).first();
  if (!s) return json({ ok: false, error: "Not found" }, 404);
  const { results } = await env.DB.prepare(
    "SELECT id, created_at, parent_id, name, body, is_facilitator, (image IS NOT NULL AND image <> '') AS has_image FROM comments WHERE submission_id = ? ORDER BY id"
  ).bind(id).all();
  return json({ ok: true, item: s, comments: results });
}

async function addComment(request, env) {
  const b = await readJson(request, 2_000_000);
  if (!b) return json({ ok: false, error: "Could not read your comment." }, 400);
  if (b.website) return json({ ok: true });
  const sid = Number(b.submission_id);
  const fac = env.ADMIN_KEY && b.key === env.ADMIN_KEY ? 1 : 0;
  let name = str(b.name, 80);
  const body = str(b.body, 1500);
  const image = typeof b.image === "string" && /^data:image\/(jpeg|png|webp|gif);base64,/.test(b.image) && b.image.length <= MAX_SKETCH ? b.image : "";
  if (!sid || !name || (!body && !image)) return json({ ok: false, error: "Please add your name and a comment or an image." }, 400);
  if (!(await env.DB.prepare("SELECT 1 FROM submissions WHERE id = ?").bind(sid).first()))
    return json({ ok: false, error: "That plan no longer exists." }, 404);
  if (!fac) { name = await knownName(env, name); if (!name) return json({ ok: false, error: NAME_ERR }, 400); }
  let parent = null;
  if (b.parent_id) {
    // replies are one level deep: a reply to a reply attaches to the top comment
    const pc = await env.DB.prepare("SELECT id, parent_id FROM comments WHERE id = ? AND submission_id = ?")
      .bind(Number(b.parent_id), sid).first();
    if (pc) parent = pc.parent_id || pc.id;
  }
  await env.DB.prepare(
    "INSERT INTO comments (submission_id, parent_id, name, body, is_facilitator, image) VALUES (?, ?, ?, ?, ?, ?)"
  ).bind(sid, parent, name, body, fac, image || null).run();
  return json({ ok: true });
}

async function commentImage(env, id) {
  const r = await env.DB.prepare("SELECT image FROM comments WHERE id = ?").bind(id).first();
  const m = r && r.image && r.image.match(/^data:(image\/[a-z+.-]+);base64,(.*)$/);
  if (!m) return new Response("No image", { status: 404 });
  const bin = Uint8Array.from(atob(m[2]), (c) => c.charCodeAt(0));
  return new Response(bin, { headers: { "content-type": m[1], "cache-control": "public, max-age=86400" } });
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
    `SELECT s.id, s.created_at, s.name, s.title, s.summary, s.formats, s.plan, s.question,
            (s.sketch IS NOT NULL AND s.sketch <> '') AS has_sketch,
            (SELECT COUNT(*) FROM comments c WHERE c.submission_id = s.id) AS comments
       FROM submissions s ORDER BY s.id`
  ).all();
  const head = ["#", "Submitted (UTC)", "Name", "Project title", "About the project",
    "Formats", "Illustration idea", "Question", "Has sketch", "Comments"];
  const keys = ["id", "created_at", "name", "title", "summary", "formats", "plan", "question", "has_sketch", "comments"];
  const q = (v) => '"' + String(v ?? "").replace(/"/g, '""') + '"';
  const lines = [head.map(q).join(","), ...results.map((r) => keys.map((k) => q(r[k])).join(","))];
  return new Response("\ufeff" + lines.join("\r\n"), {
    headers: {
      "content-type": "text/csv; charset=utf-8",
      "content-disposition": 'attachment; filename="lgip-illustration-plans.csv"',
    },
  });
}

// Logos (copies of logos/*.png) are embedded so the page never depends on another site.
const LOGOS = {
  "lodha-genius": "iVBORw0KGgoAAAANSUhEUgAAAKUAAABAAgMAAAAGzF94AAAADFBMVEX////+/v7S0tI5OTq7tDehAAAFtklEQVR42sWWT2wcVx3HP2/9npFIqkzITgNOhAQXJBtRgyAHEuoXyc6hK8Ek2edKNIVWKpSUoCwSNy62VA4oF5vSij85FJEUZceVxxFEokm1b0tdJMLBSDWXcokUHOJdlLVkm3pn1j8Os7teHxDc+B12dvU++93f7/u+82aVo+EBVU6u84ZpFgFkKcJbYjARMaHFN4DFnQiAs4si7SnCmoisXwvLT8m8hVLtVQhruz8KgFonAFDHRETuR6GIiOzORiW5F0FJVuFjIqsBFMjryDWAkWULgHpR0ytlJuHguO2h4ZMWQFW664/XAZ+/j7ageLiv2tyBNIELPalKX1UIYEgHPVTfJ/36dMJRSOM4zr/Tytf8+2CAbk+H5livf+3C5rBndxq1PFcEHGwDdlTqE36shyp43nIGQDm4OjcExFACai9RWbFpD+3Y3ZWTXs/MVJAsGfoqBnRX9bRtW8bv0jclHUsIkxngkWRDKM9ItStD9jei231f6QCMd9sRz14ZmgEHsV10CjS0IMr9GaxNNv/FEeO7aEYrA5q95QFVd59kCB3YfgNB/wXUPlXLD2M/7Htj1fLLuySjgMYCDQ8mQiLJ5+s7MARkXdVUAaxNw4FNFMoBM3EfVQHoiL7NltDBMHTysLXQMJVb8rvTxdSyggod22SQ5bvVFbtwW0MMaG+vLHNrUTwSw+UBv7bySxGNup4QjiX2YoXLpBZ1fak4x0P2rGkF+Sw1ERH5+zdF1mORLSd5vVqSewGUZPUJeRlUrWN7IXwAYRmu9vKcDINNACKZdwiqt1sc8gDyh+42pQGQANQsFlRF9VR5dOl9YD3LneFnaa/Vr3xuJ01Qn+zHpfX2UQ/y81auuv6DZcAC1FEbIJ/NMw/Im+ffm6P9/UZoAWJHEtHwmAgyFsHR6GVSuQiMs2GeJhcFhFHup4lAlUHnMvLmHV1eivwYDuDRn+2GkwxMlMd3SLnGQNjCMv+vMup/oTRAMB7E/x0tMHBP/acfdVEPNRMLAso551ykygDKGnJDyqgo9wwwkSkr2/uACoBAWdNtUJcBMwkKVV66EVUv2Y0XABpL30gW4Ezpx6Of+iVw+JWl5kVYW254UMXLIjLvSiIislXqFIHSvSdefjsADn/ojolIe8pSQL4wl8Y83T+jC+ODIynkGg1vXgdNuCq/+F79FX+i4YE2nL3TO1YSgF37xtWQLwVoJsbWZssfqJlb29OAeqoZLdQGdXfaz0W7z/yxhVbKPj/hJyrfvmUcwHZWLEbJIPuPCPWZF0DTedI1WQrXyGKAUmr2b0BRpwlh2qLAVnoKshP9pd3Z8WQ/3ILGOGj0wxZoAzhkAVRy8+4g28pC1/AeChR7EdCgLHD86D7N7ONxEjpAs7JJPlAWq8kA+Mhw90nbRc2NhUbdNbyGBImB0ieq6HPAO/XK7QH0gJo+m3zn2ZN5XpUDto2DoAUblZuDaOHST43j4WKOdqogj6XdYbL9zaq/xoT2xS6at/ZgGqwHOWD+8uUB9sg04Wvnghz1MZSB4oYHzFvvTG4PoBtOFp750KP1eHS7EMN5i8tPcLaSU2/tPbwaQWyc1L94p5A1D7IBnQziOAZIaZbZ64vEponyUIAikSwY2XvSpVmxd/ecnSSMVBkBChzQIWpys5OvngZomxVAvWuNzkhNoCJlQZOZJOLQB020I8+2GpqtAOrzQcROp71RBJGDFCjUr8A/566Rxd1mUclzoColkPvN8NcJ3LQejarcrXBsYvpErgrA8WAbxi9WGP79b1dGrlT4bmoTDcdNlbBtt0eqQPsc0HpMAw+Gq5iJ18bUSyO4tRZa/Cnv4Cet4f4ZJrfL/tPwJ+/gYZomkYPX8/+YIyLrhjPVarVavfH4rwA3Oj86ZUZE2vPWDC+K3AgtitPFdGTiN6Z5ZAFAnU8yVLmxfHI1m/hotD47Vj+/9K2TV4sN/28tjFXYm+JiXgAAAABJRU5ErkJggg==",
  "iiser-pune": "iVBORw0KGgoAAAANSUhEUgAAAE0AAABABAMAAACtueddAAAAGFBMVEX////9///79/fDhYWPFRXUAADSAAAhAACBTte8AAAEO0lEQVR42n2Vz28bVRDHP29toAXV+9YGEXqIdx0OBQlid90jquOYv4A/hf8D9cJfgYS4IqVtDr0FO06RyoHaXgdQgxR73zoVddp4h8Ou1z/Sem+789mZ+c6bmacAKk4F4kGHdz85YKdeuTFVxc8428hZLdtMYXrpzc42cerm1hSASzc0Gzg5y7kJ+PrVi3dxFlBoR8mL1JxNOqb25E7qcDadvtsfk978tWI2xCXePkkDO2oTx+lIp+/lJZtyAZKU84mfwcpv6SOnFRiHmQ5Av0kcXv7DXIg7qex8efu29+EHJvNHaNKAOhNy6nsaoDQyJuMQvabU8muEfbBcneSnbKON6jdSu8kw6YR9KHpp4mIwiKR2FwCn4tVo9/rAOEj1Fj130DexkqV6DELrod2xdjRynHzLW59XKdHRwaJy9mBHS0dZvqeziuXruyH4Y1LBCtSkvg9O76KqkHgua6aAqBjI/EQo39sH6t+FJ6N2N5PfPtYgNWucZfdXIj2/O2q31fyALJ02X6pXsOupqdkfuotymu1jDdb2XK6azCuZr5bNUr8MexFEWqc9rSuZrWGW+0oKAaAKQVqU0sI2Wem/SVsjXnC9N5WtlzlJujENEjUWs2Ov+BOJACctoHp7y1tAIQDL7q/0y9tgE0I0T0VvmKO+BiXR28MuOAWIFwcAKs6OlJkyK5yIAUeF6wnKcC1uYQgTt69BnGiJk/U5N6DspPXV88z2yF7jzExDJR4CVrlwOE/vZF2vGoA4aqQhsuU8NXW0WePEPoHJ7iACPBUmDq8Gcm0PhQZUJT7WSDGSo0Ng9jBYPppkH6jefSOO26vBxddPt4+uYHRqX+fEjuDCod004kcD3Qa1gs331avXd6a4j6OcO329dVPpoiMG2Ppo61lp69k020OqV4WLu52eq03ON3E6ZrEVr8RFJKga8eNu+64j0WLry2p+QMeDaMf0xKkQLvIqrHOz44aRnE9/mVr0Y8apnrNrpOQX+/3VzvtklRP7N6phmPPXJ6+8ymF0T2piTKm0yoVrHIYwrjiZ5fr9liboXMqLs1f/3li/4d7/Y5rsRW8ceePIjmxLhxJ513yFDvFCv+Vmi1xfnzyFUs3xsHb+e+urg5cu0q0aOnqyJ6OLGTnRXaone5xbgN/42KdezTVyvl99WW+1dlHVfDOvyetvy3qPai7VG4CePb4FB6I5aDUfqIOTq+ALADuCg+7SBSntANodzQjAKkcuwFUzzT6rXv77AFp3oQSaeHg/AJD3DBR9nV9UOV/7D//Nj7R4JLQ+lUT/L1W4x6+Zvz8P2YODQxeunkbI+c/J9+cNOPrJZNz2EQraHTjMlzUP20OUAmwF4/GCK3kI+Ptwjg2qogMZaMP4iYAx+fkhtKADrdnfaJoPlIwjaz/3zQ8oA/u5WeJvBodcBYCMiLsKQG49aT2iq55DvtX4H5A2xdMQHpisAAAAAElFTkSuQmCC",
};
function logo(name) {
  const bin = Uint8Array.from(atob(LOGOS[name]), (c) => c.charCodeAt(0));
  return new Response(bin, { headers: { "content-type": "image/png", "cache-control": "public, max-age=604800" } });
}

function json(obj, status = 200) {
  return new Response(JSON.stringify(obj), { status, headers: { "content-type": "application/json", "cache-control": "no-store" } });
}

// Workshop slides: files live in the public GitHub repo; the Worker serves them with the right headers.
const SLIDES_BASE = "https://raw.githubusercontent.com/rafeequemv1/lodhagenius/main/workshop/slides/";
async function slides(name, download) {
  const file = name === "day1.pdf" ? "Illustrating-your-Science-Day1.pdf" : name;
  const res = await fetch(SLIDES_BASE + file, { cf: { cacheTtl: 300, cacheEverything: true } });
  if (!res.ok) return new Response("Not found", { status: 404 });
  const pdf = file.endsWith(".pdf");
  const h = { "content-type": pdf ? "application/pdf" : "image/jpeg", "cache-control": "public, max-age=300" };
  if (pdf) h["content-disposition"] = (download ? "attachment" : "inline") + "; filename=\"Illustrating-your-Science-Day1.pdf\"";
  return new Response(res.body, { headers: h });
}

function page() {
  const html = PAGE.replace("__FORMATS__", JSON.stringify(FORMATS));
  return new Response(html, {
    headers: {
      "content-type": "text/html; charset=utf-8",
      "x-content-type-options": "nosniff",
      "referrer-policy": "no-referrer",
      "x-robots-tag": "noindex",
    },
  });
}

// The page below is plain HTML/CSS/JS (no template substitutions except the marker above).
// Facilitator-only page: review, edit and post draft comments (served at /review?key=...).
const REVIEW = `<!doctype html>
<html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<meta name="robots" content="noindex"><title>Draft comments · Illustrating your Science</title>
<style>
:root{--ink:#1f2430;--muted:#6b7280;--line:#e5e7eb;--bg:#faf8f4;--card:#fff;--accent:#e4572e;--blue:#2563eb;--soft:#fff1ec;--chip:#f3f4f6}
*{box-sizing:border-box}
body{margin:0;font:16px/1.5 system-ui,-apple-system,"Segoe UI",Roboto,sans-serif;color:var(--ink);background:var(--bg)}
.wrap{max-width:1240px;margin:0 auto;padding:20px 16px 60px}
h1{font-size:22px;margin:4px 0 2px}.sub{color:var(--muted);margin:0 0 16px;font-size:14px}
.bar{display:flex;gap:10px;align-items:center;flex-wrap:wrap;margin-bottom:16px}
.bar input{flex:1;min-width:200px;padding:10px 12px;border:1px solid var(--line);border-radius:12px;font:inherit;background:#fff}
.count{font-size:14px;color:var(--muted)}
a{color:var(--blue)}
.row{display:grid;grid-template-columns:minmax(0,1.25fr) minmax(0,1fr);gap:18px;align-items:start;margin-bottom:22px}
@media(max-width:860px){.row{grid-template-columns:1fr}}
/* community post card */
.post{background:var(--card);border:1px solid var(--line);border-radius:14px;overflow:hidden}
.ph{display:flex;gap:10px;align-items:center;padding:14px 16px 6px}
.ph .who{flex:1;min-width:0}
.pname{font-weight:700}
.ptime{color:var(--muted);font-size:13px}
.av{flex:none;display:inline-grid;place-items:center;width:40px;height:40px;border-radius:50%;color:#fff;font-weight:700;font-size:15px}
.av.sm{width:32px;height:32px;font-size:12px}
.pbody{padding:4px 16px 12px}
.pbody h3{margin:4px 0 6px;font-size:18px;line-height:1.3}
.pbody p{margin:0 0 8px;white-space:pre-wrap}
.plabel{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);font-weight:700;margin-top:10px}
.tag{display:inline-block;background:var(--chip);border-radius:999px;padding:2px 9px;font-size:12px;margin:0 4px 4px 0}
.helpme{background:#eff6ff;border-radius:10px;padding:8px 12px;margin-top:8px;font-size:15px;white-space:pre-wrap}
.pimg{display:block;width:100%;max-height:560px;object-fit:contain;background:#f3f4f6;border-top:1px solid var(--line);border-bottom:1px solid var(--line)}
.pstats{padding:8px 16px;color:var(--muted);font-size:14px;border-bottom:1px solid var(--line)}
.pcomments{padding:10px 16px 14px}
.cm{display:flex;gap:8px;padding:4px 0}
.cmain{flex:1;min-width:0}
.bubble{display:inline-block;max-width:100%;background:#f0f2f5;border-radius:16px;padding:7px 12px}
.bubble b{font-size:14px;margin-right:6px}
.bubble .body{white-space:pre-wrap;margin:0;font-size:15px}
.bubble .cimg{display:block;max-width:min(260px,100%);max-height:260px;border-radius:10px;margin-top:6px;background:#fff}
.ctime{font-size:12px;color:var(--muted);padding:2px 12px}
.replies{margin:2px 0 0 40px}
.badge{display:inline-block;background:#ecfdf5;color:#047857;border-radius:999px;padding:1px 8px;font-size:12px;font-weight:600;margin-right:6px}
.nocm{color:var(--muted);font-size:14px;font-style:italic}
a.ulink{color:#4f46e5;text-decoration:underline;word-break:break-all}
/* draft panel */
.draft{position:sticky;top:16px;background:var(--card);border:1px solid var(--line);border-radius:14px;padding:14px 16px}
.draft .box{border-top:1px solid var(--line);padding-top:12px;margin-top:12px}
.draft .box:first-of-type{border-top:0;padding-top:0;margin-top:0}
.draft .box.done textarea{background:#f3faf6}
.blbl{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);font-weight:700;margin:0 0 6px}
.blbl.help{color:#2563eb}
.dh{display:flex;gap:10px;align-items:center;margin-bottom:8px}
.dh b{display:block;font-size:15px}.dh small{color:var(--muted);font-size:13px}
textarea{width:100%;min-height:150px;padding:10px 12px;border:1px solid var(--line);border-radius:12px;font:inherit;font-size:15px;resize:vertical;background:#fff}
textarea:focus{outline:2px solid var(--blue);border-color:transparent}
.acts{display:flex;gap:8px;align-items:center;margin-top:10px;flex-wrap:wrap}
button{font:inherit;font-weight:700;border:0;border-radius:12px;padding:9px 18px;cursor:pointer}
.bpost{background:var(--accent);color:#fff}.bsave{background:#fff;color:var(--ink);border:1px solid #d1d5db}
button:disabled{opacity:.5;cursor:default}
.msg{font-size:14px;color:var(--muted)}.ok{color:#047857;font-weight:700}
</style></head><body><div class="wrap">
<h1>Your draft comments</h1>
<p class="sub">Each student's post is shown as it appears on the community page. Edit your comment on the right, then press <b>Post</b> to publish it as <b>Rafeeque Mavoor (Facilitator)</b>. Nothing is posted until you press Post. <b>Save</b> keeps your edit without posting.</p>
<div class="bar"><input id="q" placeholder="Search by name or project..."><span class="count" id="count"></span><a id="back" href="/">Open community page</a></div>
<div id="list">Loading...</div>
</div>
<script>
var KEY=new URLSearchParams(location.search).get('key')||'';
document.getElementById('back').href='/?key='+encodeURIComponent(KEY);
function api(p,o){o=o||{};o.headers={'content-type':'application/json','x-key':KEY};return fetch(p,o).then(function(r){return r.json();});}
function el(tag, attrs, kids){
  var n=document.createElement(tag);
  if(attrs) for(var a in attrs){ if(a==='text') n.textContent=attrs[a]; else if(a==='on') for(var ev in attrs.on) n.addEventListener(ev, attrs.on[ev]); else if(attrs[a]!=null && attrs[a]!==false) n.setAttribute(a, attrs[a]); }
  (kids||[]).forEach(function(k){ if(k!=null && k!==false) n.appendChild(typeof k==='string'?document.createTextNode(k):k); });
  return n;
}
function linky(t){
  var out=[], re=/(https?:\\/\\/[^\\s<>"']+|www\\.[^\\s<>"']+)/g, last=0, m; t=String(t||'');
  while((m=re.exec(t))){ var u=m[0], trail=(u.match(/[.,;:!?)\\]]+$/)||[''])[0]; u=u.slice(0,u.length-trail.length);
    if(m.index>last) out.push(t.slice(last,m.index));
    out.push(el('a',{href:(/^www\\./.test(u)?'https://':'')+u, target:'_blank', rel:'noopener noreferrer nofollow', class:'ulink', text:u}));
    last=m.index+u.length; }
  if(last<t.length) out.push(t.slice(last)); return out;
}
function key(n){ return String(n||'').trim().toLowerCase(); }
function initials(n){ var w=String(n||'?').trim().split(' ').filter(Boolean); return ((w[0]||'?').charAt(0)+(w.length>1?w[w.length-1].charAt(0):'')).toUpperCase(); }
function color(n){ var h=0, k=key(n); for(var i=0;i<k.length;i++) h=(h*31+k.charCodeAt(i))%360; return 'hsl('+h+',55%,50%)'; }
function avatar(n, cls){ return el('span',{class:'av'+(cls?' '+cls:''),style:'background:'+color(n),text:initials(n),'aria-hidden':'true'}); }
function when(s){ var d=new Date(s.replace(' ','T')+'Z'); return d.toLocaleString([], {day:'numeric', month:'short', hour:'numeric', minute:'2-digit'}); }
function ago(s){ var sec=(Date.now()-new Date(s.replace(' ','T')+'Z'))/1000;
  if(sec<60) return 'just now'; if(sec<3600) return Math.floor(sec/60)+' min ago';
  if(sec<86400) return Math.floor(sec/3600)+' h ago'; if(sec<604800) return Math.floor(sec/86400)+' d ago'; return when(s); }
var items=[], subs={}, comments=[];
function commentEl(c){
  return el('div',{class:'cm'},[avatar(c.name,'sm'), el('div',{class:'cmain'},[
    el('div',{class:'bubble'},[el('b',{text:c.name}), c.is_facilitator?el('span',{class:'badge',text:'Facilitator'}):null, c.body?el('div',{class:'body'},linky(c.body)):null,
      c.has_image?el('a',{href:'/cimg/'+c.id,target:'_blank'},[el('img',{class:'cimg',src:'/cimg/'+c.id,loading:'lazy',alt:'Image from '+c.name})]):null]),
    el('div',{class:'ctime',text:ago(c.created_at)})])]);
}
function postCard(sid){
  var s=subs[sid]; if(!s) return el('article',{class:'post'},[el('div',{class:'pbody',text:'Post not found.'})]);
  var cs=comments.filter(function(c){ return c.submission_id===sid; });
  var body=[el('h3',{text:s.title}), el('p',{},linky(s.summary))];
  if(s.plan){ body.push(el('div',{class:'plabel',text:'Illustration idea'})); body.push(el('p',{},linky(s.plan))); }
  if(s.formats) body.push(el('div',{},s.formats.split(', ').map(function(t){ return el('span',{class:'tag',text:t}); })));
  if(s.question) body.push(el('div',{class:'helpme'},['🙋 Would like help with: '].concat(linky(s.question))));
  var box=el('div',{class:'pcomments'});
  var top=cs.filter(function(c){ return !c.parent_id; });
  if(!top.length) box.appendChild(el('div',{class:'nocm',text:'No comments yet.'}));
  top.forEach(function(c){
    box.appendChild(commentEl(c));
    var reps=cs.filter(function(r){ return r.parent_id===c.id; });
    if(reps.length) box.appendChild(el('div',{class:'replies'},reps.map(commentEl)));
  });
  var active = s.last_activity && s.last_activity!==s.created_at ? ' · last comment '+ago(s.last_activity) : '';
  return el('article',{class:'post'},[
    el('header',{class:'ph'},[avatar(s.name), el('div',{class:'who'},[el('div',{class:'pname',text:s.name}), el('div',{class:'ptime',text:'Shared '+ago(s.created_at)+active})])]),
    el('div',{class:'pbody'},body),
    s.has_sketch ? el('a',{href:'/img/'+s.id,target:'_blank'},[el('img',{class:'pimg',src:'/img/'+s.id,loading:'lazy',alt:'Sketch by '+s.name})]) : null,
    el('div',{class:'pstats',text:'💬 '+cs.length+(cs.length===1?' comment':' comments')}),
    box]);
}
function draftBox(d, kind){
  var help=kind==='help', body=help?d.help_body:d.body, posted=help?d.help_posted_at:d.posted_at;
  var ta=el('textarea',{maxlength:'1500'}); ta.value=body; if(posted) ta.readOnly=true;
  var msg=el('span',{class:'msg'}), acts=el('div',{class:'acts'});
  var box=el('div',{class:'box'+(posted?' done':'')},[el('div',{class:'blbl'+(help?' help':''),text: help?'🙋 Reply to their help request':'General comment'}), ta, acts]);
  if(posted){ msg.className='msg ok'; msg.textContent='Posted ✓'; acts.appendChild(msg); return box; }
  var post=el('button',{class:'bpost',type:'button',text:'Post'}), save=el('button',{class:'bsave',type:'button',text:'Save'});
  function send(what){ return api('/api/drafts/'+d.submission_id+'/'+what,{method:'POST',body:JSON.stringify({body:ta.value, kind:kind})}); }
  save.onclick=function(){ save.disabled=true; send('save').then(function(j){ save.disabled=false; if(j.ok){ if(help) d.help_body=ta.value; else d.body=ta.value; msg.textContent='Saved'; } else msg.textContent=j.error||'Could not save'; }); };
  post.onclick=function(){ post.disabled=true; save.disabled=true; msg.textContent='Posting...';
    send('post').then(function(j){ if(j.ok){ load(); } else { post.disabled=false; save.disabled=false; msg.textContent=j.error||'Could not post'; } }); };
  acts.appendChild(post); acts.appendChild(save); acts.appendChild(msg);
  return box;
}
function draftPanel(d){
  var all=!!d.posted_at && (d.help_body==null || !!d.help_posted_at);
  var kids=[el('div',{class:'dh'},[avatar('Rafeeque Mavoor','sm'), el('div',{},[el('b',{text:'Rafeeque Mavoor'}), el('small',{text:'Drafts for '+d.name})])]), draftBox(d,'general')];
  if(d.help_body!=null) kids.push(draftBox(d,'help'));
  return el('div',{class:'draft'+(all?' done':'')},kids);
}
function render(){
  var q=key(document.getElementById('q').value), box=document.getElementById('list'); box.textContent='';
  var left=0, done=0;
  items.forEach(function(d){ d.posted_at?done++:left++; if(d.help_body!=null){ d.help_posted_at?done++:left++; } });
  document.getElementById('count').textContent=left+' to post · '+done+' posted';
  items.forEach(function(d){
    if(q && key(d.name+' '+d.title).indexOf(q)<0) return;
    box.appendChild(el('div',{class:'row'},[postCard(d.submission_id), draftPanel(d)]));
  });
}
function load(){
  var y=window.scrollY;
  Promise.all([api('/api/drafts'), api('/api/submissions')]).then(function(r){
    items=r[0].items||[]; subs={}; (r[1].items||[]).forEach(function(s){ subs[s.id]=s; }); comments=r[1].comments||[];
    render(); window.scrollTo(0,y);
  }, function(){ document.getElementById('list').textContent='Could not load drafts.'; });
}
document.getElementById('q').oninput=render;
load();
</script></body></html>`;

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
.brand{display:flex;align-items:center;gap:14px;padding:12px 0 6px}
.brand b{font-size:18px;line-height:1.2}
.brand small{display:block;color:var(--muted);font-size:13px}
.tl-btn{margin-left:auto;order:1;background:var(--chip);border:1px solid var(--line);border-radius:999px;padding:8px 14px;font:inherit;font-size:14px;font-weight:700;color:var(--ink);cursor:pointer;white-space:nowrap}
.tl-btn[aria-expanded=true]{background:var(--ink);color:#fff;border-color:var(--ink)}
.tl{display:none;position:absolute;left:0;right:0;top:100%;background:var(--card);border-bottom:1px solid var(--line);box-shadow:0 18px 30px rgba(0,0,0,.12);max-height:75vh;overflow-y:auto}
.tl.on{display:block}.tl .wrap{padding-top:16px;padding-bottom:18px}
.tl h3{margin:0 0 10px;font-size:13px;letter-spacing:.06em;text-transform:uppercase;color:var(--muted)}
.tl-grid{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
.tl-grid a{display:flex;gap:12px;align-items:flex-start;padding:12px;border:1px solid var(--line);border-radius:12px;text-decoration:none;color:var(--ink);background:#fff}
.tl-grid a:hover{border-color:var(--accent);background:var(--soft)}
.tl-grid .ic{flex:0 0 38px;height:38px;border-radius:10px;display:grid;place-items:center;font-size:20px;background:var(--chip)}
.tl-grid b{display:block;font-size:15px}.tl-grid small{display:block;color:var(--muted);font-size:13px;line-height:1.35;margin-top:2px}
@media (max-width:820px){.tl-grid{grid-template-columns:1fr 1fr}}
@media (max-width:520px){.tl-grid{grid-template-columns:1fr}}
.logos{display:flex;align-items:center;gap:10px;flex:none}
.logos img{display:block;height:30px;width:auto}
.logos i{width:1px;height:28px;background:var(--line)}
.ribbon{position:relative;height:40px;background:var(--soft) url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' width='352' height='48' viewBox='0 0 352 48'%3E%3Cg fill='none' stroke='%23e4572e' stroke-width='1.4' stroke-linecap='round' stroke-linejoin='round' opacity='.38'%3E%3Cg transform='translate(22 24)'%3E%3Cellipse rx='11' ry='4'/%3E%3Cellipse rx='11' ry='4' transform='rotate(60)'/%3E%3Cellipse rx='11' ry='4' transform='rotate(120)'/%3E%3Ccircle r='1.6' fill='%23e4572e' stroke='none'/%3E%3C/g%3E%3Cg transform='translate(66 24)'%3E%3Cpath d='M-3 -11h6M-2 -11v7l-7 12a1.5 1.5 0 0 0 1.3 2.2h15.4a1.5 1.5 0 0 0 1.3-2.2l-7-12v-7'/%3E%3Cpath d='M-6 4h12'/%3E%3C/g%3E%3Cg transform='translate(110 24)'%3E%3Cpath d='M-6 -12c12 6 12 18 0 24M6 -12c-12 6 -12 18 0 24'/%3E%3Cpath d='M-3 -8h6M-4 0h8M-3 8h6'/%3E%3C/g%3E%3Cg transform='translate(154 24)'%3E%3Cpath d='M0 -11l9.5 5.5v11l-9.5 5.5l-9.5 -5.5v-11z'/%3E%3Ccircle r='5'/%3E%3C/g%3E%3Cg transform='translate(198 24) rotate(45)'%3E%3Cpath d='M-3 -12h6v18l-3 5l-3 -5z'/%3E%3Cpath d='M-3 -8h6'/%3E%3C/g%3E%3Cg transform='translate(242 24)'%3E%3Cpath d='M-2 -12l5 2l-5 12l-5 -2z'/%3E%3Cpath d='M-9 11h16M-3 11c6 0 9 -4 8 -9M-1 2l3 4'/%3E%3C/g%3E%3Cg transform='translate(286 24)'%3E%3Cellipse rx='11' ry='8'/%3E%3Ccircle cx='2' cy='-1' r='3'/%3E%3Ccircle cx='-6' cy='3' r='1'/%3E%3Ccircle cx='-4' cy='-4' r='0.8'/%3E%3C/g%3E%3Cg transform='translate(330 24)'%3E%3Cpath d='M0 -9v18M-9 0h18M-5 -5l10 10M5 -5l-10 10'/%3E%3C/g%3E%3C/g%3E%3C/svg%3E") repeat-x center/auto 48px;border-bottom:1px solid #f6d5c9;display:flex;align-items:center;justify-content:center;overflow:hidden}
.ribbon span{position:relative;background:var(--accent);color:#fff;font-size:12px;font-weight:700;letter-spacing:.06em;text-transform:uppercase;padding:5px 18px;box-shadow:0 1px 2px rgba(0,0,0,.12)}
.ribbon span::before,.ribbon span::after{content:'';position:absolute;top:0;bottom:0;width:12px;background:var(--accent)}
.ribbon span::before{left:-10px;clip-path:polygon(0 0,100% 0,100% 100%,0 100%,45% 50%)}
.ribbon span::after{right:-10px;clip-path:polygon(0 0,100% 0,55% 50%,100% 100%,0 100%)}
@media (max-width:520px){.brand{flex-wrap:wrap;gap:6px 10px;padding-top:10px}.logos img{height:24px}.logos{gap:8px}.brand>div{order:2;flex-basis:100%}.brand b{font-size:17px}}
.tabs{display:flex;gap:4px}
.tabs a{flex:1;text-align:center;padding:12px 8px;color:var(--muted);text-decoration:none;font-weight:600;border-bottom:3px solid transparent}
.tabs a.on{color:var(--ink);border-color:var(--accent)}
.fac{display:none;margin-left:auto;background:#ecfdf5;color:#047857;border-radius:999px;padding:3px 10px;font-size:12px;font-weight:600}
.is-fac .fac{display:inline-block}
section{display:none;padding-top:20px}
section.on{display:block}
.intro{background:var(--soft);border-radius:14px;padding:16px 18px;margin-bottom:18px}
.slidesbar{display:flex;align-items:center;gap:12px;flex-wrap:wrap;background:#1e1a3c;color:#fff;border-radius:14px;padding:14px 16px;margin:16px 0 18px}
.slidesbar .t{flex:1;min-width:180px}.slidesbar .t b{display:block;font-size:16px}.slidesbar .t small{opacity:.75}
.slidesbar .btn.small{white-space:nowrap}.slidesbar .btn.ghost{background:transparent;color:#fff;border-color:rgba(255,255,255,.45)}
.sv{position:fixed;inset:0;background:#14122a;z-index:100;display:none;flex-direction:column}
.sv.on{display:flex}.sv-top{display:flex;align-items:center;gap:10px;padding:10px 14px;color:#fff}
.sv-top b{flex:1;font-size:15px}.sv-x{background:none;border:0;color:#fff;font-size:28px;line-height:1;cursor:pointer;padding:4px 8px}
.sv-pages{flex:1;overflow-y:auto;padding:0 14px 24px;-webkit-overflow-scrolling:touch}
.sv-pages img{display:block;width:100%;max-width:1000px;margin:0 auto 12px;border-radius:6px;background:#fff;aspect-ratio:16/9}
body.noscroll{overflow:hidden}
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
.act-card{display:flex;gap:14px;align-items:center;background:var(--card);border:1px solid var(--line);border-radius:14px;padding:14px 16px;margin-bottom:14px}
.act-card .n{flex:none;width:44px;height:44px;border-radius:12px;display:grid;place-items:center;background:var(--accent);color:#fff;font-weight:800;font-size:18px}
.act-card b{display:block}.act-card small{color:var(--muted)}
.act-card .st{margin-left:auto;font-size:12px;font-weight:700;color:#047857;background:#ecfdf5;border-radius:999px;padding:2px 10px;white-space:nowrap}
.step h3{margin:0 0 4px;font-size:18px}.step .help{display:block;margin:0 0 12px}
.np{position:relative}
.np-list{position:absolute;left:0;right:0;top:100%;z-index:30;background:#fff;border:1px solid var(--line);border-radius:12px;box-shadow:0 10px 28px rgba(15,23,42,.14);margin-top:4px;max-height:280px;overflow:auto;padding:4px}
.np-list button{display:flex;gap:10px;align-items:center;width:100%;text-align:left;background:none;border:0;border-radius:8px;padding:7px 10px;font:inherit;color:inherit;cursor:pointer}
.np-list button:hover,.np-list button.on{background:var(--soft)}
.np-list small{display:block;color:var(--muted);font-size:12px;line-height:1.3}
.np-none{padding:10px 12px;color:var(--muted);font-size:14px}
.mine{display:flex;gap:10px;align-items:center;margin-top:10px;padding:10px 12px;border-radius:12px;background:var(--soft)}
.mine small{display:block;color:var(--muted)}
.wwh{display:grid;grid-template-columns:repeat(3,1fr);gap:10px}
@media(max-width:700px){.wwh{grid-template-columns:1fr}}
.wwh .col{border-radius:12px;padding:12px;background:#fff7f3;border:1px solid #f6d5c9}
.wwh .col:nth-child(2){background:#f3f7ff;border-color:#d6e2fb}
.wwh .col:nth-child(3){background:#f1faf5;border-color:#cfe9da}
.wwh .col h4{margin:0 0 6px;font-size:16px}.wwh .col h4 small{font-weight:400;color:var(--muted);font-size:13px}
.wwh textarea{margin:0}
.tiles{display:grid;grid-template-columns:repeat(auto-fill,minmax(130px,1fr));gap:10px}
.tile{position:relative;cursor:pointer;display:block}
.tile input{position:absolute;opacity:0;pointer-events:none}
.tile>span{display:flex;flex-direction:column;align-items:center;justify-content:flex-start;gap:6px;height:100%;padding:14px 8px 12px;border:1.5px solid var(--line);border-radius:14px;background:#fff;text-align:center;font-size:14px;line-height:1.25;transition:transform .1s}
.tile>span i{font-style:normal;font-size:34px;line-height:1}
.tile>span small{color:var(--muted);font-size:12px}
.tile:hover>span{transform:translateY(-2px)}
.tile input:checked+span{border-color:var(--accent);background:var(--soft);box-shadow:0 0 0 2px var(--accent) inset}
.tile input:focus-visible+span{outline:2px solid var(--blue);outline-offset:2px}
.tile .badge{font-style:normal;position:absolute;top:-9px;right:-4px;z-index:1;background:var(--accent);color:#fff;font-size:11px;font-weight:700;border-radius:999px;padding:2px 8px}
.laydesc{margin:12px 0 0;padding:10px 12px;border-radius:10px;background:var(--soft);font-size:14px}
.laydesc:empty{display:none}
.wf{flex:none;display:block}.wf .t{fill:var(--ink)}.wf .h{fill:var(--accent)}.wf .p{fill:#cbd5e1}.wf .l{stroke:#94a3b8;stroke-width:1.2}.wf .bg{fill:#fff;stroke:#94a3b8;stroke-width:1}
.pplan{background:#fff;border:1px solid var(--line);border-radius:14px;overflow:hidden}
.pplan .pt{background:var(--ink);color:#fff;padding:14px 16px}
.pplan .pt small{display:block;opacity:.75}.pplan .pt h3{margin:2px 0 0;font-size:19px}
.pplan .pb{padding:14px 16px}
.pgrid{display:grid;grid-template-columns:auto 1fr;gap:16px;align-items:start}
@media(max-width:560px){.pgrid{grid-template-columns:1fr}}
.pwf{text-align:center;font-size:12px;color:var(--muted)}.pwf .wf{margin:0 auto 4px}
.pplan .hero-box{border:2px solid var(--accent);border-radius:12px;padding:10px 12px;margin-bottom:10px;background:var(--soft)}
.pplan{background:#fff;border:1px solid var(--line);border-radius:14px;overflow:hidden}
.pplan .pt{background:var(--ink);color:#fff;padding:14px 16px}
.pplan .pt small{display:block;opacity:.75}.pplan .pt h3{margin:2px 0 0;font-size:20px}
.pplan .pb{padding:14px 16px}
.pplan .hero-box{border:2px solid var(--accent);border-radius:12px;padding:12px;text-align:center;margin-bottom:12px;background:var(--soft)}
.pplan .meta{display:flex;flex-wrap:wrap;gap:6px;margin-top:10px}
.resp{background:#fff;border:1px solid var(--line);border-radius:12px;padding:12px 14px;margin-bottom:10px;font-size:14px}
.resp b{font-size:15px}.resp .k{color:var(--muted);font-size:12px;text-transform:uppercase;letter-spacing:.04em;font-weight:700;margin-top:6px}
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
.is-wide .wrap{max-width:1120px}
.fb{display:grid;grid-template-columns:280px minmax(0,1fr);gap:20px;align-items:start}
.side{position:sticky;top:118px;background:var(--card);border:1px solid var(--line);border-radius:14px;padding:10px;max-height:calc(100vh - 140px);overflow:auto}
.side input{margin-bottom:8px}
.person{display:flex;align-items:center;gap:10px;padding:8px;border-radius:10px;color:inherit;text-decoration:none}
.person:hover{background:#f3f4f6}
.person.on{background:var(--soft)}
.person b{display:block;font-size:15px;font-weight:600;line-height:1.25}
.person small{display:block;color:var(--muted);font-size:12px}
.pinfo{min-width:0}
.pinfo b{white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.av{flex:none;display:inline-grid;place-items:center;width:40px;height:40px;border-radius:50%;color:#fff;font-weight:700;font-size:15px}
.av.sm{width:32px;height:32px;font-size:12px}
.av.all{background:var(--ink)}
.side .csv{display:block;text-align:center;margin-top:8px}
.feedhead{display:flex;align-items:center;justify-content:space-between;gap:8px;margin:0 0 12px}
.feedhead h2{margin:0;font-size:18px}
.feedhead a{color:var(--muted);font-weight:600;text-decoration:none;font-size:14px}
.post{background:var(--card);border:1px solid var(--line);border-radius:14px;margin-bottom:16px;overflow:hidden}
.ph{display:flex;gap:10px;align-items:center;padding:14px 16px 6px}
.ph .who{flex:1;min-width:0}
.pname{font-weight:700;color:inherit;text-decoration:none}
.pname:hover{text-decoration:underline}
.ptime{color:var(--muted);font-size:13px}
.pdel{background:none;border:0;color:#b91c1c;font:inherit;font-size:13px;font-weight:600;cursor:pointer}
.pbody{padding:4px 16px 12px}
.pbody h3{margin:4px 0 6px;font-size:18px;line-height:1.3}
.pbody p{margin:0 0 8px;white-space:pre-wrap}
.plabel{font-size:12px;text-transform:uppercase;letter-spacing:.04em;color:var(--muted);font-weight:700;margin-top:10px}
.helpme{background:#eff6ff;border-radius:10px;padding:8px 12px;margin-top:8px;font-size:15px;white-space:pre-wrap}
.pimg{display:block;width:100%;max-height:560px;object-fit:contain;background:#f3f4f6;border-top:1px solid var(--line);border-bottom:1px solid var(--line)}
.pstats{padding:8px 16px;color:var(--muted);font-size:14px;border-bottom:1px solid var(--line)}
.pcomments{padding:10px 16px 14px}
.post .cm{display:flex;gap:8px;border:0;padding:4px 0}
.cmain{flex:1;min-width:0}
.bubble{display:inline-block;max-width:100%;background:#f0f2f5;border-radius:16px;padding:7px 12px}
.bubble b{font-size:14px;margin-right:6px}
.bubble .body{white-space:pre-wrap;margin:0;font-size:15px}
a.ulink{color:#4f46e5;text-decoration:underline;word-break:break-all}
.bubble .cimg{display:block;max-width:min(260px,100%);max-height:260px;border-radius:10px;margin-top:6px;background:#fff}
.attach{flex:0 0 44px;height:44px;border-radius:50%;display:grid;place-items:center;background:#f0f2f5;cursor:pointer;font-size:19px}
.attach:hover{background:#e4e6eb}.attach input{display:none}
.cprev{position:relative;display:inline-block;margin:2px 0 4px}.cprev img{display:block;max-height:90px;max-width:160px;border-radius:8px;border:1px solid var(--line)}
.cprev button{position:absolute;top:-8px;right:-8px;width:24px;height:24px;border-radius:50%;border:0;background:var(--ink);color:#fff;font-size:15px;line-height:1;cursor:pointer}
.post .acts{font-size:13px;padding:2px 12px;color:var(--muted)}
.post .acts button{background:none;border:0;font:inherit;font-weight:700;color:var(--muted);padding:0;margin-right:12px;cursor:pointer}
.post .acts button.del{color:#b91c1c}
.post .replies{margin:4px 0 0;padding-left:0;border:0}
.cform .as{font-size:13px;color:var(--muted)}
.cform .as a{color:var(--blue)}
.crow{display:flex;gap:8px;align-items:flex-end}
.crow textarea{min-height:44px;height:44px;border-radius:20px;padding:10px 14px;background:#f0f2f5;border-color:transparent;resize:none}
.crow textarea:focus{background:#fff}
@media (max-width:820px){
  .fb{grid-template-columns:1fr}
  .side{position:static;overflow-x:auto;max-height:none;padding:8px}
  #people{display:flex;gap:4px}
  .side input,.side .csv{display:none}
  .person{flex-direction:column;gap:4px;min-width:72px;max-width:80px;text-align:center;padding:6px 4px}
  .person{flex:0 0 76px;overflow:hidden}.person .pinfo{display:block;min-width:0;width:100%}
  .person b{font-size:12px;font-weight:500;display:block;overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
  .person small{display:none}
}
</style>
</head>
<body>
<div class="ribbon" aria-hidden="true"></div>
<div class="top"><div class="wrap">
  <div class="brand"><span class="logos"><img src="/logo/lodha-genius.png" alt="Lodha Genius"><i></i><img src="/logo/iiser-pune.png" alt="IISER Pune"></span><div><b>Illustrating your Science</b><small>Sat 19 &amp; Sun 20 Dec · 4:30–6:30 pm · Zoom</small></div><button type="button" class="tl-btn" id="tl-btn" aria-expanded="false" aria-controls="tl">🧰 Tools &amp; resources</button></div>
  <nav class="tabs"><a href="#share" id="t-share">✏️ Share your plan</a><a href="#plans" id="t-plans">🖼️ Everyone's plans</a><a href="#activity" id="t-activity">🎯 Activities</a></nav>
</div>
<div class="tl" id="tl"><div class="wrap">
  <h3>Tools &amp; resources for your illustration</h3>
  <div class="tl-grid">
    <a href="https://www.canva.com" target="_blank" rel="noopener"><span class="ic">🎨</span><span><b>Canva</b><small>Our main tool: posters, infographics, slides and short animations</small></span></a>
    <a href="https://sciicons.com" target="_blank" rel="noopener"><span class="ic">🔬</span><span><b>sciicons.com</b><small>Science icons and illustrations to drop into Canva</small></span></a>
    <a href="https://www.moldraw.com" target="_blank" rel="noopener"><span class="ic">⚛️</span><span><b>moldraw.com</b><small>Draw molecules, check them in 3D, download PNG or SVG</small></span></a>
    <a href="https://posterscientist.com" target="_blank" rel="noopener"><span class="ic">🧾</span><span><b>posterscientist.com</b><small>Science poster layouts to start from</small></span></a>
    <a href="https://inkscape.org" target="_blank" rel="noopener"><span class="ic">✒️</span><span><b>Inkscape</b><small>Free vector drawing for clean diagrams and labels</small></span></a>
    <a href="https://www.blender.org" target="_blank" rel="noopener"><span class="ic">🧊</span><span><b>Blender</b><small>Free 3D modelling and renders of your setup or model</small></span></a>
  </div>
</div></div>
</div>

<div class="wrap">
<div class="slidesbar">
  <div class="t"><b>📑 Today's slides (Day 1)</b><small>29 slides · view here or download the PDF</small></div>
  <button type="button" class="btn small" id="sv-open">View slides</button>
  <a class="btn small ghost" href="/slides/day1.pdf?dl=1" download>Download PDF</a>
</div>
<div class="sv" id="sv" role="dialog" aria-modal="true" aria-label="Day 1 slides">
  <div class="sv-top"><b>Illustrating your Science · Day 1</b><a class="btn small ghost" href="/slides/day1.pdf?dl=1" download>Download PDF</a><button type="button" class="sv-x" id="sv-x" aria-label="Close">×</button></div>
  <div class="sv-pages" id="sv-pages"></div>
</div>
<section id="v-share">
  <div class="intro">
    <p><b>Tell us what your project is about and how you'd like to draw it.</b></p>
    <p>Rough ideas are perfect. It takes about 5 minutes. Please share by <b>Thursday 17 December</b>.</p>
    <p class="opt">Your plan will be visible to everyone in the workshop, so we can all learn from each other.</p>
  </div>
  <form id="f" novalidate>
    <div class="box">
      <div class="q"><label for="name"><span class="num">1</span>Your name</label><input type="text" id="name" name="name" maxlength="100" autocomplete="name"></div>
      <div class="q"><label for="title"><span class="num">2</span>Project title</label><span class="help">A working title is fine.</span><input type="text" id="title" name="title" maxlength="200"></div>
      <div class="q"><label for="summary"><span class="num">3</span>What is your project about?</label><span class="help">One or two sentences, as if telling a friend.</span><textarea id="summary" name="summary" maxlength="1500"></textarea></div>
    </div>
    <div class="box">
      <div class="q"><span class="lbl"><span class="num">4</span>How would you like to show it? <span class="opt">(pick any)</span></span><div class="chips" id="formats"></div></div>
      <div class="q"><label for="plan"><span class="num">5</span>Describe your illustration idea</label><span class="help">What would people see? What is the main picture, and what should they notice first?</span><textarea id="plan" name="plan" maxlength="2000" rows="4"></textarea></div>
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
  <div class="fb">
    <aside class="side">
      <input type="text" id="search" placeholder="Search students…">
      <div id="people"></div>
    </aside>
    <div>
      <div class="feedhead" id="feedhead"></div>
      <div id="feed"></div>
      <div class="box empty" id="empty" hidden>No plans yet. <a href="#share">Be the first to share yours!</a></div>
    </div>
  </div>
</section>

<section id="v-activity">
  <div class="act-card"><span class="n">1</span><div><b>Find your hero and your layout</b><small>4 quick steps · about 10 minutes</small></div><span class="st">Open now</span></div>
  <form id="af" novalidate>
    <div class="box step"><h3><span class="num">1</span>Who are you?</h3><span class="help">Start typing and pick your name.</span>
      <div class="np"><input type="text" id="a-name" maxlength="100" autocomplete="off" placeholder="Your name"></div>
      <div id="a-mine"></div>
    </div>
    <div class="box step"><h3><span class="num">2</span>Your story in 3 lines</h3><span class="help">One short line each. This is the order your poster reads.</span>
      <div class="wwh">
        <div class="col"><h4>❓ Why <small>the problem</small></h4><textarea id="a-why" maxlength="300" rows="2" placeholder="Plastic stays in soil for years."></textarea></div>
        <div class="col"><h4>🔧 How <small>what you did</small></h4><textarea id="a-how" maxlength="300" rows="2" placeholder="We grew soil microbes with plastic in jars."></textarea></div>
        <div class="col"><h4>💡 What <small>what you found</small></h4><textarea id="a-what" maxlength="300" rows="2" placeholder="One jar broke down the most plastic."></textarea></div>
      </div>
    </div>
    <div class="box step"><h3><span class="num">3</span>Your hero</h3><span class="help">If a visitor sees only ONE thing for 5 seconds, what is it? It becomes the biggest thing on your poster.</span>
      <div class="tiles" id="a-heroes"></div>
      <label for="a-herodesc" style="display:block;margin-top:14px;font-weight:600">What exactly is your hero? <span style="color:var(--accent)">*</span></label><input type="text" id="a-herodesc" maxlength="200" placeholder="e.g. our Winogradsky jar with a zoom bubble into the plastic" style="margin-top:6px">
    </div>
    <div class="box step"><h3><span class="num">4</span>Your layout</h3><span class="help">✨ marks the one that fits your hero. The orange block is your hero. Pick any.</span>
      <div class="tiles" id="a-layouts"></div>
      <p class="laydesc" id="a-laydesc"></p>
    </div>
    <input name="website" class="hp" tabindex="-1" autocomplete="off" aria-hidden="true">
    <p id="a-err" class="err" role="alert" hidden></p>
    <button id="a-btn" class="btn wide" type="submit">See my poster plan</button>
  </form>
  <div id="a-done" hidden>
    <div class="box done" style="text-align:left"><h2 style="margin-top:0">🎉 Your poster plan</h2><p>Saved. Take a screenshot and build it in Canva.</p><div id="a-card"></div>
      <p style="margin-top:12px"><a href="#activity" id="a-edit">Edit my answers</a></p></div>
  </div>
  <div id="a-fac" hidden><h2 style="font-size:18px;margin:22px 0 10px">Student answers <span id="a-count" class="opt"></span></h2><div id="a-list"></div></div>
</section>

<footer>Facilitator: Rafeeque Mavoor · Questions? Ask your LGIP coordinator.</footer>
</div>

<script>
(function(){
  var sv=document.getElementById('sv'), pages=document.getElementById('sv-pages'), built=false;
  function open(){ if(!built){ for(var i=1;i<=29;i++){ var im=document.createElement('img'); im.loading='lazy'; im.alt='Slide '+i; im.src='/slides/day1/s-'+(i<10?'0':'')+i+'.jpg'; pages.appendChild(im);} built=true; } sv.classList.add('on'); document.body.classList.add('noscroll'); }
  function close(){ sv.classList.remove('on'); document.body.classList.remove('noscroll'); }
  document.getElementById('sv-open').onclick=open; document.getElementById('sv-x').onclick=close;
  sv.addEventListener('click',function(e){ if(e.target===sv) close(); });
  document.addEventListener('keydown',function(e){ if(e.key==='Escape') close(); });
  var tb=document.getElementById('tl-btn'), tl=document.getElementById('tl');
  function tlSet(on){ tl.classList.toggle('on',on); tb.setAttribute('aria-expanded',on?'true':'false'); }
  tb.onclick=function(e){ e.stopPropagation(); tlSet(!tl.classList.contains('on')); };
  document.addEventListener('click',function(e){ if(!tl.contains(e.target) && e.target!==tb) tlSet(false); });
  document.addEventListener('keydown',function(e){ if(e.key==='Escape') tlSet(false); });
})();
(function(){
var FORMATS=__FORMATS__;
var KEY=(function(){
  var u=new URL(location.href), k=u.searchParams.get('key');
  if(k){ localStorage.setItem('lgip-key',k); history.replaceState(null,'',location.pathname+location.hash); }
  return localStorage.getItem('lgip-key')||'';
})();
var IS_FAC=false;
var all=[];

function $(id){ return document.getElementById(id); }
function linky(t){
  var out=[], re=/(https?:\\/\\/[^\\s<>"']+|www\\.[^\\s<>"']+)/g, last=0, m;
  t=String(t||'');
  while((m=re.exec(t))){
    var u=m[0], trail=(u.match(/[.,;:!?)\\]]+$/)||[''])[0]; u=u.slice(0,u.length-trail.length);
    if(m.index>last) out.push(t.slice(last,m.index));
    out.push(el('a',{href:(/^www\\./.test(u)?'https://':'')+u, target:'_blank', rel:'noopener noreferrer nofollow', class:'ulink', text:u}));
    last=m.index+u.length;
  }
  if(last<t.length) out.push(t.slice(last));
  return out;
}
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
var ready = KEY ? api('/api/check').then(function(j){ if(j.ok){ IS_FAC=true; document.body.classList.add('is-fac'); } }) : Promise.resolve();

// ---------- share form ----------
function chip(type, name, value){
  return el('label',{class:'chip'},[el('input',{type:type,name:name,value:value}), el('span',{text:value})]);
}
FORMATS.forEach(function(f){ $('formats').appendChild(chip('checkbox','formats',f)); });
$('name').value=localStorage.getItem('lgip-name')||'';

function shrinkImage(fl, cb){
  var img=new Image(), r=new FileReader();
  r.onload=function(){ img.src=r.result; };
  img.onload=function(){
    var max=1400, s=Math.min(1, max/Math.max(img.width,img.height));
    var c=document.createElement('canvas'); c.width=Math.round(img.width*s); c.height=Math.round(img.height*s);
    var x=c.getContext('2d'); x.fillStyle='#fff'; x.fillRect(0,0,c.width,c.height); x.drawImage(img,0,0,c.width,c.height);
    var q=0.8, d=c.toDataURL('image/jpeg',q);
    while(d.length>1300000 && q>0.3){ q-=0.1; d=c.toDataURL('image/jpeg',q); }
    cb(d);
  };
  img.onerror=function(){ cb(''); };
  r.readAsDataURL(fl);
}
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
  var v=function(id){ return f.elements[id].value; };
  var b={ name:v('name'), title:v('title'), summary:v('summary'), plan:v('plan'),
    question:v('question'), website:v('website'), sketch:sketch,
    formats:Array.prototype.map.call(f.querySelectorAll('input[name=formats]:checked'), function(i){ return i.value; }) };
  var miss=[];
  if(!b.name.trim()) miss.push('your name');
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

// ---------- everyone's plans (feed) ----------
var feed={items:[], comments:[]}, filter={who:'', post:0};
function key(n){ return String(n||'').trim().toLowerCase(); }
function initials(n){
  var w=String(n||'?').trim().split(' ').filter(Boolean);
  return ((w[0]||'?').charAt(0)+(w.length>1?w[w.length-1].charAt(0):'')).toUpperCase();
}
function color(n){ var h=0, k=key(n); for(var i=0;i<k.length;i++) h=(h*31+k.charCodeAt(i))%360; return 'hsl('+h+',55%,50%)'; }
function avatar(n, cls){ return el('span',{class:'av'+(cls?' '+cls:''),style:'background:'+color(n),text:initials(n),'aria-hidden':'true'}); }
function ago(s){
  var sec=(Date.now()-new Date(s.replace(' ','T')+'Z'))/1000;
  if(sec<60) return 'just now'; if(sec<3600) return Math.floor(sec/60)+' min ago';
  if(sec<86400) return Math.floor(sec/3600)+' h ago'; if(sec<604800) return Math.floor(sec/86400)+' d ago';
  return when(s);
}
function show(who, post){ filter={who:who, post:post||0}; renderPeople(); renderFeed(); window.scrollTo(0,0); }

$('search').addEventListener('input', renderPeople);

function loadFeed(){
  api('/api/submissions').then(function(j){ feed.items=j.items||[]; feed.comments=j.comments||[]; renderPeople(); renderFeed(); });
}
function people(){
  var map={}, list=[];
  feed.items.forEach(function(s){ // items arrive newest activity first
    var k=key(s.name);
    if(!map[k]){ map[k]={name:s.name, k:k, posts:0, last:s.last_activity}; list.push(map[k]); }
    map[k].posts++;
  });
  return list;
}
function renderPeople(){
  var q=key($('search').value), box=$('people'); box.textContent='';
  var all={name:'All posts', k:'', posts:feed.items.filter(function(s){ return !s.is_facilitator; }).length};
  box.appendChild(personRow(all, true));
  people().filter(function(p){ return !q || p.k.indexOf(q)>-1; }).forEach(function(p){ box.appendChild(personRow(p)); });
}
function personRow(p, isAll){
  var on=!filter.post && filter.who===p.k;
  return el('a',{class:'person'+(on?' on':''), href:'#plans', on:{click:function(e){ e.preventDefault(); show(p.k); }}},[
    isAll ? el('span',{class:'av all',text:'★'}) : avatar(p.name),
    el('span',{class:'pinfo'},[el('b',{text:p.name}),
      el('small',{text: isAll ? p.posts+(p.posts===1?' plan':' plans') : (p.posts>1?p.posts+' plans · ':'')+'active '+ago(p.last)})])
  ]);
}
function renderFeed(){
  var box=$('feed'), head=$('feedhead'); box.textContent=''; head.textContent='';
  var items=feed.items.filter(function(s){
    if(filter.post) return s.id===filter.post;
    return !filter.who || key(s.name)===filter.who;
  });
  var title = filter.post ? 'Plan' : filter.who ? 'Posts by '+(items[0]?items[0].name:'') : 'All plans · latest activity first';
  head.appendChild(el('h2',{text:title}));
  if(filter.post || filter.who) head.appendChild(el('a',{href:'#plans',on:{click:function(e){ e.preventDefault(); show(''); }}},['← All plans']));
  $('empty').hidden=feed.items.length>0;
  items.forEach(function(s){ box.appendChild(postCard(s)); });
}
function postCard(s){
  var cs=feed.comments.filter(function(c){ return c.submission_id===s.id; });
  var top=cs.filter(function(c){ return !c.parent_id; });
  var body=[el('h3',{text:s.title}), el('p',{},linky(s.summary))];
  if(s.plan){ body.push(el('div',{class:'plabel',text:'Illustration idea'})); body.push(el('p',{},linky(s.plan))); }
  if(s.formats) body.push(el('div',{},s.formats.split(', ').map(function(t){ return el('span',{class:'tag',text:t}); })));
  if(s.question) body.push(el('div',{class:'helpme'},['🙋 Would like help with: '].concat(linky(s.question))));
  var comments=el('div',{class:'pcomments'});
  top.forEach(function(c){ comments.appendChild(comment(c, s.id, cs.filter(function(r){ return r.parent_id===c.id; }))); });
  comments.appendChild(commentForm(s.id, null, 'Write a comment…'));
  var active = s.last_activity && s.last_activity!==s.created_at ? ' · last comment '+ago(s.last_activity) : '';
  return el('article',{class:'post',id:'post-'+s.id},[
    el('header',{class:'ph'},[
      avatar(s.name),
      el('div',{class:'who'},[
        el('div',{},[el('a',{class:'pname',href:'#plans',text:s.name,on:{click:function(e){ e.preventDefault(); show(key(s.name)); }}}),
          s.is_facilitator?el('span',{class:'badge',style:'margin-left:6px',text:'Facilitator'}):null]),
        el('div',{class:'ptime',text:(s.pinned?'📌 Pinned · ':'')+'Shared '+ago(s.created_at)+active})
      ]),
      IS_FAC ? el('button',{class:'pdel',type:'button',on:{click:function(){
        if(confirm('Delete this plan and all its comments?')) api('/api/submissions/'+s.id,{method:'DELETE'}).then(loadFeed);
      }}},['Delete']) : null
    ]),
    el('div',{class:'pbody'},body),
    s.has_sketch ? el('a',{href:'/img/'+s.id,target:'_blank'},[el('img',{class:'pimg',src:'/img/'+s.id,loading:'lazy',alt:'Sketch by '+s.name})]) : null,
    el('div',{class:'pstats',text:'💬 '+cs.length+(cs.length===1?' comment':' comments')}),
    comments
  ]);
}
function refreshPost(sid){
  api('/api/submissions/'+sid).then(function(j){
    var old=$('post-'+sid); if(!old) return;
    if(!j.ok){ old.remove(); return; }
    feed.comments=feed.comments.filter(function(c){ return c.submission_id!==sid; })
      .concat(j.comments.map(function(c){ c.submission_id=sid; return c; }));
    var s=feed.items.filter(function(x){ return x.id===sid; })[0];
    if(s && j.comments.length) s.last_activity=j.comments.reduce(function(m,c){ return c.created_at>m?c.created_at:m; }, s.created_at);
    old.replaceWith(postCard(s||j.item));
    renderPeople();
  });
}
function comment(c, sid, replies){
  var holder=el('div',{});
  var main=el('div',{class:'cmain'},[
    el('div',{class:'bubble'},[el('b',{text:c.name}), c.is_facilitator?el('span',{class:'badge',text:'Facilitator'}):null, c.body?el('div',{class:'body'},linky(c.body)):null,
      c.has_image?el('a',{href:'/cimg/'+c.id,target:'_blank'},[el('img',{class:'cimg',src:'/cimg/'+c.id,loading:'lazy',alt:'Image from '+c.name})]):null]),
    el('div',{class:'acts'},[
      el('button',{type:'button',on:{click:function(){
        if(holder.firstChild){ holder.textContent=''; return; }
        holder.appendChild(commentForm(sid, c.parent_id||c.id, 'Reply to '+c.name+'…', true));
      }}},['Reply']),
      IS_FAC?el('button',{type:'button',class:'del',on:{click:function(){
        if(confirm('Delete this comment'+(replies&&replies.length?' and its replies':'')+'?')) api('/api/comments/'+c.id,{method:'DELETE'}).then(function(){ refreshPost(sid); });
      }}},['Delete']):null,
      el('span',{text:ago(c.created_at)})
    ]),
    holder
  ]);
  if(replies && replies.length){
    var rl=el('div',{class:'replies'});
    replies.forEach(function(r){ rl.appendChild(comment(r, sid, null)); });
    main.appendChild(rl);
  }
  return el('div',{class:'cm'},[avatar(c.name,'sm'), main]);
}
function commentForm(sid, parent, placeholder, focus){
  var saved=localStorage.getItem('lgip-name')||'';
  var name=el('input',{type:'text',placeholder:IS_FAC?'Your name':'Your name (pick from the list)',maxlength:80,autocomplete:'off'}); name.value=saved;
  var whoName=el('b',{text:saved});
  var who=el('div',{class:'as'},['Commenting as ', whoName, ' · ',
    el('a',{href:'#',on:{click:function(e){ e.preventDefault(); who.hidden=true; npWrap.hidden=false; name.value=''; name.focus(); }}},[IS_FAC?'change':'not you?'])]);
  var npWrap=el('div',{class:'np'},[name]);
  if(!IS_FAC) namePicker(name);
  function setWho(ok){ who.hidden=!ok; npWrap.hidden=ok; }
  setWho(!!saved);
  if(saved && !IS_FAC) getNames().then(function(){ var n=findName(saved); if(n){ name.value=n.name; whoName.textContent=n.name; } setWho(!!n); });
  var body=el('textarea',{placeholder:placeholder,maxlength:1500,rows:1});
  var err=el('p',{class:'err',hidden:true});
  var btn=el('button',{class:'btn small',type:'submit'},[parent?'Reply':'Post']);
  var image='';
  var fileIn=el('input',{type:'file',accept:'image/*'});
  var attach=el('label',{class:'attach',title:'Add an image','aria-label':'Add an image'},[fileIn,'📷']);
  var prev=el('div',{class:'cprev',hidden:true});
  fileIn.addEventListener('change', function(){
    var fl=this.files[0]; this.value=''; if(!fl) return;
    shrinkImage(fl, function(d){
      if(!d){ err.textContent='Could not read that image. Try a JPG or PNG.'; err.hidden=false; return; }
      image=d; err.hidden=true; prev.textContent='';
      prev.appendChild(el('img',{src:d,alt:'Image to post'}));
      prev.appendChild(el('button',{type:'button','aria-label':'Remove image',on:{click:function(){ image=''; prev.textContent=''; prev.hidden=true; }}},['×']));
      prev.hidden=false;
    });
  });
  var f=el('form',{class:'cform'},[who, npWrap, prev, el('div',{class:'crow'},[attach, body, btn]), err]);
  f.addEventListener('submit', function(e){
    e.preventDefault(); err.hidden=true;
    if(!IS_FAC){ var n=findName(name.value); if(!n){ err.textContent='Pick your name from the list. Not there? Share your plan first in the Share your plan tab.'; err.hidden=false; setWho(false); return; } name.value=n.name; }
    if(!name.value.trim() || (!body.value.trim() && !image)){ err.textContent='Please add your name and a comment or an image.'; err.hidden=false; if(!name.value.trim()) setWho(false); return; }
    btn.disabled=true;
    api('/api/comments',{method:'POST',body:JSON.stringify({submission_id:sid,parent_id:parent,name:name.value,body:body.value,image:image,key:KEY})}).then(function(j){
      btn.disabled=false;
      if(!j.ok){ err.textContent=j.error||'Could not post. Try again.'; err.hidden=false; return; }
      localStorage.setItem('lgip-name', name.value.trim());
      refreshPost(sid);
    });
  });
  if(focus) setTimeout(function(){ body.focus(); }, 0);
  return f;
}

// ---------- name picker (students pick a name that has shared a plan) ----------
var NAMES=null, namesP=null;
function getNames(){
  if(!namesP) namesP=fetch('/api/names').then(function(r){ return r.json(); }).then(function(j){ NAMES=j.items||[]; return NAMES; }, function(){ namesP=null; return []; });
  return namesP;
}
function findName(v){ v=(v||'').trim().toLowerCase(); if(!v) return null; return (NAMES||[]).filter(function(n){ return n.name.toLowerCase()===v; })[0]||null; }
function namePicker(input, onPick){
  var list=el('div',{class:'np-list',hidden:true}); input.parentNode.appendChild(list);
  var items=[], idx=-1;
  function hi(i){ idx=i; [].forEach.call(list.querySelectorAll('button'), function(x,k){ x.classList.toggle('on', k===idx); if(k===idx) x.scrollIntoView({block:'nearest'}); }); }
  function show(){
    var q=input.value.trim().toLowerCase(); list.textContent=''; idx=-1;
    if(!q){ list.hidden=true; return; }
    items=(NAMES||[]).filter(function(n){ var l=n.name.toLowerCase(); return l.indexOf(q)===0 || l.indexOf(' '+q)>-1; })
      .concat((NAMES||[]).filter(function(n){ var l=n.name.toLowerCase(); return l.indexOf(q)>0 && l.indexOf(' '+q)<0; })).slice(0,8);
    if(!items.length) list.appendChild(el('div',{class:'np-none',text:'No match. Share your plan first in the ✏️ Share your plan tab, then your name shows up here.'}));
    items.forEach(function(n){ list.appendChild(el('button',{type:'button',on:{mousedown:function(e){ e.preventDefault(); pick(n); }}},[avatar(n.name,'sm'), el('span',{},[n.name, el('small',{text:n.title||''})])])); });
    list.hidden=false;
  }
  function pick(n){ input.value=n.name; list.hidden=true; if(onPick) onPick(n); }
  input.addEventListener('input', function(){ getNames().then(show); if(onPick) onPick(findName(input.value)); });
  input.addEventListener('focus', function(){ getNames().then(show); });
  input.addEventListener('blur', function(){ setTimeout(function(){ list.hidden=true; var n=findName(input.value); if(n) input.value=n.name; if(onPick) onPick(n); },150); });
  input.addEventListener('keydown', function(e){
    if(list.hidden || !items.length) return;
    if(e.key==='ArrowDown'){ e.preventDefault(); hi(Math.min(idx+1, items.length-1)); }
    else if(e.key==='ArrowUp'){ e.preventDefault(); hi(Math.max(idx-1, 0)); }
    else if(e.key==='Enter' && idx>-1){ e.preventDefault(); pick(items[idx]); }
    else if(e.key==='Escape'){ list.hidden=true; }
  });
}

// ---------- activities ----------
var HEROES=[
  {k:'model', i:'🧪', t:'A real model', d:'people look, touch, try', lay:5},
  {k:'compare', i:'⚖️', t:'Two things compared', d:'before vs after', lay:2},
  {k:'process', i:'➡️', t:'A process', d:'steps or change over time', lay:3},
  {k:'parts', i:'🔍', t:'One object, many parts', d:'a device, structure, map', lay:4},
  {k:'grid', i:'🗺️', t:'Many sites or tests', d:'same test, many places', lay:6},
  {k:'story', i:'💬', t:'A story', d:'a character, comic or animation', lay:7},
  {k:'picture', i:'🖼️', t:'One big picture', d:'a strong image + short panels', lay:1}];
var LAYOUTS={
  1:{t:'Classic', d:'Question title, one big picture (40 to 50% of the space), then 3 or 4 short panels: Why, How, What.'},
  2:{t:'Before vs after', d:'Two pictures side by side, same size, same angle. The difference is your result.'},
  3:{t:'Journey', d:'Numbered steps, one picture and one line each. Your result is the last, biggest step.'},
  4:{t:'Call-outs', d:'One big object in the middle with labels pointing to its parts.'},
  5:{t:'Model + card', d:'Your real model is the hero. Next to it, a small card: question, 3 short lines, one chart.'},
  6:{t:'Grid', d:'The same small chart for each site or test, so the pattern jumps out.'},
  7:{t:'Comic', d:'4 to 6 panels with a character, one idea per panel. Also a plan for an animation.'}};
// Wireframes (60x80 portrait): t = title, h = hero, p = panel, l = line, c = circle
var WF={
  1:[['t',4,4,52,8],['h',4,15,52,34],['p',4,52,25,11],['p',31,52,25,11],['p',4,65,25,11],['p',31,65,25,11]],
  2:[['t',4,4,52,8],['h',4,15,25,42],['h',31,15,25,42],['p',4,60,25,16],['p',31,60,25,16]],
  3:[['t',4,4,52,8],['p',4,15,52,10],['p',4,28,52,10],['p',4,41,52,10],['h',4,54,52,22]],
  4:[['t',4,4,52,8],['l',16,22,22,38],['l',44,22,38,38],['l',16,70,22,54],['l',44,70,38,54],['c',30,46,15],['p',2,18,14,8],['p',44,18,14,8],['p',2,66,14,8],['p',44,66,14,8]],
  5:[['h',4,4,32,72],['t',39,18,18,8],['p',39,28,18,7],['p',39,37,18,7],['p',39,46,18,14]],
  6:[['t',4,4,52,8],['p',4,15,16,18],['p',22,15,16,18],['p',40,15,16,18],['p',4,36,16,18],['h',22,36,16,18],['p',40,36,16,18],['p',4,57,16,18],['p',22,57,16,18],['p',40,57,16,18]],
  7:[['t',4,4,52,8],['p',4,15,25,19],['p',31,15,25,19],['p',4,37,25,19],['p',31,37,25,19],['p',4,59,25,17],['h',31,59,25,17],['c',12,24,3],['c',39,46,3]]};
function wfSvg(n,w){
  var s='<svg class="wf" viewBox="0 0 60 80" width="'+w+'" height="'+Math.round(w*4/3)+'" aria-hidden="true"><rect class="bg" x="0.5" y="0.5" width="59" height="79" rx="3"/>';
  (WF[n]||[]).forEach(function(r){
    if(r[0]==='l') s+='<line class="l" x1="'+r[1]+'" y1="'+r[2]+'" x2="'+r[3]+'" y2="'+r[4]+'"/>';
    else if(r[0]==='c') s+='<circle class="h" cx="'+r[1]+'" cy="'+r[2]+'" r="'+r[3]+'"/>';
    else s+='<rect class="'+r[0]+'" x="'+r[1]+'" y="'+r[2]+'" width="'+r[3]+'" height="'+r[4]+'" rx="1.5"/>';
  });
  return s+'</svg>';
}
function wfEl(n,w){ var x=document.createElement('span'); x.innerHTML=wfSvg(n,w); return x.firstChild; }
var aMine=null;
function showMine(n){
  aMine=n; var box=$('a-mine'); box.textContent='';
  if(n) box.appendChild(el('div',{class:'mine'},[avatar(n.name,'sm'), el('div',{},[el('b',{text:n.title||'Your plan'}), el('small',{text:'Your shared plan'+(n.formats?' · '+n.formats:'')})])]));
}
(function initActivity(){
  var hb=$('a-heroes');
  HEROES.forEach(function(h){ hb.appendChild(el('label',{class:'tile'},[el('input',{type:'radio',name:'a-hero',value:h.k,on:{change:suggest}}), el('span',{},[el('i',{text:h.i}), el('b',{text:h.t}), el('small',{text:h.d})])])); });
  var lp=$('a-layouts');
  Object.keys(LAYOUTS).forEach(function(n){ lp.appendChild(el('label',{class:'tile','data-lay':n},[el('input',{type:'radio',name:'a-layout',value:n,on:{change:layDesc}}), el('span',{},[wfEl(n,54), el('b',{text:LAYOUTS[n].t})])])); });
  namePicker($('a-name'), showMine);
  getNames().then(function(){
    var s=null; try{ s=JSON.parse(localStorage.getItem('lgip-act1')||'null'); }catch(e){}
    if(s && s.data && s.data.why!==undefined) fillActivity(s);
    var n=findName($('a-name').value||localStorage.getItem('lgip-name')); if(n){ $('a-name').value=n.name; showMine(n); }
  });
})();
function heroOf(k){ return HEROES.filter(function(h){ return h.k===k; })[0]; }
function radioVal(n){ var x=document.querySelector('input[name="'+n+'"]:checked'); return x?x.value:''; }
function layDesc(){ var n=radioVal('a-layout'); $('a-laydesc').textContent=n?LAYOUTS[n].t+': '+LAYOUTS[n].d:''; }
function suggest(){
  var h=heroOf(radioVal('a-hero'));
  [].forEach.call(document.querySelectorAll('#a-layouts .badge'), function(x){ x.remove(); });
  if(!h) return;
  var t=document.querySelector('#a-layouts [data-lay="'+h.lay+'"]');
  if(t){ t.appendChild(el('em',{class:'badge',text:'✨ fits'})); t.querySelector('input').checked=true; layDesc(); }
}
function collectActivity(){
  var v=function(id){ return $(id).value.trim(); };
  return { name:v('a-name'), data:{ project:aMine?aMine.title:'', why:v('a-why'), how:v('a-how'), what:v('a-what'), hero:radioVal('a-hero'), herodesc:v('a-herodesc'), layout:radioVal('a-layout') } };
}
function fillActivity(s){
  var d=s.data||{}; var set=function(id,val){ if(typeof val==='string') $(id).value=val; };
  set('a-name',s.name); set('a-why',d.why); set('a-how',d.how); set('a-what',d.what); set('a-herodesc',d.herodesc);
  var ck=function(n,val){ var x=document.querySelector('input[name="'+n+'"][value="'+val+'"]'); if(x) x.checked=true; };
  ck('a-hero',d.hero); suggest(); if(d.layout){ ck('a-layout',d.layout); layDesc(); }
}
function planCard(s){
  var d=s.data||{}, h=heroOf(d.hero), L=LAYOUTS[d.layout];
  var how=Array.isArray(d.how)?d.how.join(', '):(d.how||'');
  var col=function(t,body){ return el('div',{class:'col'},[el('h4',{text:t}), el('div',{text:body||''})]); };
  return el('div',{class:'pplan'},[
    el('div',{class:'pt'},[el('small',{text:s.name||''}), el('h3',{text:d.project||'My poster plan'})]),
    el('div',{class:'pb'},[el('div',{class:'pgrid'},[
      L?el('div',{class:'pwf'},[wfEl(d.layout,96), el('b',{text:L.t})]):el('span'),
      el('div',{},[
        el('div',{class:'hero-box'},[el('div',{class:'plabel',style:'margin-top:0',text:'Hero · the biggest thing'}), el('b',{text:(h?h.i+' ':'')+(d.herodesc||(h?h.t:''))})]),
        el('div',{class:'wwh'},[col('❓ Why',d.why), col('🔧 How',how), col('💡 What',d.what)])
      ])])])]);
}
$('af').addEventListener('submit', function(e){
  e.preventDefault();
  var s=collectActivity(), err=$('a-err'), miss=[]; err.hidden=true;
  var n=findName(s.name);
  if(!n) miss.push('your name (pick it from the list)'); else s.name=n.name;
  if(!s.data.why) miss.push('Why'); if(!s.data.how) miss.push('How'); if(!s.data.what) miss.push('What'); if(!s.data.hero) miss.push('your hero'); if(!s.data.herodesc) miss.push('what exactly your hero is'); if(!s.data.layout) miss.push('a layout');
  if(miss.length){ err.textContent='Please add '+miss.join(', ')+'.'; err.hidden=false; err.scrollIntoView({block:'center'}); return; }
  var btn=$('a-btn'); btn.disabled=true; btn.textContent='Saving…';
  api('/api/activity/plan1',{method:'POST',body:JSON.stringify({name:s.name,data:s.data,website:document.querySelector('#af .hp').value})}).then(function(j){
    btn.disabled=false; btn.textContent='See my poster plan';
    if(!j.ok){ err.textContent=j.error||'Could not save. Please try again.'; err.hidden=false; return; }
    localStorage.setItem('lgip-act1', JSON.stringify(s)); localStorage.setItem('lgip-name', s.name);
    showPlan(s);
  }, function(){ btn.disabled=false; btn.textContent='See my poster plan'; err.textContent='Could not save. Please try again.'; err.hidden=false; });
});
function showPlan(s){ var c=$('a-card'); c.textContent=''; c.appendChild(planCard(s)); $('af').hidden=true; $('a-done').hidden=false; window.scrollTo(0,0); }
$('a-edit').addEventListener('click', function(e){ e.preventDefault(); $('a-done').hidden=true; $('af').hidden=false; });
function loadActivityAnswers(){
  if(!IS_FAC) return;
  api('/api/activity/plan1').then(function(j){
    if(!j.ok) return; $('a-fac').hidden=false; $('a-count').textContent='('+j.items.length+')';
    var box=$('a-list'); box.textContent='';
    if(!j.items.length) box.appendChild(el('p',{class:'opt',text:'No answers yet.'}));
    j.items.forEach(function(x){ box.appendChild(el('div',{style:'margin-bottom:14px'},[planCard(x), el('div',{class:'opt',style:'font-size:12px;margin-top:4px',text:'Updated '+ago(x.updated_at)})])); });
  });
}

// ---------- routing ----------
function route(){
  var h=location.hash||'#share', m=h.match(/^#p[/]([0-9]+)$/);
  var view = (m || h==='#plans') ? 'plans' : h==='#activity' ? 'activity' : 'share';
  ['share','plans','activity'].forEach(function(v){ $('v-'+v).classList.toggle('on', v===view); $('t-'+v).classList.toggle('on', v===view); });
  if(view==='activity') loadActivityAnswers();
  document.body.classList.toggle('is-wide', view==='plans');
  if(view==='plans'){ filter={who:'', post:m?+m[1]:0}; loadFeed(); }
}
window.addEventListener('hashchange', route);
ready.then(route);
})();
</script>
</body>
</html>`;
