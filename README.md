# Illustrating your Science: pre-workshop form

Throwaway form for the LGIP Advanced Science Circle workshop (19–20 Dec 2026).
Students share their project and illustration plan (optional sketch photo), then browse
everyone's plans and comment or reply. No sign-in.

- One Cloudflare Worker (`src/worker.js`) + one D1 database (`schema.sql`).
- Student page: `/` (tabs: Share your plan, Everyone's plans)
- Logos: `logos/`, served at `/logo/<name>.png` (the Worker fetches them from this repo at a pinned commit)
- Facilitator mode: open `/?key=ADMIN_KEY` once (Facilitator badge on comments, delete, CSV)

## Deploy

```bash
npx wrangler d1 execute lgip-illustration-2026 --remote --file schema.sql
npx wrangler secret put ADMIN_KEY
npx wrangler deploy
```

## After the event

Download the CSV, then delete the Worker and the D1 database
(`npx wrangler delete` and `npx wrangler d1 delete lgip-illustration-2026`).
