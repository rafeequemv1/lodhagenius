# Illustrating your Science: pre-workshop form

Throwaway form for the LGIP Advanced Science Circle workshop (19–20 Dec 2026).
Students describe their project and illustration plan (optional sketch photo); no sign-in.

- One Cloudflare Worker (`src/worker.js`) + one D1 database (`schema.sql`).
- Student form: `/`
- Facilitator view: `/admin?key=ADMIN_KEY`, CSV export: `/admin.csv?key=ADMIN_KEY`

## Deploy

```bash
npx wrangler d1 execute lgip-illustration-2026 --remote --file schema.sql
npx wrangler secret put ADMIN_KEY
npx wrangler deploy
```

## After the event

Download the CSV, then delete the Worker and the D1 database
(`npx wrangler delete` and `npx wrangler d1 delete lgip-illustration-2026`).
