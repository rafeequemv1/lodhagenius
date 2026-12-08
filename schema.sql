CREATE TABLE IF NOT EXISTS submissions (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  name TEXT NOT NULL,
  grp TEXT NOT NULL,
  title TEXT NOT NULL,
  summary TEXT NOT NULL,
  formats TEXT,
  plan TEXT NOT NULL,
  question TEXT,
  sketch TEXT,               -- data:image/... URL, or "builtin:welcome" for the pinned post's illustration
  pinned INTEGER NOT NULL DEFAULT 0,
  is_facilitator INTEGER NOT NULL DEFAULT 0
);

CREATE TABLE IF NOT EXISTS comments (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  submission_id INTEGER NOT NULL,
  parent_id INTEGER,
  name TEXT NOT NULL,
  body TEXT NOT NULL,
  is_facilitator INTEGER NOT NULL DEFAULT 0
);

CREATE INDEX IF NOT EXISTS comments_by_submission ON comments (submission_id, id);
