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
  sketch TEXT,               -- data:image/... URL of the sketch photo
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
  is_facilitator INTEGER NOT NULL DEFAULT 0,
  image TEXT                 -- optional data:image/... URL attached to the comment
);

CREATE INDEX IF NOT EXISTS comments_by_submission ON comments (submission_id, id);

-- Facilitator's draft comments, reviewed and posted from /review
CREATE TABLE IF NOT EXISTS drafts (
  submission_id INTEGER PRIMARY KEY,
  body TEXT NOT NULL,
  posted_at TEXT,
  comment_id INTEGER
);

-- Facilitator's draft replies to each "Would like help with" question
CREATE TABLE IF NOT EXISTS help_drafts (
  submission_id INTEGER PRIMARY KEY,
  body TEXT NOT NULL,
  posted_at TEXT,
  comment_id INTEGER
);

-- Activities (e.g. plan1: Why / How / What poster plan); one row per student per activity
CREATE TABLE IF NOT EXISTS activity_responses (
  id INTEGER PRIMARY KEY AUTOINCREMENT,
  created_at TEXT NOT NULL DEFAULT (datetime('now')),
  updated_at TEXT NOT NULL DEFAULT (datetime('now')),
  activity TEXT NOT NULL,
  name TEXT NOT NULL,
  name_key TEXT NOT NULL,
  data TEXT NOT NULL,
  UNIQUE (activity, name_key)
);
