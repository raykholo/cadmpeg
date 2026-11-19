CREATE TABLE registrations (
 kind TEXT NOT NULL CHECK(kind IN ('pair','project')),
 key TEXT NOT NULL,
 discord_user_id TEXT NOT NULL,
 token TEXT NOT NULL UNIQUE,
 file_name TEXT, step_name TEXT, title TEXT, received TEXT,
 has_step INTEGER CHECK(has_step IN (0,1)),
 created TEXT NOT NULL,
 PRIMARY KEY(kind,key,discord_user_id)
);
CREATE TABLE snapshots (
 id INTEGER PRIMARY KEY AUTOINCREMENT,
 card TEXT NOT NULL,
 stored_at TEXT NOT NULL,
 json TEXT NOT NULL,
 hash TEXT NOT NULL,
 write_id TEXT NOT NULL UNIQUE
);
CREATE INDEX snapshots_card ON snapshots(card,id);
CREATE TABLE events (
 id INTEGER PRIMARY KEY AUTOINCREMENT,
 card TEXT NOT NULL,
 discord_user_id TEXT NOT NULL,
 milestone TEXT NOT NULL,
 numbers TEXT NOT NULL,
 at TEXT NOT NULL,
 delivered_at TEXT
);
CREATE INDEX events_pending ON events(delivered_at,id);
CREATE TABLE loss_links (code TEXT PRIMARY KEY, title TEXT NOT NULL, url TEXT NOT NULL);
