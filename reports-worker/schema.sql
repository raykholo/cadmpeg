CREATE TABLE IF NOT EXISTS reports (
  report_id TEXT PRIMARY KEY,
  report_json TEXT NOT NULL,
  received INTEGER NOT NULL,
  stored_size INTEGER NOT NULL,
  stored_sha256 TEXT,
  object_key TEXT
);
CREATE TABLE IF NOT EXISTS storage (id INTEGER PRIMARY KEY CHECK(id = 1), total INTEGER NOT NULL);
INSERT OR IGNORE INTO storage VALUES (1, 0);
CREATE TABLE IF NOT EXISTS daily (day TEXT PRIMARY KEY, reports INTEGER NOT NULL, bytes INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS alerts (id INTEGER PRIMARY KEY CHECK(id = 1), sent INTEGER NOT NULL);
CREATE TRIGGER IF NOT EXISTS report_insert AFTER INSERT ON reports BEGIN
  UPDATE storage SET total = total + NEW.stored_size WHERE id = 1;
  INSERT INTO daily VALUES (date(NEW.received, 'unixepoch'), 1, NEW.stored_size)
    ON CONFLICT(day) DO UPDATE SET reports = reports + 1, bytes = bytes + NEW.stored_size;
END;
CREATE TRIGGER IF NOT EXISTS report_delete AFTER DELETE ON reports BEGIN
  UPDATE storage SET total = total - OLD.stored_size WHERE id = 1;
END;
CREATE TABLE IF NOT EXISTS ip_limits (key TEXT PRIMARY KEY, hour INTEGER NOT NULL, count INTEGER NOT NULL);
CREATE TABLE IF NOT EXISTS receipts (
  report_id TEXT PRIMARY KEY, report_hash TEXT NOT NULL, received INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS claims (
  report_id TEXT PRIMARY KEY, claim_hash TEXT NOT NULL,
  code_used INTEGER NOT NULL DEFAULT 0, code_tries INTEGER NOT NULL DEFAULT 0,
  upload_secret_hash TEXT, upload_used INTEGER NOT NULL DEFAULT 0,
  received INTEGER NOT NULL, upload_expires INTEGER NOT NULL
);
CREATE TABLE IF NOT EXISTS file_sessions (
  report_id TEXT PRIMARY KEY REFERENCES reports(report_id) ON DELETE CASCADE,
  object_key TEXT NOT NULL, upload_id TEXT, size INTEGER NOT NULL, sha256 TEXT NOT NULL,
  expires INTEGER NOT NULL, day TEXT NOT NULL, state TEXT NOT NULL DEFAULT 'starting'
);
CREATE TABLE IF NOT EXISTS file_parts (
  report_id TEXT NOT NULL REFERENCES file_sessions(report_id) ON DELETE CASCADE,
  part INTEGER NOT NULL, etag TEXT, PRIMARY KEY(report_id, part)
);
CREATE TRIGGER IF NOT EXISTS file_reserve AFTER INSERT ON file_sessions BEGIN
  UPDATE storage SET total = total + NEW.size WHERE id = 1;
  INSERT INTO daily VALUES (NEW.day, 0, NEW.size)
    ON CONFLICT(day) DO UPDATE SET bytes = bytes + NEW.size;
END;
CREATE TRIGGER IF NOT EXISTS file_release AFTER DELETE ON file_sessions BEGIN
  UPDATE storage SET total = total - OLD.size WHERE id = 1;
  UPDATE daily SET bytes = bytes - OLD.size WHERE day = OLD.day AND OLD.state != 'completed';
END;
