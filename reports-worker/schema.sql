CREATE TABLE IF NOT EXISTS reports (
  report_id TEXT PRIMARY KEY,
  report_json TEXT NOT NULL,
  received INTEGER NOT NULL,
  stored_size INTEGER NOT NULL,
  stored_sha256 TEXT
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
  received INTEGER NOT NULL
);
