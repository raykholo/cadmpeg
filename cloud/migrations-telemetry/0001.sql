CREATE TABLE raw (
  install_id TEXT NOT NULL,
  day TEXT NOT NULL,
  received_day TEXT NOT NULL,
  report TEXT NOT NULL,
  metrics TEXT NOT NULL,
  PRIMARY KEY(install_id,day)
);
CREATE TABLE requests (
  install_id TEXT NOT NULL,
  day TEXT NOT NULL,
  n INTEGER NOT NULL,
  PRIMARY KEY(install_id,day)
);
CREATE TABLE budget (
  day TEXT PRIMARY KEY,
  n INTEGER NOT NULL
);
CREATE TABLE aggregates (
  day TEXT NOT NULL,
  format TEXT NOT NULL,
  entry_point TEXT NOT NULL,
  outcome TEXT NOT NULL,
  conversions INTEGER NOT NULL,
  loss_codes TEXT NOT NULL,
  size_bytes TEXT NOT NULL,
  elapsed_ms TEXT NOT NULL,
  PRIMARY KEY(day,format,entry_point,outcome)
);
CREATE INDEX raw_day ON raw(day);
CREATE TABLE storage_budget (
  id INTEGER PRIMARY KEY CHECK(id=1),
  bytes INTEGER NOT NULL
);
INSERT INTO storage_budget VALUES (1,0);
CREATE TRIGGER raw_storage_insert AFTER INSERT ON raw BEGIN
  UPDATE storage_budget
  SET bytes=bytes+length(CAST(NEW.report AS BLOB))+length(CAST(NEW.metrics AS BLOB))+128
  WHERE id=1;
  SELECT CASE
    WHEN (SELECT bytes FROM storage_budget WHERE id=1)>3000000000
    THEN RAISE(ABORT,'storage budget')
  END;
END;
CREATE TRIGGER raw_storage_update AFTER UPDATE ON raw BEGIN
  UPDATE storage_budget
  SET bytes=bytes+length(CAST(NEW.report AS BLOB))+length(CAST(NEW.metrics AS BLOB))
    -length(CAST(OLD.report AS BLOB))-length(CAST(OLD.metrics AS BLOB))
  WHERE id=1;
  SELECT CASE
    WHEN (SELECT bytes FROM storage_budget WHERE id=1)>3000000000
    THEN RAISE(ABORT,'storage budget')
  END;
END;
CREATE TRIGGER raw_storage_delete AFTER DELETE ON raw BEGIN
  UPDATE storage_budget
  SET bytes=bytes-length(CAST(OLD.report AS BLOB))-length(CAST(OLD.metrics AS BLOB))-128
  WHERE id=1;
END;
