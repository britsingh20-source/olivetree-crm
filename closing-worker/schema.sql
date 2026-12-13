-- Olivetree Closing Desk — D1 schema
CREATE TABLE IF NOT EXISTS leads (
  id         TEXT PRIMARY KEY,
  phone      TEXT UNIQUE,
  data       TEXT NOT NULL,
  updated_at TEXT NOT NULL
);
CREATE TABLE IF NOT EXISTS seen_meta_leads (
  meta_id TEXT PRIMARY KEY
);
CREATE TABLE IF NOT EXISTS pin_fails (
  ip TEXT PRIMARY KEY,
  n  INTEGER NOT NULL,
  until INTEGER NOT NULL
);
