-- Contributor Linked Roles: one row per linked Discord user, so the daily cron can refresh their role connection.
-- refresh_token_enc is AES-GCM (iv || ciphertext, base64) under the LINKED_ROLES_KEY Worker secret. Nothing else is stored.
CREATE TABLE linked_roles (
  discord_id TEXT PRIMARY KEY,
  github_login TEXT NOT NULL,
  refresh_token_enc TEXT NOT NULL,
  updated_at INTEGER NOT NULL
);
CREATE INDEX linked_roles_updated ON linked_roles(updated_at);
