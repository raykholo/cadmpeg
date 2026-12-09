# Report intake Worker

Plain JavaScript Worker with Workers KV for intake bytes and D1 for receipts, claims,
and quotas. This directory implements the Worker portion of the report endpoint
contract. The portal, app, bot, and VM puller are separate.

Run `npm ci` and `npm test` from this directory. Dependencies are pinned in the existing
lockfile. Tests use Miniflare's Node API, ephemeral local KV and D1, synthetic inputs,
and limiter stand-ins. Outbound requests are denied. Miniflare requires permission to
listen on localhost; a sandbox that denies that operation cannot run these tests.

## Submit and pull

`POST /api/reports` accepts multipart parts `report`, then optional `bundle`. The report
is schema 1 JSON, including the required lower-case SHA-256 `claim_hash`. Unknown fields
are refused. Consent is `summary` or `bundle`. ZIP and gzip bundles must match their
declared MIME type, magic bytes, size, and SHA-256. Nothing is unpacked.

The entire multipart request is capped at 25 MiB, including multipart overhead. Both
Content-Length and streamed bytes are checked before multipart parsing. KV values
cannot exceed 25 MiB. Report JSON is capped at 16 KiB. Rejections are JSON with
`Cache-Control: no-store`; infrastructure failures return a generic 503 without
exception details. Other methods and paths give 404.

A successful submit returns `{ "report_id": "…", "received": <unix seconds> }`.
A retry with the same parsed report JSON returns 200 with the same body. Key order and
JSON whitespace do not change report identity. A changed report with the same id
returns 409.

The private API requires `Authorization: Bearer <PULL_TOKEN>`:

- `GET /internal/reports?limit=50`: oldest intake records first, with `stored_size` and
  `stored_sha256`. Limits range from 1 to 200.
- `GET /internal/reports/<id>/bundle`: attachment download. Returns 404 when KV does
  not have the value yet; KV reads can lag, so the puller retries on its next run.
- `DELETE /internal/reports/<id>`: removes the intake record and KV value and lowers
  storage usage. Claims and receipt fingerprints survive the pull.
- `POST /internal/reports/<id>/claim`, JSON `{ "code": "…" }`: single-use claim. The
  code is the first ten uppercase base32 characters of SHA-256 of `claim-code:` followed
  by the claim hash. Five failed attempts lock it. All failures give the same 404.
  A successful claim removes the claim row and returns `{ "claimed": true }`.
- `DELETE /internal/reports/<id>/all`: removes intake bytes, claims, and retry receipts.

Claim hashes never appear in internal responses. Wrong bearer credentials receive the
same 404 as unknown ids and paths. Bearer and claim code comparisons use fixed-length
digest comparisons. There is no public lookup route.

## Free-plan limits and cleanup

This Worker uses only the Cloudflare free plan. Workers KV allows values up to 25 MiB,
1,000 writes per day, 1,000 deletes per day, 100,000 reads per day, 1,000 list requests
per day, and 1 GB of stored data. Bundles use binding `BUNDLES_KV`, with the report id
as the key and `expirationTtl: 604800` (seven days). D1 keeps the running byte total.
The other free-plan request, CPU, and D1 quotas still apply.

The intake binding limits bursts to five per minute; a D1 counter enforces five per
UTC hour per IP. Only hashes of IPs scoped to their time window are stored; old
counters are removed. D1 atomically enforces 200 reports and 900 MiB per UTC day.
Removing accepted bytes does not restore the daily allowance. Storage refusals
prevent crossing 90% of `STORAGE_LIMIT_BYTES`, set to `943718400` (900 MiB), and
refuse new reports when usage is already at that threshold.

`REPORTS_ENABLED` must be exactly `1` to accept reports. Change that variable and
deploy to pause intake. 429 and 503 replies include `Retry-After`.
Optional `ALERT_WEBHOOK_URL` sends a generic refusal notice at most once per hour,
shared across storage and daily-cap refusals, without submitted content.

The cron runs every 15 minutes. KV expires values after seven days; cron removes
report rows that old and releases their storage accounting. It removes claim rows
after 90 days. Nonsecret receipt fingerprints permit retries after pulling or claiming;
they expire after 90 days once the intake record is gone.

## Deployment

`deploy.sh` is for a separate, explicit deployment step. It requires
`$SECRETS_DIR/cloudflare-dutchman-token` (`SECRETS_DIR` defaults to `~/.config/fixtures-secrets`), Node, OpenSSL, installed dependencies, and SSH
access to the configured VM alias. The API token needs these account permissions:
Workers Scripts: Edit, Workers KV Storage: Edit, D1: Edit, and Account Settings: Read.
If multiple accounts are available, set `CLOUDFLARE_ACCOUNT_ID` before running it.

The script creates or reuses the KV namespace and database, reapplies the idempotent
schema, fills the namespace, database, and rate-limit ids in `wrangler.toml`, creates
the local pull token only if absent, installs the Worker secret through stdin, and
deploys. It then installs the token and URL environment file on the VM and enables
`fixture-reports-pull.timer`. The VM file contains `FIXTURE_REPORTS_URL`.
Secrets are never printed or passed as command arguments; the local pull token and
remote token and environment files use mode 600. Repeated deployment reuses resources
and the pull token. `ALERT_WEBHOOK_URL` is optional and configured separately as a secret.
