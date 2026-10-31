# Report intake Worker

Plain JavaScript Worker with R2 for intake bytes and D1 for receipts, claims, quotas,
and multipart reservations. This directory implements the Worker portion of the report
endpoint contract. The portal, app, bot, and VM puller are separate.

Run `npm ci` and `npm test` from this directory. Dependencies are pinned in the existing
lockfile. Tests use Miniflare's Node API, ephemeral local R2 and D1, synthetic inputs,
and limiter stand-ins. Outbound requests are denied. Miniflare requires permission to
listen on localhost; a sandbox that denies that operation cannot run these tests.

## Submit and pull

`POST /api/reports` accepts multipart parts `report`, then optional `bundle`. The report
is schema 1 JSON, including the required lower-case SHA-256 `claim_hash`. Unknown fields
are refused. Consent is `summary`, `bundle`, or `file`. ZIP and gzip bundles must match
their declared MIME type, magic bytes, size, and SHA-256. Nothing is unpacked.

The entire multipart request is capped at 25 MiB, including multipart overhead. Both
Content-Length and streamed bytes are checked before multipart parsing. Report JSON is
capped at 16 KiB. Rejections are JSON with `Cache-Control: no-store`; infrastructure
failures return a generic 503 without exception details. Other methods and paths give 404.

A successful submit returns `report_id`, `received`, and a fresh 256-bit `upload_secret`.
A retry with the same parsed report JSON returns 200, keeps the original receipt, and
replaces the prior secret. Key order and JSON whitespace do not change report identity.
A changed report with the same id returns 409. The Worker stores only the secret hash.
Completed uploads cannot be restarted by resubmitting the report.

The private API requires `Authorization: Bearer <PULL_TOKEN>`:

- `GET /internal/reports?limit=50`: oldest intake records first, with `stored_size` and
  `stored_sha256`. Limits range from 1 to 200. File records wait until completion.
- `GET /internal/reports/<id>/bundle`: attachment download, including completed files.
- `DELETE /internal/reports/<id>`: removes the intake record and bytes and lowers
  storage usage. Claims and receipt fingerprints survive the pull.
- `POST /internal/reports/<id>/claim`, JSON `{ "code": "…" }`: single-use claim. The
  code is the first ten uppercase base32 characters of SHA-256 of `claim-code:` followed
  by the claim hash. Five failed attempts lock it. All failures give the same 404.
  A successful claim removes the claim row and returns `{ "claimed": true }`.
- `DELETE /internal/reports/<id>/all`: removes intake bytes, multipart sessions, claims,
  and retry receipts. An unfinished multipart upload is aborted first.

Claim hashes and upload secret hashes never appear in internal responses. Wrong bearer
credentials receive the same 404 as unknown ids and paths. Bearer and claim code
comparisons use fixed-length digest comparisons. There is no public lookup route.

## Whole files

For `file` consent, use `Authorization: Bearer <upload_secret>`:

- `POST /api/reports/<id>/file`, JSON `{ "size": 123, "sha256": "…" }`, starts a
  one-hour R2 multipart session and returns `part_size` (50 MiB) and Unix `expires`.
- `PUT /api/reports/<id>/file/parts/<n>` uploads a part, numbered from 1. Every part
  must be exactly 50 MiB except the final part, whose exact size is calculated from
  the declared total. Duplicate parts and out-of-range parts are refused.
- `POST /api/reports/<id>/file/complete` completes only when every part is present.
  The secret is invalidated on completion. It also expires 24 hours after submit.

Files are capped at 1536 MiB. Their declared size is reserved against storage and the
UTC daily byte allowance before R2 starts. At most one completed file is accepted per
report. Failed sessions may restart after expiry. Completed pull records contain
`kind: "file"`, the declared size, and the declared SHA-256. The puller must stream and
verify that hash; the Worker cannot hash the completed multipart object.

## Limits and cleanup

The intake binding limits bursts to five per minute; a D1 counter enforces five per
UTC hour per IP. File starts have a separate binding and a two-per-UTC-day IP counter.
Only hashes of IPs scoped to their time window are stored; old counters are removed.
D1 atomically enforces 200 reports and 6 GiB per UTC day, including whole-file
reservations. Removing accepted bytes does not restore the daily allowance; aborting
an unfinished reservation does. Storage refusals include all active reservations and
prevent crossing 90% of `STORAGE_LIMIT_BYTES` (default 9 GiB).

`REPORTS_ENABLED` must be exactly `1` to accept reports or file uploads. Change that
variable and deploy to pause intake. 429 and 503 replies include `Retry-After`.
Optional `ALERT_WEBHOOK_URL` sends a generic refusal notice at most once per hour,
shared across storage and daily-cap refusals, without submitted content.

The cron runs every 15 minutes. It aborts expired sessions, releases their storage and
daily reservations, clears expired upload hashes, and removes claim rows after 90 days.
Nonsecret receipt fingerprints permit retries after pulling or claiming; they expire
after 90 days once the intake record is gone. R2 also expires objects after seven days.

## Deployment

`deploy.sh` is for a separate, explicit deployment step. It has not been run as part
of this change. It requires `~/.secrets/cloudflare-dutchman-token`, Node, OpenSSL,
installed dependencies, and SSH access to the configured VM alias. If multiple accounts
are available, set `CLOUDFLARE_ACCOUNT_ID` before running it.

The script creates or reuses the bucket and database, reapplies the idempotent schema,
sets the seven-day object lifecycle, fills the blank database and rate-limit ids in
`wrangler.toml`, creates the local pull token only if absent, installs the Worker secret
through stdin, and deploys. It then installs the token and URL environment file on the
VM and enables `fixture-reports-pull.timer`. The VM file contains `REPORTS_WORKER_URL`.
Secrets are never printed or passed as command arguments; the local pull token and
remote token and environment files use mode 600. Repeated deployment reuses resources
and the pull token. `ALERT_WEBHOOK_URL` is optional and configured separately as a secret.
