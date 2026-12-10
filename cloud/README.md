# Dutchman cloud progress

The production `dutchman-portal` Worker serves public and private progress
from the `dutchman-progress` D1 database at `progress.dutchmancad.xyz`. The
volunteer portal is at `fixtures.dutchmancad.xyz`; `portal.dutchmancad.xyz` redirects there (301, same path). The Worker stores names,
counts, feature summaries,
and public issue links, never CAD files. Other portal paths use the original
Tailscale Funnel proxy in `worker.js`, including its header forwarding and
redirect rewriting. `src/worker.js` is the deployed entry point; Wrangler bundles
its ES modules without a separate build step.

`DB` binds the `dutchman-progress` D1 database. `PUSH_SECRET` authorizes snapshots
and loss-link replacement; `READ_SECRET` authorizes registration, cards, and event
acknowledgments. Bearer credentials are compared using fixed-length SHA-256
digests. Registration is idempotent per kind, key, and Discord viewer. Snapshots
are canonicalized and hashed; consecutive duplicates are ignored. Snapshot and
milestone event writes share a transaction and retry on concurrent changes.

Validation, changes, milestones, card projections, and HTML rendering are pure
modules. Pair validation follows the home portal's closed schemas and bounds.
Cloud cards expose `steps.placements` as `{confirmed, assumed, total}`: confirmed
is the producer's placed count minus assumed positions. Assumed positions stay
in progress and never count as confirmed placements or trigger a completed
placement change line.

Project validation follows the RailCore producer: repeated feature ordinals are
allowed, unmeasured body counts are both null, and unlinked blockers use an empty
URL. The renderer escapes all data, uses system fonts and Dutchman colors, and
supports phone widths and the system light/dark preference. Previews stay home;
no image bytes are pushed to D1.

A `/s/` token the cloud does not hold is passed to the home portal unchanged, so
cards issued there before the move keep working and every other token gets the
origin's ordinary 404.

## Public tracker

`https://progress.dutchmancad.xyz/` and `/tracker` show public progress cards.
Pair cards start private. Open your private progress page from Dutchy's card,
choose a public title, turn on **Show on the public tracker**, and save. Titles
are required for sharing and limited to 60 characters. File names, STEP names,
private links, tokens, Discord identifiers, and feature details never appear on
public pair cards. The gallery shows one card per shared design, with source program, rebuilt history
status, and the latest checked version or build and date. Public detail pages show
conversion steps, placement counts, and blocker families with existing issue links.

**Show my name** starts off. Turning it on displays only the display name typed
in the form, limited to 40 characters. No Discord name is looked up. Text is
stripped of control characters, trimmed, and escaped when rendered. A private
link authorizes its own HTML form, which posts to `/s/<token>/public`, requires
the progress host's Origin or Referer, and redirects back with HTTP 303.
Turning sharing off removes that card on the next public page load.

Project registrations, including RailCore, remain public. Each model has its own
gallery card and detail page, retaining history, bodies, placements, notes, feature
details, and open fixes. Full history requires every counted feature to rebuild;
mapped counts remain separate in the detail view. Unmeasured designs are shown
as not checked yet, without inventing a conversion result. All cards
share one ordering: newest latest-snapshot measurement first, with unmeasured
cards last. The public page uses two database queries and `Cache-Control:
no-store`. Private pages keep their privacy headers and existing progress
content. The gallery accepts `?program=Fusion` (and the other present programs) without
JavaScript. Summary counts cover all public designs; filters change the visible
cards. `/d/pair/<key>` and `/d/project/<key>/<model>` serve public details and
return 404 after sharing is revoked. `/scoreboard/` remains the existing proxy.
Unknown source programs are labeled as unrecorded. Source programs come
from unambiguous file extensions or the Fusion RailCore feed schema. Project pictures use each model's optional `render` path under
`/scoreboard/designs/<project>/<model>.png`; missing pictures use neutral program
tiles. Every `kind="project"` registration gets a card per model, including
single-model projects. Public fixture families use `thumb` from score.json
(`img/thumb/<name>.png`), falling back to `render`. Fixture check metadata comes
from top-level `generated_at` and `dutchman.version` or the first eight characters
of `dutchman.commit`.

Project status never fails because history is partial or because legacy
`bodies_ok < bodies_total` (those counts include hidden bodies). Failing requires
no conversion result, zero converted bodies, a positive optional `failed_features`
count, or `bodies_visible_ok < bodies_visible` when measured. Failure takes
precedence over full history. Otherwise the buckets are Full history (nonzero
`rebuilt == total`), Shape verified, history partial (all visible bodies match),
Geometry only (zero rebuilt features), and Shape not measured (partial history
without visible-body measurements). The shape line shows only visible-body
measurements; absent fields read "Shape: not measured yet". Missing snapshots
remain "Not checked yet".
Other progress-host paths keep their redirects to the portal.

Migration `0002_public_tracker.sql` adds `public`, `public_title`, `show_name`,
`public_name`, and `public_since` to registrations. The two switches default to
zero. Apply migrations before deploying the updated Worker, using the command
in the deploy section below.

## Contributor Linked Roles

The Discord role "Contributor" is granted through Discord Linked Roles, proven by a verified GitHub connection
(`src/linked-roles.js`, ported from Dutchy PR #249). It runs on the portal Worker, so it does not depend on any
local machine.

- `GET https://portal.dutchmancad.xyz/linked-role` redirects to Discord's authorize page (scope `identify connections
  role_connections.write`, `prompt=consent`) and sets a state cookie (HttpOnly, Secure, SameSite=Lax, Path
  `/linked-role`, 10 minutes). `GET /linked-role/callback` checks the state against the cookie (constant time, once),
  exchanges the code, accepts only a **verified** `github` connection, counts merged PRs
  (`is:pr is:merged author:<login> org:dutchman-cad`) and PUTs the role connection `{merged_prs: <count>}`.
  Any other host answers 404 for these two paths; every other `portal.*` path still redirects to `fixtures.*`.
- Storage: migration `0003_linked_roles.sql`, table `linked_roles` (`discord_id` primary key, `github_login`,
  `refresh_token_enc`, `updated_at`). The refresh token is AES-GCM encrypted (random IV per write, Discord id as
  associated data) under `LINKED_ROLES_KEY`. Apply the migration before deploying. Logs hold outcome counts only.
- Daily refresh: the existing cron (`17 3 * * *`) refreshes each record's token, re-reads connections, recounts and
  PUTs the metadata. A Discord 4xx (not 429) or a lost/unverified GitHub connection drops the record; network errors,
  5xx, 429 and any GitHub error keep it. At most `LINKED_ROLES_BATCH` records (default 10, max 200) run per night,
  oldest first, because the free plan allows 50 subrequests per run (4 per record); raise it only on a paid plan.
- Config: `DISCORD_CLIENT_ID` is a plain var in `wrangler.toml`. Secrets `DISCORD_CLIENT_SECRET`, `GITHUB_TOKEN`
  (read-only, can search PRs in dutchman-cad) and `LINKED_ROLES_KEY` (base64, 32 bytes). If any is missing,
  `/linked-role` answers 503 "not set up yet" and the cron skips.
- Scripts, run on the deploy host, never by tests: `scripts/linked-roles-secrets <github-token-file> [--rotate]` puts the three
  secrets without printing them and refuses to replace an existing `LINKED_ROLES_KEY` unless `--rotate` (which drops
  every stored record: people link again). `scripts/linked-roles-register-metadata` registers the `merged_prs`
  field ("Merged PRs", type 2, integer greater-than-or-equal) with the bot token and prints only the status and keys.
- Developer Portal values (application Dutchman): Linked Roles Verification URL
  `https://portal.dutchmancad.xyz/linked-role`; OAuth2 Redirect
  `https://portal.dutchmancad.xyz/linked-role/callback`. In the server, the Contributor role's Links requirement is
  "Merged PRs is greater than 0".
- Order: apply the migration, run both scripts, `scripts/deploy-checked`, set the two Developer Portal URLs. Tests:
  `test/linked-roles.test.mjs`.

## Static pages from GitHub Pages

With `STATIC_PAGES = "on"` (wrangler `[vars]`), the static pages of
`fixtures.dutchmancad.xyz` come from a GitHub Pages mirror,
`https://dutchman-cad.github.io/fixtures-site` (repository
`dutchman-cad/fixtures-site`), so they stay up while the home origin is down:
`/`, `/booklet.pdf`, `/agents.txt`, `/cam-recipes.json`, `/og.png`,
`/drawings/*`, `/scoreboard*`, `/builders*` and `/assets/fonts/*`
(`src/static-pages.js`). The mirror's `_static/headers.json` holds the origin's
Content-Type, Content-Disposition and redirects, so downloads keep their file
names, caching and CORS headers; nothing else is added (no blanket `Cache-Control`
or `nosniff`), and a manifest that cannot be read sends the request to the home
origin. Each mirror fetch has a 5 s limit, then the home origin answers. A `Range`
request is forwarded and its 206 passed through. `/scoreboard`, `/builders` and
`/builders/<app>` answer without the slash, as on the origin; other folders
redirect to the slash form (301 under `/builders`, 308 under `/scoreboard`). A
recorded redirect keeps the query string. A path the mirror does not
hold (a native CAD download, which is never mirrored, or a file published since
the last refresh) comes from the home origin. The progress host's `/scoreboard*`
on the progress host use the mirror too. The score and picture index that the
progress pages read (`score.json`, `designs/index.json`) come from the home
origin first (5 s limit, cached 60 s) and from the mirror only while the origin
is down or slow.

Everything else (`/v/*`, `/me/*`, `/u/*`, `/s/*`, uploads, the API) stays on the
home origin. When that origin does not answer (a network error, a 502, 504 or
520-527, or no headers within 30 s for a GET), the Worker answers 503 with
`Retry-After: 300` and a short "Uploads are paused, back soon" page (JSON for
`/api/` and JSON callers). A 500, 501 or 503 is the portal's own answer and passes
through unchanged, body included. `STATIC_PAGES = "off"`, or no value, is the old routing exactly: every
path to the home origin, no paused page.

The mirror is rebuilt every 15 minutes and after each scoreboard publish by the
fixtures lead's `static-site/refresh.sh` (user timer
`fixtures-static-refresh.timer`): it fetches the public pages, copies the last
pushed scoreboard tree without its non-STEP files, runs the privacy gate
`static-site/gate.py`, and pushes only when something changed. A file with any
gate hit is left out of the mirror, so the Worker gets it from the home origin
(it is unavailable while that origin is down).

The mirror can lag the home origin by up to about 15 minutes (the timer), so a
page changed on the origin shows the old version from the mirror until the next
refresh. The deploy script and each scoreboard publish trigger a refresh right
away (`refresh.sh`), so a deploy does not wait for the timer.

### Takedown runbook

The mirror is public and lives in git history, so deleting a file from the
current tree is not enough. The privacy gate is meant to keep this from ever
being needed.

1. Remove the file at the source (the portal or the published scoreboard tree),
   then run `static-site/refresh.sh` so the mirror drops it and pushes.
2. Purge the Cloudflare cache for the path (and the Worker's `cacheTtl` copies):
   dashboard, Caching, Purge by URL, or `purge_cache` with `files`.
3. If the file was private (a name, a native CAD file, anything the gate should
   have held), also rewrite `fixtures-site`'s history: in a fresh clone make an
   orphan branch from the cleaned tree, commit it, and force-push it over `main`
   (`git checkout --orphan clean && git add -A && git commit -m "Mirror" &&
   git push --force origin clean:main`). Then ask GitHub support to drop cached
   views and old commits, and tell anyone who cloned that the history was reset.
4. Add the file's pattern to the gate (`static-site/gate.py`) so it stays out.

## Tests

Node 22 with `node:sqlite` is required. No dependencies or Rust builds are needed:

```sh
cd <checkout>/cloud
node --test test/*.test.mjs
```

The tests use synthetic snapshots and an in-memory SQLite implementation of the
D1 methods used by the Worker. Production data is not checked into this tree.

For local host-aware preview, use `wrangler dev --local --local-upstream
progress.dutchmancad.xyz --persist-to <private-local-dir>`. Without the upstream
option, Wrangler infers the first configured route (fixtures.*).

## Activating telemetry

Normal portal deploys do not activate telemetry: the checked-in configuration has
no telemetry D1 binding or apex route, and its cron is a no-op without that binding.
From `cloud/`, create the separate database:

```sh
npx wrangler@4 d1 create dutchman-telemetry
```

Add this entry inside the existing top-level `routes = [ ... ]` array:

```toml
  { pattern = "dutchmancad.xyz/telemetry/*", zone_name = "dutchmancad.xyz" },
```

Append this block, replacing the database ID with the ID returned by create:

```toml
[[d1_databases]]
binding = "TELEMETRY_DB"
database_name = "dutchman-telemetry"
database_id = "REPLACE_WITH_CREATED_DATABASE_ID"
migrations_dir = "migrations-telemetry"
```

Then, still from `cloud/`:

```sh
npx wrangler@4 d1 migrations apply dutchman-telemetry --remote
npx wrangler@4 secret put TELEMETRY_ADMIN_TOKEN
scripts/deploy-checked             # the plan must show the telemetry route and TELEMETRY_DB, and the go must name them
scripts/deploy-checked --go <token>
```

Confirm the dutchmancad.xyz zone is proxied so its `/telemetry/*` route takes
effect. Observability was absent from this Worker's pre-telemetry configuration
(disabled by default), so the redundant explicit false block is removed.
Keep Workers Logs, request tracing and separately configured account Logpush
disabled for telemetry; this repository does not control account-level Logpush.

The probes accept either all three responses being 404 (no telemetry route), or
400/405/401 (activated). Mixed responses and network failures fail. The saved
before-check records activation: an activated Worker must stay activated after
deploy; an inactive Worker may remain inactive or activate. `TELEMETRY_BASE`
can select a staged endpoint for probes.

To turn telemetry off, remove the apex telemetry route and deploy. This is an
intentional shutdown: use the ordinary deployment procedure rather than
`deploy-checked`, whose regression check rejects losing an active route.
Verify all three telemetry probes return 404 afterward. Stored data stays until
deleted; with the D1 binding retained, the cron continues retention cleanup.
Remove the telemetry D1 binding as well to stop that cleanup and preserve data.

No public telemetry page is provided. Admin reads require the secret bearer token:
`GET /telemetry/v1/admin/summary?days=7` (1–366 days), or
`GET /telemetry/v1/admin/weekly`. Responses label these voluntary counts unverified.
Weekly denominators include all conversions and refused/failed conversions by
format; code counts include only refused/failed rows. Daily aggregates refresh at
03:17 UTC, so current-day admin data can lag ingestion.

One daily write budget, counted in D1 rows written, covers everything telemetry
writes. D1's free plan allows 100,000 rows written per day for the whole account, so
`PORTAL_HEADROOM` (30,000, in `src/telemetry.js`) is left for the portal Worker's own D1
use, and `TELEMETRY_DAILY_BUDGET` defaults to the remaining 70,000. Setting it
overrides that default and is the final telemetry share, so lower it if the portal
needs more. Each report reserves 8 rows up front: budget row 2, per-ID counter 2, raw
report 3 (table, primary-key index, `raw_day` index) and the storage trigger 1, so
the default admits about 8,700 reports a day before the cron. The nightly cron draws
from the same budget: before each batch it estimates the rows it will write from row
counts (cleanup first, then the 8-day aggregate rebuild, counting every index) and
reserves them. A batch the remaining budget cannot cover is skipped, never run over
the budget, and the handler's result lists it under `skipped`; the next night
catches up, since each rebuild recomputes eight days. Admin reads write nothing and
are not counted. At exhaustion ingestion pauses until the next UTC day.
Daily aggregates hold no install IDs and are deleted after 400 days
(`AGGREGATE_RETENTION_DAYS`); raw reports expire after 30 days.
Reports are checked (size cap, JSON, install ID) before any budget or D1 write, so an
invalid body, including the live health probe's, returns 400 with zero writes. Failed
requests with a parseable UUID that fail field validation still consume the
six-attempt ID allowance.
The code never reads `request.cf` or any client-address header. The native
rate-limit binding uses one fixed key; Cloudflare counts it per location, giving
60 requests/minute per location (approximate, not a globally synchronous quota). An
in-memory counter also limits each isolate to 60 requests/minute. No IP or location
key is used. Review account usage and free-tier limits before activation; other
Worker routes' D1 use is only covered by the headroom, not measured. A transactional 3 GB
raw payload/metrics ceiling reserves database space for indexes and aggregates; a
storage failure pauses ingestion for the day. Cron materializes each day once
to bound raw-table scans.


Pictures come from two places: a model's optional `render` field in the project
snapshot, and the publisher's picture index at `/scoreboard/designs/index.json`
(`{projects: {<key>: {credit, credit_url, models: {<model name>: {sc, original}}}},
pairs: {<key>: {sc, original}}}`, paths relative to `/scoreboard/designs/`). The
fixtures lead's scoreboard publisher writes that index and the PNGs; the Worker
reads it with a 60 s cache, so new pictures appear without a deploy. A card with
both pictures shows the original next to the SolidCraft result; `/gallery` shows
every picture as a thumbnail that enlarges on click (CSS `:target`, no JavaScript).
Pair pictures are only looked up for registrations whose owner turned sharing on.

To list project cards still without a picture:

```sh
node cloud/scripts/check-gallery-ready.mjs /private/path/live-project-snapshots.json [designs-index.json]
```

Input is either one producer snapshot (`models` at the top level), or an array of
`{kind: "project", key, title, snapshot}` objects. `-` reads JSON from stdin. It
exits nonzero and lists every project/model card with no picture. It checks
paths, not asset availability.

### Live check around every deploy

Deploy code changes with `cloud/scripts/deploy-checked` (from anywhere; it works in `cloud/`). It runs in two steps:

1. `cloud/scripts/deploy-checked` prints **the plan** and deploys nothing (exit 3). The plan (`scripts/deploy-plan.py`)
   compares this checkout with the live Worker: the deployed commit and every commit under `cloud/` since then, routes and
   custom domains, crons, bindings and vars added, removed or changed, the secrets the live Worker holds and the ones the
   new code reads that are not set, and D1 migrations not yet applied remotely. It ends with a token.
2. Check **every line** against the OWNER go. If the plan matches the go exactly, run
   `cloud/scripts/deploy-checked --go <token>`. The token is a hash of the plan, so a plan that changed in between is
   refused (exit 3). If anything would go live that the go did not name (a route, binding, cron, migration or feature merged
   earlier without a go of its own), do not deploy: that change goes back to a branch until it has its own go.

With the token it records the live page, runs `npx wrangler@4 deploy --message "deploy-checked <commit>"` (so the next plan
knows the live commit), then compares, and it **refuses to deploy (exit 2) when the before-check cannot run**, when the plan
cannot be made (the live side unreadable: `CLOUDFLARE_API_TOKEN` as for wrangler), or with uncommitted changes under `cloud/`.
A failed or impossible after-check prints the rollback command and exits 1; roll back with `npx wrangler@4 rollback` and fix first.

The pieces, to run by hand:

```sh
cloud/scripts/check-live-run save /tmp/before.json
# deploy (below)
cloud/scripts/check-live-run compare /tmp/before.json
```

`check-live-run` runs `check-live.py` where a browser exists: here when a Playwright python and the Chromium binary are present
(`~/.local/share/check-live-venv`, pinned `playwright==1.57.0` driving `~/.cache/ms-playwright/chromium-1255`; set up on the check host), otherwise on the check
host over ssh (`CHECK_LIVE_SSH`, an ssh host alias; the check only reads the public page, and a deploy host without Playwright uses this path). The browser run is capped at 2 GB and
CPU 200% and times out at 300 s. Exit 0 = ran and passed (save: recorded), 1 = ran and FAILED, **2 = could not run: do not deploy** (a loud banner says so).
Never skip it silently: if it cannot run, fix that or have the owner say to skip it. Test: `cloud/scripts/check-live-run-test.sh`.

The comparison fails when a measure a card showed before is gone or now says "not
measured", when a Gallery card has no picture (or the Gallery says "No preview" or
"Picture coming"), or when the scoreboard table is clipped at 1440 px.

Run these commands on the deploy host, which holds the API token and both progress secrets (in `$SECRETS_DIR`, default `~/.config/fixtures-secrets`). The
API token file must authorize this Worker, its custom domain, and D1. The command
below uses `$SECRETS_DIR/cloudflare-dutchman-token`, the token that already
deploys this Worker. It must also carry D1 edit permission; if `d1 create` answers
with an authentication error, the token needs that permission added first. Never print or paste secret values into shell
history; leave shell tracing disabled.

```sh
cd <checkout>/cloud
set +x
export CLOUDFLARE_API_TOKEN="$(cat "${SECRETS_DIR:-$HOME/.config/fixtures-secrets}/cloudflare-dutchman-token")"
npx --yes wrangler@4 d1 create dutchman-progress
${EDITOR:-vi} wrangler.toml
npx --yes wrangler@4 d1 migrations apply dutchman-progress --remote
npx --yes wrangler@4 secret put PUSH_SECRET < "${SECRETS_DIR:-$HOME/.config/fixtures-secrets}/dutchman-progress-push"
npx --yes wrangler@4 secret put READ_SECRET < "${SECRETS_DIR:-$HOME/.config/fixtures-secrets}/dutchman-progress-read"
export PORTAL_ORIGIN=https://<portal-origin-host>   # the portal's private origin; deploy-checked passes it to wrangler as --var
cloud/scripts/deploy-checked   # prints the plan; then --go <token>: wrangler deploy with the live check around it; never a bare `wrangler deploy`
unset CLOUDFLARE_API_TOKEN
```

The database already exists; its id is in `wrangler.toml`. For a fresh account, replace it with the id printed by
`wrangler d1 create dutchman-progress`, then save and close. The configuration
uses the existing custom domain and compatibility date from `meta.json`.
All three custom domains are listed in `wrangler.toml`; keep all three in the
configuration when deploying. Do not deploy
`cloud/worker.js` directly: that file preserves the original proxy and is imported
by the new entry point. The proxy's target is the `PORTAL_ORIGIN` variable (`https://host`, no path), which is not
stored in this repository: `deploy-checked` refuses to run without it and passes it as `wrangler deploy --var
PORTAL_ORIGIN:<value>`; a bare `wrangler deploy` would drop it. Without it the Worker shows the paused page.
