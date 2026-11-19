# Dutchman cloud progress

The production `dutchman-portal` Worker serves private pair and project progress
from D1 at `portal.dutchmancad.xyz`. It stores names, counts, feature summaries,
and public issue links, never CAD files. Every other path uses the original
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

Unknown private tokens use the origin's ordinary unknown-path response through
the existing proxy. This keeps the public 404 response consistent without
redirecting through the home portal's `/s/` route.

## Tests

Node 22 with `node:sqlite` is required. No dependencies or Rust builds are needed:

```sh
cd ~/Documents/GitHub/portal-cloud/cloud
npm test
```

The tests use synthetic snapshots and an in-memory SQLite implementation of the
D1 methods used by the Worker. Production data is not checked into this tree.

## Deploy

Run these commands from the worktree. Wrangler must already be installed and the
API token file must authorize this Worker, its custom domain, and D1. The command
below assumes that token is stored at `~/.secrets/cloudflare-api-token`; substitute
the actual file path if different. Never print or paste secret values into shell
history; leave shell tracing disabled.

```sh
cd ~/Documents/GitHub/portal-cloud/cloud
set +x
export CLOUDFLARE_API_TOKEN="$(cat ~/.secrets/cloudflare-api-token)"
wrangler d1 create dutchman-progress
${EDITOR:-vi} wrangler.toml
wrangler d1 migrations apply dutchman-progress --remote
wrangler secret put PUSH_SECRET < ~/.secrets/dutchman-progress-push
wrangler secret put READ_SECRET < ~/.secrets/dutchman-progress-read
wrangler deploy
unset CLOUDFLARE_API_TOKEN
```

In the editor, replace `REPLACE_WITH_ID` with the database ID printed by
`wrangler d1 create dutchman-progress`, then save and close. The configuration
uses the existing custom domain and compatibility date from `meta.json`.
Deploy the Worker before rolling out the home portal redirect. Do not deploy
`cloud/worker.js` directly: that file preserves the original proxy and is imported
by the new entry point.
