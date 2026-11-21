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
public pair cards. The cards show conversion steps, an editable history
percentage and bar, and the top blocker family when measured.

**Show my name** starts off. Turning it on displays only the display name typed
in the form, limited to 40 characters. No Discord name is looked up. Text is
stripped of control characters, trimmed, and escaped when rendered. A private
link authorizes its own HTML form, which posts to `/s/<token>/public`, requires
the progress host's Origin or Referer, and redirects back with HTTP 303.
Turning sharing off removes that card on the next public page load.

Project cards, including RailCore, are always public and appear once per
project, with each model's history, bodies, placements, and note. All cards
share one ordering: newest latest-snapshot measurement first, with unmeasured
cards last. The public page uses two database queries and `Cache-Control:
no-store`. Private pages keep their privacy headers and existing progress
content. Other progress-host paths keep their redirects to the portal.

Migration `0002_public_tracker.sql` adds `public`, `public_title`, `show_name`,
`public_name`, and `public_since` to registrations. The two switches default to
zero. Apply migrations before deploying the updated Worker, using the command
in the deploy section below.

## Tests

Node 22 with `node:sqlite` is required. No dependencies or Rust builds are needed:

```sh
cd <checkout>/cloud
node --test
```

The tests use synthetic snapshots and an in-memory SQLite implementation of the
D1 methods used by the Worker. Production data is not checked into this tree.

## Deploy

Run these commands on aurora, which holds the API token and both progress secrets. The
API token file must authorize this Worker, its custom domain, and D1. The command
below uses aurora's `~/.secrets/cloudflare-dutchman-token`, the token that already
deploys this Worker. It must also carry D1 edit permission; if `d1 create` answers
with an authentication error, the token needs that permission added first. Never print or paste secret values into shell
history; leave shell tracing disabled.

```sh
cd <checkout>/cloud
set +x
export CLOUDFLARE_API_TOKEN="$(cat ~/.secrets/cloudflare-dutchman-token)"
npx --yes wrangler@4 d1 create dutchman-progress
${EDITOR:-vi} wrangler.toml
npx --yes wrangler@4 d1 migrations apply dutchman-progress --remote
npx --yes wrangler@4 secret put PUSH_SECRET < ~/.secrets/dutchman-progress-push
npx --yes wrangler@4 secret put READ_SECRET < ~/.secrets/dutchman-progress-read
npx --yes wrangler@4 deploy
unset CLOUDFLARE_API_TOKEN
```

The database already exists; its id is in `wrangler.toml`. For a fresh account, replace it with the id printed by
`wrangler d1 create dutchman-progress`, then save and close. The configuration
uses the existing custom domain and compatibility date from `meta.json`.
All three custom domains are listed in `wrangler.toml`; keep all three in the
configuration when deploying. Do not deploy
`cloud/worker.js` directly: that file preserves the original proxy and is imported
by the new entry point.
