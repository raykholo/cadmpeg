# Deploying the portal

The portal is one binary, one SQLite file and a folder of uploads. It reads the booklet
(`../recipes.html`), its PDFs and `../expect.json` from the repo checkout next to it, so the
server runs from a checkout of this repo.

## Deployment settings kept out of the repository

Host names, user names and secret locations are not stored in this repository. Set these where
the step runs (shell profile, systemd `Environment=` line or the env file):

| Variable | Read by | Meaning |
|---|---|---|
| `PORTAL_ORIGIN` | `cloud/scripts/deploy-checked`, `cloud/worker.js` | `https://host` of the portal's private Funnel origin; passed to `wrangler deploy --var` |
| `SECRETS_DIR` | `cloud/scripts/*`, `reports-worker/deploy.sh` | directory holding the deploy tokens (default `~/.config/fixtures-secrets`) |
| `CHECK_LIVE_SSH` | `cloud/scripts/check-live-run` | ssh alias of a host with Playwright, when the deploy host has none (default `none`) |
| `MSG_CLI` | `deploy/intercom-wake.sh`, `deploy/intercom-wake-pull.sh`, `deploy/fixtures-canary-check.sh`, `deploy/cli-watch.sh` | path of the session-messaging command (default `~/.local/bin/msg-cli`); it must accept `say [--exists] TARGET [MESSAGE]` |
| `FIXTURE_DISCORD_CLIENT_SECRET_FILE` | portal (`src/pairs/open.rs`) | Discord client secret file (default `~/.config/fixtures-secrets/dutchy-discord-client-secret`) |
| `FIXTURES_REPORT_TOKEN_FILE` | `deploy/report-read` | reader token file (default `~/.config/fixture-portal/report-reader-token`) |

Their values live in the operators' private notes, not here.

## What the box needs

- Debian 12 or 13 with Docker and the compose plugin. Ours: a small VM on a Proxmox host (2 vCPU at low priority, 4 GB, 60 GB), built from our cloud-init recipe. Its Proxmox firewall allows in only ssh from the build host and the monitoring hub, and out only the internet (no LAN or tailnet ranges, DNS excepted).
- `apt install bubblewrap build-essential pkg-config curl git rsync`, and Rust from rustup
  (`curl https://sh.rustup.rs -sSf | sh`).
- Unprivileged user namespaces for bubblewrap (the default on Debian 12 and 13). Check with
  `bwrap --ro-bind / / true`; it must print nothing.
- The decoders the automatic check runs, in `/opt/fixture-portal/bin/`, each with a `.VERSION` note
  saying where it came from. A binary must match the VM's glibc (2.41 on Debian 13) or be older:
  - `solidcraft-cli`: kept on SolidCraft's latest release by `solidcraft-cli-update.timer`
    (hourly; `portal/deploy/solidcraft-cli-update.sh`). It takes the release tarball
    (`solidcraft-X-linux-x86_64.tar.gz`, built for glibc 2.35), checks it against the release's
    `SHA256SUMS.txt`, and installs it only if it measures the reference files in
    `portal/deploy/cli-smoke/` exactly as `baseline.json` says (bodies, faces, volume, box). The
    previous CLI stays beside it as `solidcraft-cli.<version>` (the newest three are kept), and a
    new install starts `fixture-check-recheck`. The last outcome is in
    `/var/lib/solidcraft-cli-update/status`; a release that measures differently is not installed
    until `baseline.json` changes (update it in a PR, then `deploy.sh --assets` syncs it).
  - `cadmpeg`: install only through `portal/deploy/cadmpeg-update.sh CANDIDATE_BINARY` on
    both the VM and the session host. Build or fetch the candidate separately, with a glibc compatible
    with the host. The updater never downloads anything. It runs the portal's exact argument
    forms on host references before replacing the binary; see "Updating cadmpeg" below.

  Without them the site still runs, but every upload reads "couldn't open"; the service log and the
  admin page say which one is missing.

SolidWorks recipe checks need a cadmpeg with `dump` and native `measure --json`
(verified with 0.6.12); the portal uses `FH_CADMPEG_INVENTOR` for both. After installing
this portal and reader, run the existing `fixture-check --recheck` worker. Before checking
pairs, it lists the SolidWorks recipe upload IDs that the current cadmpeg has not rechecked
(`?stale=1`; without it the list holds every one) and asks the portal to re-decode each part,
including older and replaced uploads; assemblies get an explicit by-hand summary. A stopped run
resumes on the next, and a cadmpeg update rechecks them all. Hand verdicts are left alone. The portal runs the tools under its own sandbox
and saves the new outcome on `/me`. This recipe pass is separate from the pair cap.
The ordinary check token authorizes `GET /api/check/recipes/solidworks` and
`POST /api/check/recipes/solidworks/<upload-id>`; large/public worker tokens cannot use
them. These routes stay private under the existing `/api/check/` gate. No file bytes or
volunteer details go to the worker, only upload IDs. Assemblies and drawings remain by hand.

## Layout

| Path | What |
|---|---|
| `/opt/fixture-portal` | This repo, checked out (booklet, PDFs, `expect.json`, `portal/`) |
| `/opt/fixture-portal/bin/` | `cadmpeg`, `solidcraft-cli` |
| `/var/lib/fixture-portal` | `FH_DATA`: `portal.db`, `uploads/`, `shots/` (owned by user `fixtures`) |
| `/etc/fixture-portal.env` | Settings, from `deploy/fixture-portal.env.example` |
| `fixture-portal.service` | systemd unit, from `deploy/fixture-portal.service`; listens on 127.0.0.1:8787 |
| `/opt/stacks/fixtures/` | The front: `deploy/stack/` (tailscale sidecar + Caddy) and its `.env` |
| `/srv/fixtures/` | The front's state: `tailscale/` (node identity), `caddy/` |

The portal runs on the host, not in a container: its automatic check runs every upload under
bubblewrap, and inside Docker that works only with seccomp, AppArmor and the `/proc` masks all
switched off (tested on Debian 12 images). On the host it keeps the full sandbox, with the systemd
hardening around it.

Stored files are recorded relative to `FH_DATA`, so the data folder can move as it is.

## Install

The box is on its own tailnet and can't reach Forgejo, so the code goes
over from the build host, which reaches the box on the LAN (`fixtures-vm` in the build host's ssh config). `/bin` (the decoders) is left alone:

```sh
# on the build host, from the checkout of main
rsync -a --delete --exclude target --exclude data --exclude incoming --exclude TRACKER.md \
  --exclude /bin --exclude .git --exclude 'grabcad-*' \
  ~/Documents/cad-fixture-recipes/ fixtures-vm:/opt/fixture-portal/
# on the box
cd /opt/fixture-portal/portal && cargo build --release
sudo deploy/install.sh                      # fresh, empty data
sudo deploy/install.sh --data /tmp/fx-move  # or: bring in a backup (see "Move")
```

`install.sh` creates the `fixtures` user and the data folder, writes `/etc/fixture-portal.env` from
the example if it isn't there, installs and starts the service, and prints `status`. Then set
`FH_BASE_URL=https://fixtures.dutchmancad.xyz` (the public base for all shared links) and `FH_ADMIN_BASE_URL` (tailnet name, used in
admin links) in the env file and `sudo systemctl restart fixture-portal`.

For the Discord roster, optionally set `FIXTURE_BOT_TOKEN` in the env file. Set
`FIXTURE_BOT_PING_URL` to an https receiver for background started events, if needed.
After changing either setting, restart with `portal/deploy/deploy.sh --restart`. The bot can reach `/api/bot/roster` and
`/api/bot/roster/match` through the tailnet address on :8443; the public Caddy allowlist excludes them.
See [Discord roster (for the bot)](README.md#discord-roster-for-the-bot) for authentication,
request bodies, and responses.

## The front: tailscale + Caddy (`deploy/stack/`)

The same pattern as the other public stacks: a `tailscale/tailscale` sidecar gives the box its own
tailnet name, `fixtures`, and terminates TLS; Caddy gates the paths. Both use the host's network
and listen on loopback only, so nothing is open on the LAN.

| Address | Goes to | Who |
|---|---|---|
| `https://fixtures.dutchmancad.xyz` (Worker → Funnel) | Caddy 127.0.0.1:8080: the front page `/`, `/v/*`, `/u/*`, `/me/*`, `/booklet.pdf` and `/assets/fonts/*` (the pages' own fonts) only, 404 for the rest | everyone |
| `https://fixtures.<tailnet-host>:8443` | Caddy 127.0.0.1:8081, then the portal, all paths | tailnet only |

```sh
sudo mkdir -p /opt/stacks/fixtures /srv/fixtures
sudo cp /opt/fixture-portal/portal/deploy/stack/{compose.yaml,serve.json,Caddyfile,.env.example} /opt/stacks/fixtures/
cd /opt/stacks/fixtures && sudo cp .env.example .env && sudo chmod 600 .env   # put TS_AUTHKEY in .env
sudo docker compose up -d
sudo docker compose exec tailscale tailscale funnel status
```

The public address is **https://fixtures.dutchmancad.xyz**. A Cloudflare Worker sits in front
of the Funnel origin (`https://fixtures.<tailnet-host>`, kept in the Worker's `PORTAL_ORIGIN` variable, see `cloud/README.md`); keep that origin out of messages
and shared links. The Worker sets `X-Forwarded-Host` and `X-Forwarded-Proto` and rewrites
`Location` headers. Set `FH_BASE_URL=https://fixtures.dutchmancad.xyz` in
`/etc/fixture-portal.env` and restart both instances. The portal uses this configured base
for absolute public URLs regardless of the origin request Host. Keep `FH_ADMIN_BASE_URL`
pointing at the private admin port.

Needs, from the tailnet owner: an auth key for the node, and the Funnel attribute for it in the
tailnet policy. Funnel covers all of :443, which is why Caddy does the gating; :8443 is not in
`AllowFunnel`, so admin stays private.

The Worker caps requests at 100 MB. Upload pages send multipart bodies above 90 MB as
ordered parts of at most 64 MiB to the same upload path plus `/part`. Each request carries
an upload ID, index, count, declared total size, and per-part SHA-256 (browser Web Crypto).
The server authenticates each part, refuses gaps and mismatched metadata/digests, caps the
assembly, and streams the verified multipart body through the existing intake unchanged.
Only one assembly per identity is staged in `FH_DATA/chunks`; abandoned bodies expire after
an hour and are cleaned on subsequent chunk requests. A retry starts a fresh assembly.
Caddy limits `/part` requests to 70 MB and keeps the large origin limits below.

Caddy limits other request bodies to 211 MB, except CAD single-set and bundle uploads
(`/me/files`, `/v/<link>/files`, `/u/<token>/files`, their bundle routes, and `/upload`),
which have a 500 MB total request limit (500,000,000 bytes, including multipart framing).
Individual files have the same 500 MB ceiling; recipe uploads retain their separate 50 MiB cap.
The admin port retains its 211 MB limit. The front page, volunteer pages, progress links,
upload links and the PDF are public paths; `/admin/<token>` and unknown links answer 404.

## Move from another box

On the old box (safe while it runs):

```sh
fixture-portal backup /tmp/fx-move      # the database and every uploaded file
rsync -a /tmp/fx-move newbox:/tmp/
```

On the new box, after the build: `sudo deploy/install.sh --data /tmp/fx-move`. Volunteer and admin
links keep working (they're tokens in the database); only the host name in them changes, so print
fresh ones with `fixture-portal invite HANDLE` (shows the existing link) and `admin-url`.

Stop the old site once the new one answers, so nobody uploads to both.

### Move checklist

1. On the new box: decoders built into `/opt/fixture-portal/bin/`, portal built, `bwrap --ro-bind / / true` passes.
2. Old box: `fixture-portal backup /tmp/fx-move`; copy it over; `sudo deploy/install.sh --data /tmp/fx-move`.
3. `/etc/fixture-portal.env`: `FH_BASE_URL`, `FH_ADMIN_BASE_URL`, decoder paths.
4. **Intercom wake pull.** The portal is on its own tailnet, so it can't reach the build host; the build host
   pulls instead (see "Intercom wake"). Share the `fixtures` machine into the main tailnet, put
   the admin page address on the build host, enable `fixtures-wake-pull`, leave `FH_WAKE_CMD` unset on the
   box. Test: send a chat message from a trusted test volunteer and see the session wake within
   about 15 seconds.
5. The front: `deploy/stack/` up, `tailscale funnel status` shows :443 only; from outside the
   tailnet, a volunteer link and `/booklet.pdf` load and `/admin/…` is a 404.
6. Fresh links: `invite HANDLE` (prints the existing link with the new host) for each volunteer
   who's been sent one, and `admin-url`.
7. Web Push keeps working across the move (the VAPID key is in the database). Stop the old site.

## Update (no gap for volunteers)

From the main checkout on the build host:

```sh
portal/deploy/deploy.sh            # build, install a release, restart the two copies one at a time
portal/deploy/deploy.sh --assets   # booklet, PDFs, expect.json only: no restart, the portal reloads them
portal/deploy/deploy.sh --restart  # restart the running release, one copy at a time (after an env change)
```

A full and an `--assets` deploy both end with `portal/deploy/refresh-static.sh`. The public `/builders/*` (and the other static
pages) are served by the `dutchman-portal` Worker from the GitHub Pages mirror `dutchman-cad/fixtures-site`, which
`fixtures-static-refresh.service` on the build host rebuilds (timer: every 15 min). The script starts that refresh (directly on the
build host, else over ssh to `$FIXTURES_STATIC_HOST`) and waits up to 10 min until every deployed builder file is served byte for byte; a stale one
fails the deploy. A file the mirror does not carry at all (404) is only a warning. One refresh takes about 6 min. Before this
(2026-12-12), a deploy could leave the public builders up to 15 min stale.

Two copies of the portal run, `fixture-portal@8787` and `fixture-portal@8788`, sharing the data
folder (SQLite with a busy timeout). Caddy sends requests to a healthy one (`/healthz`, checked
every second) and retries on the other while one restarts. On stop, a copy answers `/healthz`
with 503, finishes what's in flight (an upload being checked completes), ends its chat streams
(browsers reconnect to the other copy), then exits. `deploy.sh` builds the binary on the build host in a
`rust:1-trixie` container (the VM's two cores keep serving), installs it as
`/opt/fixture-portal/releases/<rev>` behind the `current` symlink, and restarts 8788, then 8787,
each only after the other answers healthy. It keeps the last five releases; rolling back is
`ln -sfn releases/<rev> current` and the same one-at-a-time restart.

Each release carries its own `recipes.html`, `expect.json` and booklet PDF next to the binary, and
the portal reads those (unless `FH_BOOKLET` / `FH_EXPECT` are set). So a copy still running the old
code never sees a booklet its code can't read, and code and content switch together at its restart.
The checkout in `/opt/fixture-portal` is synced after both restarts. `--assets` puts the booklet,
answer key and PDF into the running release instead (for changes the running code can read).

Caddy's admin listens on loopback (`127.0.0.1:2019`), so a Caddyfile change is applied with
`docker compose exec caddy caddy reload --config /etc/caddy/Caddyfile`, no restart. Restarting
the `tailscale` container drops the public site for a few seconds: avoid it while volunteers are
active (the activity page shows who is).

## Backup

`fixture-portal backup DIR` writes a consistent copy into an empty folder while the site runs.
`install.sh` sets up `fixture-portal-backup.timer`: every night at 03:30 it writes
`/var/backups/fixture-portal/<date>` (database and every file) and keeps the last 14.

The VM can't reach the NAS, so the build host pulls them: `portal/deploy/pull-backup.sh fixtures-vm` (a
daily user timer on the build host) copies them to `~/Backups/fixture-portal`, which the build host's restic backup
carries off.
On the machine that pulls: install `pull-backup.sh` as `~/.local/bin/fixture-portal-pull-backup`, make
`~/Backups/fixture-portal` (mode 700), copy `fixture-portal-backup-pull.service` and `.timer` to
`~/.config/systemd/user/`, then `systemctl --user enable --now fixture-portal-backup-pull.timer`. (It was
documented but not installed until 2026-12-05; after any reinstall, check the timer and a recent `restic
snapshots` entry.) Volunteer files are private unless the volunteer chose CC0; keep backups on our own
machines.

## Monitoring

- Uptime Kuma: `https://fixtures.dutchmancad.xyz/booklet.pdf`, expect 200 (the booklet is a stable public path
  by design).
- Beszel agent on the VM (the hub pulls).
- Registered in server-setup `ops/satellite-services.json`.
- No watchtower: image tags are pinned; update by hand.

## Intercom wake

The session that answers the intercom runs on the build host, and the portal box is on its own tailnet
with its machine shared into the main one: the build host can reach the box's admin port, the box can't
reach the build host. So the portal records each wake line (`intercom: HANDLE sent a message (thread N)`,
never the text) and the build host pulls them from `GET /admin/<token>/intercom/wakes?after=N`:

```sh
# on the build host, once
mkdir -p ~/.config/fixture-portal && chmod 700 ~/.config/fixture-portal
printf '%s\n' 'https://fixtures.<tailnet-host>:8443/admin/<token>' > ~/.config/fixture-portal/admin-url
chmod 600 ~/.config/fixture-portal/admin-url      # the admin address is a secret
~/Documents/cad-fixture-recipes/portal/deploy/intercom-wake-pull.sh --once   # quiet = fine
cp ~/Documents/cad-fixture-recipes/portal/deploy/fixtures-wake-pull.service ~/.config/systemd/user/
systemctl --user daemon-reload && systemctl --user enable --now fixtures-wake-pull
```

`intercom-wake-pull.sh` asks every 15 seconds, hands each new line to `intercom-wake.sh` (which
accepts only that exact shape), and remembers the last one in
`~/.local/state/fixture-portal/wake-last-id`, moving on only when the wake went through, so a
missed one is tried again. It never prints the admin address (curl reads it from stdin).

The fourth consecutive delivery failure for one wake alerts `<msg-cli> say solidcraft` immediately,
once per wake id. This replaces the former 30-minute rule. The alert includes the wake id,
kind (`upload`, `intercom`, or `canary`) and last step error/exit code, with no volunteer
text or handle. Counts live in `wake-failures` and clear after successful delivery;
`wake-stuck-told` records the alerted id. Failed alert attempts retry on the next pass.

### Hourly delivery canary

On the VM, `fixture-portal canary-wake` inserts `canary: <Unix time>` through `db::wake_add`,
the same database insert used by chat and watched uploads. `fixture-portal-canary.timer`
runs it hourly as `fixtures`. Both `install.sh` and a normal `deploy.sh` install and enable
that timer. To install it separately after updating the binary:

```sh
sudo install -m 644 portal/deploy/fixture-portal-canary.{service,timer} /etc/systemd/system/
sudo systemctl daemon-reload
sudo systemctl enable --now fixture-portal-canary.timer
sudo systemctl start fixture-portal-canary.service
```

The normal admin wake endpoint and puller carry this line. Only the puller and
`intercom-wake.sh` accept the new shape. The handler checks that the messaging CLI exists, then runs
`<msg-cli> say --exists "fixtures lead"`, using the messaging CLI's target resolver without sending
an hourly message. It checks target resolution across hosts, but does not send through the
session's message socket; real notifications still exercise socket delivery and alert on
four failures.

On the session host, install the independent checker alongside the existing puller:

```sh
cp portal/deploy/fixtures-canary-check.{service,timer} ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now fixtures-canary-check.timer
systemctl --user start fixtures-canary-check.service
```

It runs every 15 minutes and reads the VM's newest canary time with:

```sh
ssh fixtures-vm 'sudo -n -u fixtures env FH_DATA=/var/lib/fixture-portal /opt/fixture-portal/current/fixture-portal canary-status'
```

The session-host user's `fixtures-vm` SSH alias and noninteractive sudo access must allow that
command. `canary-status` prints only the newest time, or `0` when there is none. Enable
user lingering so the session-host units keep running when logged out. The user units use
`~/Documents/cad-fixture-recipes`; adjust `ExecStart` if the installed checkout differs.

Progress stamps live in `~/.local/state/fixture-portal` (override with
`FIXTURES_STATE_DIR` for both scripts). Each contains the canary's Unix time, used as its
identity: `canary-fetched` means the puller's HTTP response contained it,
`canary-validated` means the handler accepted its shape, and `canary-delivered` means the
the session-host preflight succeeded. Compare them with `canary-status` to find where progress stopped.
A fetched stamp can advance while an older failing wake blocks the handler; check the
puller journal and its fourth-failure alert in that case.

The checker alerts `solidcraft` once per canary time (`canary-alerted-TIME` records a
successful alert). A canary older than 75 minutes, or no canary, names the VM timer.
After a 15-minute delivery grace period, a missing fetched stamp names the puller or
portal connection, a missing validated stamp names handler validation, and a missing
delivered stamp names the unreachable fixtures lead session. Failed SSH or invalid CLI
output also alerts, once per outage, instead of silently skipping the check. Failed
alert delivery leaves no marker and retries at the next tick.

Read failures with `journalctl --user -u fixtures-canary-check.service -u fixtures-wake-pull.service`
on the session host and `sudo journalctl -u fixture-portal-canary.service` on the VM. Check both timers
with `systemctl [--user] list-timers`. The checker and its alert transport must be
running for alerts to arrive.

Run the isolated delivery tests with `portal/deploy/tests/wake-canary.sh`. They stub HTTP,
SSH and the messaging CLI; they do not contact the VM or any session.


## Commands on the box

Run them as `fixtures` with the env file loaded:

```sh
sudo -u fixtures bash -c 'set -a; . /etc/fixture-portal.env; cd /opt/fixture-portal/portal; ./target/release/fixture-portal status'
```

`status`, `invite HANDLE`, `relink HANDLE`, `admin-url`, `redo …`, `import …`, `redecode [HANDLE]`, `remeasure [HANDLE] [--recipe PREFIX] [--dry-run]`, `delete-upload ID`,
`backup DIR`; `fixture-portal` with no command lists them.

## Pair intake and checking

`/me/files` accepts a native CAD file and an optional STEP of the same design. The bot's
`/api/bot/pairs` routes use `FIXTURE_BOT_TOKEN`. Set `FIXTURE_CHECK_TOKEN` in
`/etc/fixture-portal.env` to a different secret to enable `/api/check/pairs`; an unset or
empty secret leaves those routes at 404. Restart both portal instances after env changes.
The examples are in `deploy/fixture-portal.env.example`, and request shapes are in
[the README](README.md#checker-pairs-api). Both APIs remain excluded from the public
Caddy allowlist and are available through the tailnet address on :8443.

Pair inspection reuses `FH_CADMPEG_INVENTOR=/opt/fixture-portal/bin/cadmpeg` (0.6.6 at `66550bbc598e`, including STEP, IGES, ACIS, and Creo View support),
bubblewrap, and a 60-second timeout. Ensure `timeout`, `nice`, and `bwrap` are installed.
A STEP that fails inspection is reported with its own `step_problem` code (`too_large`,
`timeout`, `unreadable`, `no_solids`). An oversized request returns 413 and saves nothing; inspection failures within the size limit can save a good CAD file without its STEP. The
bot turns the code into its reply (see the README).
The SQLite migration runs at startup. Files live under `FH_DATA/pairs/`, outside served
paths, and the backup command includes them. Each CAD intake file has a 500 MB application cap, including a 500 MB total request ceiling;
the per-submitter rate is 10 new pairs per rolling 24 hours, and pair files count toward
portal volunteers' 5 GiB total storage cap. Changing the file cap requires changing
`pairs::MAX_PAIR_BYTES`, rebuilding, and adjusting Caddy's body limit if necessary.
Reload `deploy/stack/Caddyfile` (500 MB for CAD single-set, bundle, and public uploads) when deploying this change.
Publishing stays manual, including for rows whose submitters chose CC0.

Full builds now produce `fixture-portal` and `fixture-check`. Both live in each release under
`/opt/fixture-portal/current`; the portal's rolling restart is unchanged. `install.sh` creates
the checker system user, installs the four units, and enables both timers.
Routine `deploy.sh` updates only unit files whose content differs (`cmp`), with one daemon-reload
if any changed; it neither creates users nor enables timers. No token is created by either script.
The worker talks only to `http://127.0.0.1:8787`, using its own Bearer token, and never opens
the portal store. Missing tokens skip the services through `ConditionPathExists`.

For an existing installation, the owner runs this one-time setup on the VM after deploying
the checker binary and syncing the checkout (fresh installs already do this in `install.sh`):

```sh
id fixture-check >/dev/null 2>&1 || sudo useradd --system --user-group --no-create-home --shell /usr/sbin/nologin fixture-check
for name in fixture-check fixture-check-recheck; do
    for kind in service timer; do
        sudo install -m 644 "/opt/fixture-portal/portal/deploy/$name.$kind" "/etc/systemd/system/$name.$kind"
    done
done
sudo systemctl daemon-reload
sudo systemctl enable --now fixture-check.timer fixture-check-recheck.timer
```

The owner then creates the token on the VM, using the same value for the portal's
`FIXTURE_CHECK_TOKEN` and `/etc/fixture-check.token`. After installing the user, run these exact
commands in an interactive Bash session (the token is entered silently, never in argv):

```sh
sudo install -m 640 -o root -g fixture-check /dev/null /etc/fixture-check.token
read -rsp 'Checker token (same as portal FIXTURE_CHECK_TOKEN): ' fixture_check_secret; printf '\n'
printf '%s\n' "$fixture_check_secret" | sudo tee /etc/fixture-check.token >/dev/null
unset fixture_check_secret
sudoedit /etc/fixture-portal.env  # set FIXTURE_CHECK_TOKEN to that same value
```

Restart the portal copies with `portal/deploy/deploy.sh --restart` from the build host. Then on the VM:

```sh
sudo systemctl start fixture-check.service
sudo journalctl -u fixture-check.service --no-pager -n 20
systemctl list-timers 'fixture-check*'
```

Read checker stderr in journald with `sudo journalctl -u fixture-check.service` (use
`-u fixture-check-recheck.service` for weekly rechecks). Each listed status produces a line
such as `fixture-check: list http=200 bytes=123 run status=new seen=2 checked=2`.
`seen` counts rows in that response; `checked` counts distinct rows handled from it, within
the shared per-run cap. Empty lists append `(no rows)`; stopping at the cap appends
`cap reached`. HTTP errors and invalid lists log the HTTP status and response byte count
before the existing error line. Response bodies are never logged.
Each delivered row logs, for example,
`fixture-check: pair #42 -> pass (reads the same as its STEP reference (bodies, faces, volume, box)) in 1.2s, preview ok`.
The reason matches the sanitized posted reason; time includes claim, checking, status delivery,
and preview. Preview is `skipped` for failed/requeued rows or a missing renderer, or
`failed (CLASS)` with the existing short preview error class. Preview failures retain their
existing separate line and do not change the verdict. Logs contain no filenames, paths,
submitter data, or decoder messages. Run errors retain their error line and exit code 1.

`fixture-check.timer` runs every ten minutes; the weekly timer runs `--recheck`, listing `new`,
`partial`, and `fail`. Each run handles at most 20 distinct rows, claiming each with `checked`
before downloading. Both services share a nonblocking lock, so overlapping runs do not check
the same rows. A busy run causes the other to exit; its next timer activation retries. The cap
applies across all statuses in API order (`new` first); sustained arrivals may delay rechecks.

Each download goes into a fresh mode 0700 directory under `/var/lib/fixture-check`, removed on
completion or any handled error. A locked `ExecStopPost` cleanup also removes abandoned scratch
after forced service termination. Native size and SHA-256 and STEP SHA-256 are verified; optional
`step_size` is verified if present (the contract does not provide it). Downloads are capped at
300 MiB and HTTP responses at 4 MiB. The client disables proxies and redirects. Every tool
runs inside bubblewrap with a read-only system, no network, and only its scratch directory
writable. Every cadmpeg child has no stdin, its cwd/HOME/TMPDIR in scratch, nice 10, a 300-second deadline, a 1200 MiB address
space limit and disabled core dumps. Check stdout is streamed to a scratch file with a
512 MiB cap; eval JSON has the same cap. Both are parsed from a buffered file reader,
retaining counts, measurements, bounded loss codes and refusal metadata, rather than geometry
or diagnostic messages. Findings and bodies are aggregated one at a time. The retained summary
has a 256 KiB accounting budget; individual JSON tokens are limited to 1 MiB and retained strings
to 1 KiB, so hostile keys and strings cannot consume unbounded parser memory.
Other stdout and all stderr retain a 64 KiB head and tail with an omission marker; log size never
fails a check. Raw output is never logged. STEP exports stay on disk with a **2 GiB RLIMIT_FSIZE**
for every tool-created file: a 300 MiB input can expand substantially when converted to STEP.
A 25 ms watchdog stops process groups when scratch files total more than 4 GiB, available
filesystem space falls below a 4 GiB reserve, or eval JSON exceeds 512 MiB; the aggregate threshold can overshoot between samples. Raw reports and the
measurement STEP are removed after analysis, before preview conversion. Service scratch lives in
`StateDirectory` on disk, not the memory-backed runtime directory; locks remain in the runtime
directory. The public worker applies the disk watchdog to artifact downloads as well, with
bounded `gh` stdout (4 MiB of structured metadata) and head/tail progress logs. All child process groups
are killed/reaped on deadlines or report/disk overflow. The service runs as
`fixture-check` with a read-only system, hidden homes, private devices/tmp, loopback-only IP
access, `MemoryHigh=1G`, `MemoryMax=1500M`, `OOMScoreAdjust=800`, and `CPUQuota=50%`.
Only scratch and `/var/lib/fixture-check` (shared `StateDirectory=fixture-check`, mode 0700)
are writable; the latter stores bounded retry state keyed by row ID and native SHA-256.
The token is root:fixture-check mode 0640; the worker cannot read the portal env or upload store.

Results contain only numeric counts, mm³ volume, mm box extents, check error/warning counts,
seconds, distinct loss codes, a short reason, and cadmpeg version (including the report's git
revision when available). Losses alone do not lower a verdict. Check findings lower it to
`partial`; equal bodies/faces, volume within 0.1% of STEP, and extents within
`max(0.01 mm, 1e-5 * STEP diagonal)` pass. Unavailable comparison quantities are partial.
A STEP with zero decoded exact bodies, or only tessellated/mesh geometry (including
`FACETED_BREP`), is `partial` with `tessellated STEP: no exact geometry to compare`;
native metrics are retained. Measurements come from
`cadmpeg convert INPUT -o measure.step` (cadmpeg 0.6.12 or newer writes it even when its check finds errors) followed by
`solidcraft-cli eval measure.step --json-out eval.json`; cadmpeg JSON check findings supply
errors, warnings and loss codes. Both native and reference use this same path. Where evaluation
provides no distinguishing signal (notably faceted solids), a scan of DATA entity names
is limited to 4 MiB; strings/comments and schema hints do not determine the verdict.
The STEP scan uses its own `STEP_SCAN_CAP`; exceeding it declines this optional classification
and does not stop the check. Retry state and pair-list responses each retain their separate
4 MiB limits. Optional list field `step_schema` is accepted and never posted back.
Status posts contain only the curated summary and are capped at 32 KiB by both the checker
and `pairs::check_status` (whose routes are merged in `web.rs`). Downloaded public-run
`result.json` files have a separate 512 MiB disk cap and the same selective parser; raw reports
in that envelope are discarded before posting.
No STEP is graded on native check findings alone, with `no STEP reference`; truly unreadable STEP
is `partial` with `STEP unreadable`. Formats with no geometry reader yet are `partial` with `not checkable yet: no geometry reader for this format`
and get no preview: SolidWorks, Creo, and CATIA assemblies always, and Creo or NX parts when cadmpeg
refuses them or decodes no body (a decoded body is checked as usual, so a decoder update needs no
code change; the recheck timer picks these rows up again). Other native detection/decode errors, hash mismatches, and output limits fail. Memory kills,
resource-limit refusals, and allocation failures post `large` with `too large to check here; waiting for the large-file worker`, including
when analyzing STEP. Only timeouts and transient host load / portal HTTP errors requeue with
`new`: `requeued 1/3: timeout`, then `requeued 2/3: timeout`; the third timeout posts `large` with
`timed out 3 times`. The numeric `metrics.requeues` count is retained across runs in
`/var/lib/fixture-check/requeues.json`, because the list API omits prior results. Other transient
errors also fail on the third attempt. The bounded state holds at most 10,000 row/hash keys;
if it is full or corrupt the service fails rather than forgetting counts. Back it up along
with the portal data; do not delete it to retry the same file. A changed native hash starts
at zero. Failed status delivery retries the identical report up to three times;
if the portal stays down the service fails, and an owner may need to reset a stranded `checked`
row to `new` through the API. No client can guarantee delivery during a portal outage.

After a `pass` or `partial`, the worker first delivers the final status, then converts the
native with `cadmpeg convert NATIVE -o preview.step` in the row's scratch directory and runs
`solidcraft-cli snapshot preview.step --out preview.png --width 1200 --height 800 --view iso --no-grid`.
The renderer uses `SOLIDCRAFT_GPU=cpu`, cleared environment, scratch cwd/HOME/TMPDIR, no stdin,
nice 10, disabled core dumps, bounded captured output, process-group cleanup and a 120-second
deadline. Eval and snapshot children get a **2 GiB RLIMIT_AS**: its address reservations exceed 1200 MiB,
while the unit's `MemoryMax=1500M` still caps real memory. Conversion retains normal cadmpeg limits.
The PNG must have the PNG signature and a 1200×800 IHDR and be at most 2 MiB. It is posted as
raw `image/png` to `/api/check/pairs/<id>/preview` (204 success; 400 invalid PNG; 413 oversized).
Missing renderer, conversion/render failure, timeout, empty native geometry, invalid PNG and
upload errors produce a short sanitized log line; they never change the verdict or requeue a row.
Fail verdicts skip previews. Preview scratch files are removed with the row's other files.
Metric extent keys are `native_bbox_x_mm`, `native_bbox_y_mm`, `native_bbox_z_mm` and the
corresponding `step_` keys; counts and volume use `native_bodies`, `native_faces`,
`native_volume_mm3` and corresponding `step_` keys. Unavailable measurements remain omitted.

Defaults can be overridden in a systemd drop-in: `FIXTURE_CHECK_TOKEN_FILE`, `FIXTURE_CADMPEG`,
`FIXTURE_SOLIDCRAFT_CLI` (default `/opt/fixture-portal/bin/solidcraft-cli`),
`FIXTURE_CHECK_TIMEOUT_SECS`, `FIXTURE_CHECK_MEMORY_BYTES`, `FIXTURE_CHECK_CAP`,
`FIXTURE_CHECK_SCRATCH`, `FIXTURE_CHECK_STATE` (default `/var/lib/fixture-check`), and
`FIXTURE_CHECK_URL` (HTTP on literal 127.0.0.1 only). Keep scratch and state inside their
respective service writable directories. Restart the timer units after changing schedules.
For a pinned decoder update, use the guarded cadmpeg installation below. Its service starts
`fixture-check-recheck.service` after a successful installation.

To analyze two public synthetic STEP fixtures without a token or HTTP connection:

```sh
FIXTURE_CADMPEG=/path/to/cadmpeg FIXTURE_SOLIDCRAFT_CLI=/path/to/solidcraft-cli \
  fixture-check --analyze /path/to/public.step /path/to/public.step --out-dir /tmp/public-result
```

This mode copies both inputs into private scratch and prints the same sanitized result JSON.
With `--out-dir DIR` it also writes `result.json` and attempts `preview.png` beside it. Without
an output directory it logs that the preview is skipped. Preview failures remain nonfatal.
Never use private submissions for local analysis outside the server.

## The large-file worker follows the VM's tool versions

`fixture-check` refuses to run when its solidcraft-cli or cadmpeg differs from the VM's. The VM's
updaters move to a new release within the hour, so a worker that also moves to "latest" can land
on a release the VM has not installed yet and fail every check until the VM catches up. The large
worker therefore never runs ahead: `fixtures-large-cli-update.service` and
`fixtures-large-cadmpeg-update.service` run `portal/deploy/large-follow-vm.sh cli|cadmpeg`, which
reads `pairs.versions` from the portal's checker list API and installs exactly that.

- `cli`: `solidcraft-cli-update.sh --version X.Y.Z`, which switches to a kept
  `solidcraft-cli.X.Y.Z` copy at once, or else downloads and checks that exact release. The VM's
  own unit runs the script bare and still follows the latest release.
- `cadmpeg`: installs, through `cadmpeg-update.sh`, the staged candidate or a kept `cadmpeg-*`
  copy whose `--version` line equals the VM's. cadmpeg is built from source, so with no such copy
  the unit fails with the VM's commit named: stage a build of it as the candidate.

`fixtures-large-check.service` starts both updaters as `ExecStartPre` before every check, so the
worker's tools equal the VM's at check time even when the VM updates between timer runs; a
follow failure fails that run with the updater's own line.
- `large-follow-vm.sh --dry-run cli|cadmpeg` prints what would happen. `tests/large-follow-vm.sh`
  covers the logic offline.

## Updating cadmpeg

The only way to install cadmpeg on the portal VM or the session host's large-file worker is
`portal/deploy/cadmpeg-update.sh CANDIDATE_BINARY`. This includes the first installation,
release updates, local builds and rollback candidates. A candidate must pass the reference
checks on each host. Copying a binary into a staging path is fine; the updater alone replaces
`bin/cadmpeg`. Dependencies: Bash, Python 3, GNU coreutils (`timeout`, `install`, `sha256sum`),
and util-linux (`flock`). No Python packages are needed.

Configuration mirrors the CLI updater:

| Variable | Default | Session-host setting |
|---|---|---|
| `CADMPEG_BIN_DIR` | `/opt/fixture-portal/bin` | `$HOME/.local/lib/fixtures-large` |
| `STATE_DIRECTORY` | `/var/lib/cadmpeg-update` | `$HOME/.local/state/cadmpeg-update-large` |
| `CADMPEG_REF_DIR` | `$STATE_DIRECTORY/refs` | same rule |
| `CADMPEG_SMOKE_DIR` | `cadmpeg-smoke` beside the script | same rule |
| `CADMPEG_TIMEOUT` | `300` seconds per command | raise only for a reviewed reference |

The state directory holds a lock, `status` and, after installation, `recheck`. Scratch is
removed at exit. Refusals exit nonzero and write `refused VERSION: REASON` to `status`.
The current binary stays in place. Success keeps it as `cadmpeg-OLD_VERSION` beside the
new binary (a hash suffix distinguishes earlier builds with the same version), atomically
renames the tested copy over `cadmpeg`, and writes `cadmpeg.VERSION` with its version and
SHA256. Keep the candidate's source commit in its `--version` output when building from source;
the note preserves that complete first line for the portal's revision reader.

### Seed the references and baseline once

There are no native `.f3d`, `.ipt` or `.sldprt` reference parts of our own in this checkout.
`generated/freecad` contains our FreeCAD-made fixtures, and `cli-smoke/01-box.step` is an
existing reference we made ourselves. Native files must stay on the hosts. Never add upload
files or third-party CAD files to Git, including public CC0 ones.

On the host, select one small public upload in each native format, verify that each has
explicit `cc0` consent and is approved for public use, and download/copy its native file into
`refs/` under neutral names such as `box.f3d`, `block.ipt` and `plate.sldprt`. Consent alone
is not publication: publishing remains manual. Use the owner download links for the selected
public rows or the existing approved public download URLs. Do not seed from private uploads.
Keep the selected row IDs, consent evidence and source URLs in a host-side receipt outside the
checkout. For example, on the VM, with the three verified public URLs supplied by the operator:

```sh
sudo install -d -o "$USER" /var/lib/cadmpeg-update/refs
refs=/var/lib/cadmpeg-update/refs
curl -fL "$PUBLIC_CC0_F3D_URL" -o "$refs/box.f3d"
curl -fL "$PUBLIC_CC0_IPT_URL" -o "$refs/block.ipt"
curl -fL "$PUBLIC_CC0_SLDPRT_URL" -o "$refs/plate.sldprt"
cp portal/deploy/cli-smoke/01-box.step "$refs/01-box.step"
STATE_DIRECTORY=/var/lib/cadmpeg-update \
  portal/deploy/cadmpeg-update.sh --write-baseline /absolute/path/to/trusted/cadmpeg
```

`--write-baseline` executes the same commands but installs nothing and creates no recheck
marker. Use a trusted binary that supports every portal command exactly as the portal runs it
(cadmpeg 0.6.12 or newer: `convert` writes its output when its check finds errors). Validate the
parts and measurements by hand before trusting the result. Review the resulting
`portal/deploy/cadmpeg-smoke/baseline.json`, keyed by reference file name, and commit only that
JSON. It includes input SHA256s, exit codes, SolidWorks native bodies/faces/volume/bounds, and
complete inspect summaries. `inspect` is container-only and supplies no decoded geometry;
its identity and any codec counts are compared as reported. Body and face counts and exits
must match exactly; volume tolerance is 1e-6 relative, bounds tolerance is 1e-6 mm per axis.
A legitimate nonzero `check` finding can be recorded; usage errors, crashes, timeouts,
missing outputs or invalid measurements cannot establish a baseline.

A native format with no CC0 reference yet is allowed: the updater records it in
`cadmpeg-smoke/unchecked.json` and names it in its status and in `cadmpeg.VERSION` ("unchecked
until CC0 references exist"). Our own STEP reference and at least one native part are required.
As of 2026-11-20 the references on both hosts (the VM's /var/lib/cadmpeg-update/refs and the session host's
~/.local/state/cadmpeg-update-large/refs) are box.f3d (a public CC0 upload), plate.sldprt (a
volunteer's plain recipe block, released CC0 by its author, with their Windows user name stripped from
its properties at their request, so it may be published),
p01a.ipt (a volunteer's P01a recipe block, released CC0 by its author; kept on the hosts only, since
its embedded save path carries a personal name), and 01-box.step. Every native format is checked:
Fusion, Inventor, and SolidWorks, plus STEP. Each host's refs-receipt.txt records where each file came from.

The checked-in baseline was empty before the references were seeded. Installation refuses until an operator seeds it. Do not invent expected
measurements or regenerate a baseline just to make a refused candidate pass. Regenerate only
after reviewing a deliberate result change, using the same `--write-baseline` command with a
trusted binary. Copy the identical references and reviewed baseline to the session host; file hashes
prevent silently comparing different inputs. A changed reference set also requires a reviewed
baseline. The session host can seed its own baseline with the environment settings above if needed.

### Install on the VM and the session host

From the deployed checkout on the VM, install the oneshot unit once, stage a separately built
or fetched candidate, then start the unit. Its post-step consumes `recheck` and starts the
existing `fixture-check-recheck.service`:

```sh
sudo install -m 644 portal/deploy/cadmpeg-update.service /etc/systemd/system/
sudo systemctl daemon-reload
install -m 755 /absolute/path/to/candidate /var/lib/cadmpeg-update/candidate
sudo systemctl start cadmpeg-update.service
cat /var/lib/cadmpeg-update/status
```

For a direct invocation on the VM (same guarded path):

```sh
STATE_DIRECTORY=/var/lib/cadmpeg-update \
  portal/deploy/cadmpeg-update.sh /absolute/path/to/candidate
# After success, consume its recheck request:
sudo systemctl start fixture-check-recheck.service
rm -f /var/lib/cadmpeg-update/recheck
```

On the session host, put the identical references in `$HOME/.local/state/cadmpeg-update-large/refs`
and the reviewed baseline in the deployed checkout. The user unit uses the same checkout path
as `fixtures-large-cli-update.service`; adjust `ExecStart` if the checkout is elsewhere:

```sh
mkdir -p ~/.local/state/cadmpeg-update-large/refs ~/.config/systemd/user
cp portal/deploy/fixtures-large-cadmpeg-update.service ~/.config/systemd/user/
systemctl --user daemon-reload
install -m 755 /absolute/path/to/candidate ~/.local/state/cadmpeg-update-large/candidate
systemctl --user start fixtures-large-cadmpeg-update.service
cat ~/.local/state/cadmpeg-update-large/status
```

Or invoke the script directly, then start the large worker after success:

```sh
CADMPEG_BIN_DIR="$HOME/.local/lib/fixtures-large" \
STATE_DIRECTORY="$HOME/.local/state/cadmpeg-update-large" \
  portal/deploy/cadmpeg-update.sh /absolute/path/to/candidate
systemctl --user start fixtures-large-check.service
rm -f ~/.local/state/cadmpeg-update-large/recheck
```

The VM cannot send session messages. The session host's hourly `cli-watch.sh` also reads
`/var/lib/cadmpeg-update/status` over SSH and its local cadmpeg status, and alerts once per
host and refused candidate version. `CLI_WATCH_LARGE_CADMPEG_STATUS` overrides the local path.
The existing SSH account needs `sudo -n cat /var/lib/cadmpeg-update/status` access, as it does
for the SolidCraft status. Keep the hourly watcher enabled after installing the updated script.

Check command coverage and the smoke tests without building Rust:

```sh
bash -n portal/deploy/cadmpeg-update.sh portal/deploy/cli-watch.sh
python3 portal/deploy/cadmpeg-smoke/check-commands.py
PYTHONDONTWRITEBYTECODE=1 python3 -m unittest discover -s portal/deploy/cadmpeg-smoke -p 'test_*.py' -v
```

The drift guard snapshots relevant Rust source files and the command inventory. It deliberately
requires review even for unrelated edits in those files, rather than trying to parse Rust
command builders with regular expressions. After a Rust change, review every invocation,
update `commands.json`, the command comment in `cadmpeg-update.sh` and `out.md` as needed,
then run `check-commands.py --record`. New files using cadmpeg, the process wrappers or
command builders are included automatically. Never refresh the inventory without that review.

## Large-file worker on the build host

The VM runs the portal, the ordinary checker (300 seconds per tool, 1500 MB service memory
cap), and weekly rechecks. Its memory refusals and third timeout move a pair to `large`.
The startup migration also moves old failures with exactly `timed out 3 times` or
`too large to check here` into that queue once. Volunteer pages and the owner dashboard
show these rows as checking. The build host's `fixture-check --large` drains this queue serially,
using the same bubblewrap, check, convert, eval, comparison and preview path as the VM.

Set `FIXTURE_LARGE_CHECK_TOKEN` in the portal's `/etc/fixture-portal.env` to a new secret,
different from `FIXTURE_CHECK_TOKEN` and `FIXTURE_BOT_TOKEN`, then restart both portal copies.
The large token grants only the check list (default status `large`; `public` is also allowed), downloads,
claims, status and preview posts for `large` and `public` rows (see the public-pair worker below).
Other rows and all other routes return 404.
The ordinary token retains its existing access and cannot claim large leases.

`POST /api/check/pairs/<id>/claim` returns 204 when its atomic two-hour lease succeeds,
409 while a lease is active, and allows another claim after expiry. Crashed workers leave
the row `large` until the lease expires. A large worker posts the preview before the final
status, because the final status removes its access to the row. Its results store
`checked_on=large`; bot pair JSON exposes `checked_on: "large-file worker"` (otherwise null).
Recipe uploads on `/api/bot/uploads` also include `checked_on`, currently null.

The list includes `versions.cadmpeg` and `versions.solidcraft_cli`: the last version lines
reported by the ordinary VM checker in status posts (`reader` and `renderer`). Deploy the
updated VM worker and run it on a queued pair to seed these before starting the build host. The large
worker checks both tools' own `--version` lines before claiming anything and refuses if either
is missing or differs. The version check does not install tools. The build host's `solidcraft-cli`
follows releases the same way the VM's does: `fixtures-large-cli-update.timer` (a user unit,
hourly) runs `solidcraft-cli-update.sh` against `~/.local/lib/fixtures-large`, with the same
checksum and reference-file checks, so both hosts move to a release within the hour. cadmpeg
is installed through `cadmpeg-update.sh` on both hosts, using the same candidate SHA256,
reference files and baseline. Never copy a candidate over either live cadmpeg binary.

```sh
cp portal/deploy/fixtures-large-cli-update.{service,timer} ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now fixtures-large-cli-update.timer
```

An updater keeps its current CLI when a release measures the reference files in
`cli-smoke/` differently from `baseline.json`, and says why only in its status file.
`fixtures-cli-watch.timer` (the session host, hourly at :25) reads both hosts' versions and status and
tells the fixtures channel (`<msg-cli> say solidcraft`): once per host and refused version, with
the first rows that differ, and once per host and latest release when a CLI is more than one
minor version behind. When the new numbers are right (work one out by hand), regenerate
`baseline.json` from that release's `eval` output and the next hourly run installs it.

```sh
cp portal/deploy/fixtures-cli-watch.{service,timer} ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now fixtures-cli-watch.timer
```

`--large` reads `FIXTURE_LARGE_CHECK_TOKEN_FILE`, never the ordinary token file. Its defaults
are 3600 seconds per tool, 16 GiB address space and a 5 GiB download cap (the portal still
caps each CAD intake file and request at 500 MB). Override the deadline with `FIXTURE_CHECK_TIMEOUT_SECS`
and address space with `FIXTURE_CHECK_MEMORY_BYTES`; the existing cap, scratch, state, tool
path and URL settings also apply. It never posts `large`: an actual timeout fails with
`large-file worker timed out`, and a resource refusal fails with
`large-file worker resource limit exceeded`. Transient HTTP/host errors stop the run and
leave the lease for expiry. It accepts an HTTPS portal URL on the tailnet; plain HTTP is
restricted to literal 127.0.0.1 as on the VM. Proxies and redirects remain disabled.

On the build host, install bubblewrap and matching tools, and build the same `fixture-check` release
from this checkout through buildq:

```sh
buildq run fixtures "$PWD" -- cargo build --release --manifest-path portal/Cargo.toml --bin fixture-check
```

The user unit expects the binary at
`~/Documents/cad-fixture-recipes/portal/target/release/fixture-check`; adjust `ExecStart` with
a user-unit override if your installed binary is elsewhere. Create its private configuration:

```sh
mkdir -p ~/.config/fixture-portal ~/.config/systemd/user
chmod 700 ~/.config/fixture-portal
install -m 600 /dev/null ~/.config/fixture-portal/large-check.token
read -rsp 'Large checker token (same as portal FIXTURE_LARGE_CHECK_TOKEN): ' large_check_secret; printf '\n'
printf '%s\n' "$large_check_secret" > ~/.config/fixture-portal/large-check.token
unset large_check_secret
cat > ~/.config/fixture-portal/large-check.env <<'ENV'
FIXTURE_CHECK_URL=https://fixtures.<tailnet-host>:8443
FIXTURE_CADMPEG=/absolute/path/to/matching/cadmpeg
FIXTURE_SOLIDCRAFT_CLI=/absolute/path/to/matching/solidcraft-cli
FIXTURE_CHECK_TIMEOUT_SECS=3600
ENV
chmod 600 ~/.config/fixture-portal/large-check.env
install -Dm755 portal/deploy/fixtures-once ~/.local/lib/fixtures-large/fixtures-once
cp portal/deploy/fixtures-large-check.{service,timer} ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now fixtures-large-check.timer
systemctl --user start fixtures-large-check.service
journalctl --user -u fixtures-large-check.service -n 30
```

These are systemd **user** units on the build host, separate from the VM's system units; no deploy
script installs or enables them. The timer runs every 30 minutes. `Nice=10` and
`MemoryMax=16G` keep work bounded. A shared flock prevents overlapping local runs; portal
leases arbitrate workers on different machines. Each pair gets a fresh mode 0700 scratch
directory under `%t/fixtures-large-check`, removed after the pair, including handled errors.
The locked `ExecStopPost` removes scratch abandoned by forced termination. Retry state lives
under `%S/fixtures-large-check` (mode 0700); neither private uploads nor tool output belongs
in logs. Enable user lingering if the timer must run while logged out.

## Public-pair worker on the build host

Public pairs (consent `cc0`, not test pairs) are checked on GitHub's free runners, not on our
machines. Once `FIXTURE_CHECK_PUBLIC_HANDOFF=1` is set for the VM checker (a drop-in
`/etc/systemd/system/fixture-check.service.d/public-handoff.conf`, and the same for
`fixture-check-recheck.service`, with `[Service]` and `Environment=FIXTURE_CHECK_PUBLIC_HANDOFF=1`;
the checker does not read `/etc/fixture-portal.env`; set it only after the worker below runs), the VM checker no longer checks them: when it picks one it posts status
`public` (`waiting for the public runner`), the way it hands pairs to `large`. Without the switch
it checks them itself, so nothing waits on a worker that isn't running. Volunteer pages and the
owner dashboard show `public` rows as checking.

`fixture-check --public` runs on the build host and runs no CAD tool. Per run it takes at most one pair
from the `public` queue and:

1. claims it (the same four-hour lease and three-claim limit as `large` pairs; a pair claimed three
   times without a result fails with `Could not check on the public runner: the check stopped before
   it finished, three times.`);
2. reads the VM checker's tool versions from the list (`versions`) and passes the cadmpeg commit
   (`versions.cadmpeg_rev`, which the portal reads from the `cadmpeg.VERSION` note beside the
   checker's cadmpeg) and the SolidCraft release
   (`vX.Y.Z` from the `solidcraft-cli` line) to the workflow;
3. downloads the files, uploads them as `pair-<id>-<request>.<ext>` and
   `pair-<id>-<request>-step.step` to the **draft** release `check-inputs` of
   dutchman-cad/fixtures (created as a draft when missing; a published release with that tag is
   refused), with the signed-in `gh` command, so there is no extra secret. A successful check deletes its inputs; a failed one keeps them for 7 days so it can
   be run again, and each run removes inputs older than that;
4. dispatches `pair-check.yml` with a fresh random `request_id`, finds the run by that id in its
   name, and looks at it **no more often than every 120 seconds** (the GitHub API limit is shared),
   for at most three tool limits plus an hour, never past 3 hours 45 minutes;
5. downloads the run artifact `pair-<id>-result` and posts nothing unless `result.json` is for the
   portal's files (`native_sha256` and `step_sha256` equal) and the run's `cadmpeg` and
   `solidcraft_cli` version lines equal the VM's;
6. posts the preview picture, then the report exactly as the large-file worker posts its own. A
   tool step that hit a limit sets `stopped_step` and `stopped_why` from the run's step list, with
   the same reason text; `checked_on` is stored as `public`, and bot pair JSON shows
   `checked_on: "public runner"`;
7. always deletes the uploaded assets afterwards, also after a failure. Assets left by a worker
   that died are removed at the start of the next run.

A run that fails before it produces a verified result (GitHub unreachable, no artifact, a timeout,
a hash or version mismatch) posts nothing and leaves the lease to expire, like the large-file
worker's retry path. A design of 2 GB or more is too big for a GitHub release asset: it fails with
`Too big to check for now: the design is larger than the public runner accepts.`

**One token covers both workers.** The portal's `FIXTURE_LARGE_CHECK_TOKEN` (and the build host token
file `~/.config/fixture-portal/large-check.token`) now grant the check list, downloads, claims,
status and preview posts for rows in status `large` or `public`; the list defaults to `large`, and
`?status=public` lists the other queue. A worker cannot post `large`, `public`, `new`, or
`checked`. No setup script changes.

The worker reads `FIXTURE_LARGE_CHECK_TOKEN_FILE`, `FIXTURE_CHECK_URL` (an HTTPS tailnet URL),
`FIXTURE_CHECK_SCRATCH`, and `FIXTURE_CHECK_TIMEOUT_SECS` (per tool; 1800 by default, 10 to 6000,
sent to the workflow). It needs the pinned `fixture-check` binary
(`~/.local/lib/fixtures-large/fixture-check`, as the large-file worker's updater keeps it) and a
`gh` signed in with push access to dutchman-cad/fixtures.

```sh
cat > ~/.config/fixture-portal/public-check.env <<'ENV'
FIXTURE_CHECK_URL=https://fixtures.<tailnet-host>:8443
ENV
chmod 600 ~/.config/fixture-portal/public-check.env
install -Dm755 portal/deploy/fixtures-once ~/.local/lib/fixtures-large/fixtures-once
cp portal/deploy/fixtures-public-check.{service,timer} ~/.config/systemd/user/
systemctl --user daemon-reload
systemctl --user enable --now fixtures-public-check.timer
systemctl --user start fixtures-public-check.service
journalctl --user -u fixtures-public-check.service -n 30
```

The unit runs every 15 minutes under `flock`, so a long wait for GitHub skips the timer ticks that
come during it. `Nice=10` and `MemoryMax=1G` bound it; nothing private is on GitHub, because only
CC0 pairs are handed over, and the assets exist only while a run is in flight.

## Owner submission pages

Set `FH_OWNER_LOGINS=your-github-login@github` in `/etc/fixture-portal.env` (comma-separated
Tailscale login names, whitespace around entries is ignored), and set
`FH_ADMIN_BASE_URL=https://fixtures.<tailnet-host>:8443`. Restart both portal copies
with `portal/deploy/deploy.sh --restart` after changing these settings.

`/owner/pairs` is the private submission dashboard; `/owner/pairs/<id>` is the View
link returned in bot pair rows as `view_url`. These links contain no token or secret.
Every `/owner/...` request, including previews and pair/bundle downloads, requires
exactly one `Tailscale-User-Login` header whose value matches an entry in
`FH_OWNER_LOGINS`. Missing or other identities and an empty allowlist receive 404.
No other identity header, admin token, cookie or Bearer token grants owner access.

The trust boundary is the front: Funnel :443 reaches Caddy's public site on loopback
:8080, which 404s `/owner/...`; Funnel requests carry no Tailscale identity header.
Tailnet-only `tailscale serve` :8443 adds the identity header and proxies through
Caddy :8081 to the portal. Keep both Caddy sites and the portal bound to loopback,
keep :8443 out of `AllowFunnel`, and preserve Serve's identity header on the admin
proxy. Direct access to the portal or an untrusted proxy that supplies that header
would bypass this boundary. The public Caddy allowlist must never include `/owner/*`.

Owner pages and downloads use `Cache-Control: no-store`. Downloads reuse the admin
streaming handlers and send attachments. The preview slot only displays an existing
`FH_DATA/pairs/<id>/preview.png`; these pages do not generate images.

## Weekly advisory check

`.forgejo/workflows/audit.yml` runs `cargo audit` against `portal/Cargo.lock` every Monday at
06:17 UTC, on demand, and on any push to `main` that changes the lock file. When it finds a
vulnerability, the run goes red and `portal/deploy/advisories.py` opens (or updates) a single
issue titled "Dependency advisories" in this repository, with the package, installed version,
advisory id, severity, and fixed-in version. Yanked and unmaintained warnings do not fail the
run. When a later run finds nothing, the script comments and closes the issue.

## Private report puller

`fixture-reports-pull.timer` runs `fixture-portal reports pull` every five minutes as
`fixtures`, using `FH_DATA=/var/lib/fixture-portal`. `deploy.sh` installs its service
and timer alongside the checker units. The Worker deployment enables the timer after
provisioning its credentials; installing these files alone does not enable it.

Set `FIXTURE_REPORTS_URL=https://<worker-host>` in `/etc/fixture-reports.env` and put
the Worker pull bearer in `/etc/fixture-reports.token`. Both must be readable by
`fixtures`; keep the token mode 0640, owned by root and group `fixtures`. The URL file
is also read by the portal for Discord claims, so both running copies use the same
configuration. Missing URL or token causes a quiet successful skip with one log line.
HTTPS is required except for literal loopback HTTP in tests. Redirects and proxies
are disabled. The service uses a shared lock, private temporary storage, a 256 MiB
memory limit, and mode 0077 for files it creates.

Attachments live at `/var/lib/fixture-portal/reports/<id>/bundle`.
They are private and served only as admin attachments. Include this directory
and `portal.db` in private backups. A checksum or size mismatch leaves `pull_error` on
the entry and never removes the Worker copy. Each pull also removes attachments whose
group has been fixed for 30 days. Deletion on request scrubs the local entry and queues
`DELETE /internal/reports/<id>/all`; unsuccessful deliveries retry on later runs.
No Worker status delivery is configured. Keep report admin and bot routes out of the
public Caddy allowlist.

## Installing the report reader

Deploy a release containing the report-reader routes and CLI to both portal
instances through the usual release process. No environment variable, service
restart for minting, Caddy allowlist change, or reader sudo rule is needed.
The API is reached on the existing tailnet-only portal HTTPS origin on port 8443.

One-time provisioning on `fixtures-vm` (administrative access is needed only for
provisioning; replace `/home/READER` and `READER:READER` with the actual reader account):

```sh
# Run as an administrator on the VM. Mint as the DB service account.
# The staging file must not already exist; choose a fresh path when rotating.
sudo -u fixtures env FH_DATA=/var/lib/fixture-portal \
  /opt/fixture-portal/current/fixture-portal reports reader-token \
  --out /var/lib/fixture-portal/report-reader-token.new
sudo install -d -m 700 -o READER -g READER /home/READER/.config/fixture-portal
sudo install -m 600 -o READER -g READER \
  /var/lib/fixture-portal/report-reader-token.new \
  /home/READER/.config/fixture-portal/report-reader-token
sudo rm /var/lib/fixture-portal/report-reader-token.new
```

On each reader machine, install the client from this checkout and copy the
credential from the VM reader account without printing it:

```sh
install -Dm755 portal/deploy/report-read ~/.local/bin/report-read
install -d -m 700 ~/.config/fixture-portal
(umask 077; scp fixtures-vm:.config/fixture-portal/report-reader-token \
  ~/.config/fixture-portal/report-reader-token)
chmod 600 ~/.config/fixture-portal/report-reader-token
# Existing ~/.config/fixture-portal/admin-url supplies the portal origin.
# If absent, set FIXTURES_REPORT_URL to the existing tailnet HTTPS origin :8443.
report-read --list --limit 5
report-read REPORT_PREFIX --json
```

Use the VM's actual reader home if it is not under `/home`. `FIXTURES_REPORT_TOKEN_FILE` points the client at a token file elsewhere.
Readers need neither SSH nor DB access after installation. Mint once and distribute
that same dedicated credential to authorized readers; each mint rotates it, so
refresh all installed copies when rotating. A missing token or failed pull is not
silently replaced with a privileged DB query. No live token is included in this repo.
