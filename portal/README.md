# fixture-portal

Public CAM instructions for assistants are at [/agents.txt](https://fixtures.dutchmancad.xyz/agents.txt), with recipe data at [/cam-recipes.json](https://fixtures.dutchmancad.xyz/cam-recipes.json). The source guide is [agents.txt](agents.txt). Private links accept a single ZIP at `POST /v/{token}/bulk` (multipart `bundle`); use `Accept: application/json` for file receipts, retained at `/v/{token}/bulk/{id}`.

A guided website for the CAD fixture recipe volunteers. It replaces the Discord back-and-forth.

- **One private link per volunteer** (`/v/<64 hex chars>`). No accounts or passwords.
- **Card first:** app versions, licence, the "by hand" statement and the CC0 dedication. Nothing can
  be uploaded before both boxes are ticked.
- **Pick apps:** Inventor, Fusion, SolidWorks, Creo, CATIA, NX, Solid Edge, Alibre Design, and Onshape. Each app gets its own ordered list of files; Fusion includes the CAM section.
- **One file per screen, built for a second monitor:** numbered steps, the booklet's figure and a
  large drop zone side by side, with nothing to scroll or expand. The whole page accepts a dropped
  file; the file picker is the fallback. Every file is also kept in one local folder per app
  (e.g. `Fixtures-Inventor-2025`) as the volunteer's backup.
- **Automatic check on upload:** cadmpeg decodes the file (in bubblewrap: no network, read-only
  system, 60 s limit, `nice 19`), `solidcraft-cli eval` measures it, and the result is compared
  with `../expect.json`. The volunteer sees "matches", or what differs plus a hint: it matches
  another twin (made from the wrong file), it's upside down, it's turned 90°, or a twin is identical
  to its `a` (the change didn't save). SolidWorks parts use cadmpeg’s native B-rep measurements and typed sheet-metal parameters; assemblies are received and checked by hand.
- **Drawings (D recipes):** a drawing goes in one drop with its exports, kept beside it under the
  same name: a DXF of its sheets (or a `.zip` of one DXF per sheet), and a PDF if the volunteer
  has one (optional), from Inventor (`D05a.idw`), SolidWorks (`D05a.slddrw`), and Fusion, whose
  drawings arrive as a Fusion Archive (`D01a.f3z`). Nothing reads drawings yet, so they are checked by hand; the admin page
  links each export beside the file, and `delete-upload` removes them with it. D04, the bracket
  the Inventor and SolidWorks drawing shows, is an ordinary part and is checked automatically.
- **Questions widget** (bottom-right, on every page): a text box plus a screenshot drop zone that
  also takes a pasted image. With `ANTHROPIC_API_KEY` set,
  an AI helper answers in seconds (recipe, latest check result and screenshot as context) and hands
  over to a person when unsure. The volunteer can always press "Ask a person".
- **Redo requests:** the team can ask for a file again, with a reason the volunteer sees (from a
  file's row on the admin page, or `fixture-portal redo`). Asking for an `a` can also ask for its
  uploaded twins; they wait until the new `a` is in. Redos follow the baseline in the volunteer's
  flow; the progress page lists them, and the old file is kept. The same file dropped again is refused.
  A redone file gets a new name, never the old one: `P04c-v2.ipt`, then `P04c-v3.ipt`. Saving
  over the first file would lose it, and for a part would change every assembly that uses it, so
  a redo saved under any other name is refused. Twins of a redone `a` open `P04a-v2`.
  Each upload records the booklet version it was made with.
- **Start here:** each chosen app/version shows three sections with counts of files left:
  **1. Baseline** — "Everyone does these."; **2. We need these** — "Nobody has sent these
  yet for <app version label>."; **3. Already covered** — "Do these at the end."
  The files of a recipe group build on each other, so section 2 works by group: a group with
  any file nobody has sent yet (for that app and version) goes there whole, started from its
  first file even where that one is covered, shown as "F10 (a–h, 5 still needed)". Its count
  is the files left to make in those groups. Section 3 holds the groups where every file is
  covered. Baseline files stay in section 1, finished or not; finished files show in the done
  colour. Everything is in recipe order (F01, F02 …, and a, b, c … inside a group) on Start
  here, the full list, and the next-file walk. Groups update from uploads. Only the step page
  shows a small label beside the title: "Baseline", "We need this", "Already covered: do at
  the end", or "Done" when finished. After focus and baseline come redos, then the needed
  groups, then the covered ones, then skipped files. Files wait for their bases. The Start
  with button uses the same next-file selection as the flow.
- **A volunteer's own batch:** `fixture-portal focus HANDLE S01 S02 …` puts those recipes first in
  that volunteer's flow, in that order, ahead of the baseline and the high-priority sets; their
  Start here panel lists them marked "For you". `focus HANDLE --clear` ends it.
- **A volunteer's plan across years or releases:** `fixture-portal plan HANDLE creo-13 P01a P02a …`
  (or `catia-r2024` for CATIA V5-6R2024, `nx-2412` for NX 2412,
  `solidedge-2026` for Solid Edge 2026, `alibre-28` for Alibre Design 28, or `onshape`)
  asks for every file in that one flow first, then only the listed files in each of their other
  flows, made fresh in each. Their page shows "Your plan" in place of Start here, with where to
  go next; the other flows count and walk only those files. `plan HANDLE --clear` ends it.
- **Inventor only, Fusion only:** a recipe can name more than one app ("Inventor and SolidWorks
  only", the D05 drawing; "Inventor, SolidWorks, FreeCAD and Fusion only", the D04 bracket, whose
  FreeCAD and Fusion parts, which the Fusion flow asks for too). A recipe marked Inventor only (and the Feature history sets, X and
  E) is left out of the SolidWorks flow; one marked Fusion only (F15 onward, Fusion's Feature
  history) is Fusion's alone. Each step page lists the values the check compares (volume, extents,
  and, for sheet metal, the flat-pattern size) so a volunteer can check them before saving.
- **Admin page:** volunteers and their progress, questions waiting for a person (answer in place),
  recent uploads with results, each volunteer's card, files, measurements, and decoder logs.

The site reads `../recipes.html` directly (and re-reads it when it changes), so the booklet and
the site always agree. Expected values live in `../expect.json`, keyed by file id.

Every file keeps the recipe revision it was made from (the `r` number under the recipe's ID) and
is judged by the recipe as that revision gave it (`revisions` in `expect.json`), so an older file
stays a data point and a change to one recipe never dates the others. Its page lists what changed
since. When the answer key changes, stored files are judged again from their measurements. Files
made before a revision that asks for a new file, and that don't meet today's recipe either, show up
as redo suggestions on the admin page's Recipe revisions (or `fixture-portal changes`).
`fixture-portal dataset` lists every stored file with its path, revision, and result. After a reader fix, `fixture-portal redecode [HANDLE]` reads the stored files our reader
couldn't open again with today's cadmpeg and judges the ones that open now, like a new upload;
files that still don't open keep their result.
`fixture-portal remeasure [HANDLE] [--recipe PREFIX] [--dry-run]` measures stored uploads again
with today's tools and re-judges changed measurements. Hand-checked verdicts stay fixed;
changes and failures are logged. `--dry-run` reports changes without saving them.

Public links use `FH_BASE_URL`, defaulting to `https://fixtures.dutchmancad.xyz`.
Production setup and the Cloudflare Worker proxy are documented in [DEPLOY.md](DEPLOY.md).

## Run it locally

```sh
cd ~/Documents/cad-fixture-recipes/portal
CARGO_TARGET_DIR=$PWD/target nice cargo build --release
export FH_CADMPEG_INVENTOR=~/Documents/GitHub/cadmpeg/target/release/cadmpeg
export FH_CADMPEG_F3D=~/Documents/GitHub/cadmpeg/target/release/cadmpeg   # same binary; not a worktree build
export FH_BASE_URL=http://127.0.0.1:8787             # local links only
export FH_SOLIDCRAFT_CLI=~/.local/bin/solidcraft-cli
./target/release/fixture-portal invite testvol     # prints the volunteer link
./target/release/fixture-portal serve              # prints the admin link
```

SolidWorks `.sldprt` recipes use the shared `FH_CADMPEG_INVENTOR` binary: `dump`
provides typed sheet-metal parameters and `measure --json` provides native B-rep volume
and bounds (verified with cadmpeg 0.6.12). Geometry uses the same answer-key tolerances
as the other recipe checks. Sheet thickness and bend radius use 0.02 mm; K-factor uses
0.0001. Per-flange radius and K-factor override the sheet defaults. Conflicting or unavailable
parameters, missing geometry, and loose conservative boxes remain unchecked with a reason.
Mesh volumes and saved mass properties never substitute for native measurements.
The existing answer-key items requiring hand review still do; assemblies and drawings stay
checked by hand. Outcomes retain partial geometry and sheet readings under `solidworks`,
with the ordinary `measured` field present when both volume and bounds are available.

For a local SolidWorks recipe check without storage or HTTP:
`fixture-check --recipe /absolute/path/P01a.sldprt /absolute/path/expect.json P01a`
uses `FIXTURE_CADMPEG` and the same bubblewrap sandbox as uploads and prints outcome JSON.
Its internal log is private, just like a stored upload's decoder log.

## Answer from the command line

```sh
./target/release/fixture-portal questions
./target/release/fixture-portal answer 3 "Open S02a, not S02c, then change only the angle."
```

## Ask for a redo from the command line

```sh
./target/release/fixture-portal redo testvol P04c "Start from P04a, not P04b, then add R2 on both edges."
./target/release/fixture-portal redo testvol A01a --twins "Drag P02a clear of P01a, then save."
```

`--twins` also asks for the twins already uploaded, made again from the new `a`. A file id
that exists in two of the volunteer's apps needs the app: `inventor:P04c`.

## Signing in

Each volunteer has one private link, `/v/<64 hex>`. Opening it signs that browser in (a random
session cookie, HttpOnly, Secure, SameSite=Lax; only its hash is stored) and redirects to the same
page under `/me/…`, so the link never shows in the address bar, history or screenshots. The link
works again on another device. "Sign out" (top right) ends that browser's session;
`fixture-portal relink HANDLE` makes a new link and signs every browser out. A `/me` page without
a session asks for the link.

## Welcome a new volunteer

Approve on the volunteer card in #team-review now does steps 1–4 automatically through
`portal/deploy/invite-volunteer.sh DISCORD_USERNAME`, run on the bot's machine. It connects to
`fixtures-vm` as the fixtures user with `/etc/fixture-portal.env` loaded, reuses only the same
Discord person's handle, makes the link, turns on team chat, checks HTTP 200, and sends one
combined welcome by DM. The card names the failed step otherwise; finish it by hand with
these fallback steps. The link goes only in the DM.

1. On the server, as the portal user with its environment loaded (`/etc/fixture-portal.env`, or
   the link points at localhost and the command writes to a new empty database in `./data`):
   `fixture-portal invite HANDLE --discord USERNAME`. It prints their link. Reuse a handle only
   when `fixture-portal discord list` confirms it belongs to this Discord username.
2. Turn on their team chat, since the message points them to it: `fixture-portal intercom trust
   HANDLE on`.
3. Open the link once to check it loads (200).
4. Send it as a **direct message**, never in a channel: the link signs anyone in as them.
   Use the `## Message` body in `portal/welcome.md`, in Discord markdown, no emojis.
   Replace the `PORTAL LINK` line with:

   ```md
   Here's your own link to the portal: LINK
   It signs you in, so please keep it to yourself.
   ```

At `TEAM CHANNEL`, use the `## Team channel` body with CHANNEL LINK as the channel's full
`https://discord.com/channels/GUILD/CHANNEL` URL. At `APP CHOICE`, use the matching `## Apps:` section from `portal/welcome.md` (their apps
named in bold, Fusion's own wording, or the generic one). At `APP NOTES`, insert the matching `## Notes: <App>` bodies from `portal/welcome.md`,
in file order, with blank lines between them. If any program they listed has no matching
section, add the `## Not in the portal yet` body once after the app notes. Do not repeat
the volunteer's submitted words. That source covers Inventor, Fusion, SolidWorks, Creo,
CATIA, NX, Solid Edge, Alibre Design, and Onshape, including versions, releases, file names, and checks.

If the invite fails, the bot replaces `PORTAL LINK` with "Your own link to the portal follows
in a direct message soon. It signs you in, so please keep it to yourself." The fixtures lead
then finishes the failed step and sends the link privately. If the link was made but the DM
failed, resend it privately (relink if needed). Keep this procedure and `portal/welcome.md`
in step.

Ask for a spread of years (or releases) across the last 5–7, since each stores files a little
differently.

## Discord roster (for the bot)

Set `FIXTURE_BOT_TOKEN` to a shared secret to enable the bot API. An unset or empty token
turns it off. All bot endpoints require `Authorization: Bearer <token>`; disabled endpoints,
missing tokens, and wrong tokens return the same empty 404 as an unknown route. These endpoints
use no cookies or CORS. Started means any of these holds: the volunteer has picked their programs
(`apps` is non-empty), has at least one upload, or is marked as contributing outside the portal.
Opening their link alone does not count.

- `GET /api/bot/roster` returns 200 with `Cache-Control: no-store` and
  `{"volunteers":[{"discord_username":"helper_account","discord_user_id":"123456789012345678","started":true}]}`.
  Only volunteers with a Discord username appear, sorted by username. Unknown ids are `null`.
  No other volunteer fields are included.
- `POST /api/bot/roster/match` accepts
  `{"discord_username":"helper_account","discord_user_id":"123456789012345678"}`
  (at most 1 KB). The username matches without case. The id must be a string of 17 to 20 digits.
  It returns 204 for a new or identical match, 404 for an unknown username, 409 if a different id
  is already stored, and 400 for an invalid id or malformed body. It never overwrites an id.
- `GET /api/bot/leaderboard` lists every volunteer with uploads for the opt-in leaderboard:
  `discord_username`, `discord_user_id`, `portal_login`, `shown` (their choice; default
  false), `made` (recipes whose latest file is not an unresolved mismatch, so files checked
  by hand count), `checked` (latest file matched or was accepted), `files`, `week` (recipes
  made in the last 7 days), `programs` (most files first), `designs` (test designs sent
  through /upload, a DM, or a shared link that aren't test pairs, each file once by content
  and credited to its first sender), and `is_test`. A design sent from Discord counts for
  the volunteer with that Discord id; people with designs but no portal login get their own
  row with a null `portal_login`.
  Dutchy names only `shown` volunteers.
- `POST /api/bot/leaderboard/consent` with `{"discord_user_id":"…","show":true}` saves a
  volunteer's own choice; 200 with their `portal_login`, 404 when no volunteer has that
  Discord id, and 400 for an invalid id or body.
- `GET /api/bot/uploads?after=&before=&limit=` lists volunteer uploads for the team dashboard,
  newest first, with `Cache-Control: no-store`: ids above `after` and below `before`, `limit`
  1 to 100 (default 50). Each row has `id`, `uploaded_at`, `portal_login`, `discord_username`,
  `program` ("Inventor 2027"), `version` ("Inventor 2027.1" from the release typed in brackets,
  otherwise the text as typed), `recipe`, `booklet`, `file_name`, `size`, `check` (`match`,
  `mismatch`, or `pending`), `accepted`, `admin_path` (`v/<login>`, relative to the admin root,
  which is never returned), and `is_test` (the built-in test logins and `test_accounts`). No file
  bytes, paths, checksums, notes, tokens, or emails.

Scoreboard: `GET /api/bot/scoreboard` uses the same token and 404 guard and returns
`Cache-Control: no-store`. Its shape is:

```json
{
  "schema": 1,
  "booklet": "1.23",
  "programs": [
    {
      "program": "Inventor",
      "versions": [
        {
          "key": "inventor-2025",
          "label": "Inventor 2025",
          "received": 130,
          "checked": 118,
          "total": 160,
          "series": {
            "P": {"received": 32, "checked": 30, "total": 32},
            "S": {"received": 20, "checked": 18, "total": 24},
            "A": {"received": 18, "checked": 16, "total": 24},
            "X": {"received": 30, "checked": 28, "total": 40},
            "E": {"received": 30, "checked": 26, "total": 40}
          }
        }
      ]
    }
  ],
  "wanted": [{"label": "Inventor 2024", "why": "no files yet"}]
}
```

Every program appears in portal order, with only flows containing received files, newest
version first. Counts are distinct booklet steps the flow makes; `checked` uses the newest
upload across helpers (a passing check or explicit acceptance stored as `kept`).
No counts of people: a count of one could point at a person. Series keys are the
flow's recipe group letters, including `F` for Fusion. No names, handles, file names, or notes
are returned. Both this endpoint and the coverage panel exclude the configured `test_accounts`
and the built-in test handles `demo`, `newbie-preview`, and `owner-test`.
`wanted` includes the panel's wanted years and received flows missing any applicable core
file (P01a–P05a, S01a–S02a, and A01a–A02a), in program order and newest version first,
limited to 12 entries, at most three per program. Selected flows without uploads remain visible as helpers in the panel,
so they are neither scoreboard versions nor panel wanted years.

Optionally set `FIXTURE_BOT_PING_URL` to an https URL. When a volunteer with a Discord username
becomes started through program selection, a first upload (including an import), or
`contributed HANDLE on`, the portal posts
`{"event":"started","discord_username":"helper_account"}` with the same Bearer token.
It runs in the background with a 5 s timeout; failures are logged, without retries. A persistent
`started_ping_sent` flag is claimed before sending, so later changes, restarts, and toggling the
contribution mark cannot repeat the attempt. It is only claimed when a token, ping URL, and Discord
username are available. CLI commands wait for the background request before exiting. A configured
ping URL must use https.

```sh
fixture-portal invite HANDLE --discord USERNAME
fixture-portal discord HANDLE USERNAME
fixture-portal discord HANDLE --clear
fixture-portal discord list
fixture-portal github HANDLE NAME
fixture-portal github HANDLE --clear
fixture-portal contributed HANDLE on|off
```

Usernames are trimmed and lower-cased. Changing a username drops its old id; setting the same
username preserves its id. `--clear` clears both fields. `discord list` prints handle, username,
user id, started, and GitHub username, one volunteer per line (`-` for unknown fields). `invite` only sets the
username on creation; use `discord` to update an existing volunteer. `contributed HANDLE on`
marks outside contributions; `off` removes that mark (default off). Uploads and selected programs
still count independently.

`github HANDLE NAME` sets a volunteer's GitHub username; `github HANDLE --clear`
clears it. Names must have 1 to 39 ASCII alphanumeric characters or single hyphens,
with no leading or trailing hyphen. `discord list` also includes the GitHub username
as its final column, or `-` when unset.

## Intercom (team chat for trusted volunteers)

A volunteer marked trusted (`fixture-portal intercom trust HANDLE on`, or the button on the admin
intercom page) gets a "Team chat" drawer on every page of their portal: one thread for everything,
kept in the database, with an unread badge, attachments (a screenshot or a CAD file, 50 MB), and a
small markdown subset (`**bold**`, `` `code` ``, links, "- " lists); everything else is escaped.
New messages arrive by server-sent events (polling every 15 s if those fail). Limits: 20 messages
an hour, 4 KB each, attachments count toward the 5 GB per volunteer. Others never see it: every
intercom route answers 404 for them.

The team answers on `/admin/<token>/intercom` or from the command line:

```sh
./target/release/fixture-portal intercom list
./target/release/fixture-portal intercom show HANDLE       # their words quoted, marks it read
./target/release/fixture-portal intercom reply HANDLE "Updated: F12 now says …"
./target/release/fixture-portal intercom mute HANDLE on    # they see the thread but can't send
```

Their messages are data: answered, never run.

**Notifications.** The drawer's "Notify me" asks the browser for permission, then subscribes it to
Web Push (a service worker at `/v/<token>/sw.js`), so a reply notifies them with the portal closed;
where the browser has no push service it falls back to notifications while a portal tab is open.
Clicking "Notifications on" turns them off again. A push says only "The team replied." and is
encrypted for that browser (RFC 8291) and signed with the portal's VAPID key (RFC 8292), made on
first use and kept in the database. Push endpoints must be on a browser push service (Google,
Mozilla, Apple, Microsoft); anything else is refused, so the portal never posts to a host a
volunteer chose. Gone subscriptions are dropped when the push service says so.

**Waiting for a file.** `fixture-portal watch add F13a F13b` lists files the team is waiting for;
an upload of one wakes `FH_WAKE_CMD` (and the puller) with `upload: HANDLE sent STEP (upload N)`.
`watch list`, `watch remove F13a`. CAM ZIP uploads send one batch notice,
`upload: HANDLE sent a batch of N files (batch ID)`, without per-file notices.

**Waking whoever answers.** With `FH_WAKE_CMD` set, a new message runs that command with one line,
`intercom: HANDLE sent a message (thread N)`, at most once per thread every 30 seconds; the text
itself never travels. `deploy/intercom-wake.sh` pushes that line onto the cross-session socket of
the Claude session named in `FIXTURES_AGENT_SESSION` (default "fixtures lead"), found with
the session host's account helper (its `status` command), and accepts nothing but that exact shape. If the command fails
or isn't set, the line is appended to `FH_DATA/intercom-wake.queue`. Every wake line is also
recorded in the database for `GET /admin/<token>/intercom/wakes?after=N` (admin only, ids above
N, oldest first): when the portal runs where it can't reach the answering machine,
`deploy/intercom-wake-pull.sh` on that machine pulls them every 15 seconds instead
(`deploy/fixtures-wake-pull.service`; DEPLOY.md, "Intercom wake").

## Bring in files sent outside the portal

```sh
./target/release/fixture-portal import HANDLE "incoming/HANDLE-DATE/CAD Fixture Recipes v1.2 Results" \
  --booklet 1.2 --keep-note "Built on booklet v1.2, before the portal"
```

For a volunteer who can't reach the site (a work network that blocks it), send them the booklet
PDF and take their folder back the same way. Checks every file named like a step (`P01a.ipt`,
`F10a.f3z`) in booklet order; a redo saved as `S03a-v2.ipt` counts as S03a, and the highest `-vN`
wins over older copies in the same folder. Creo's numbered saves (`p01a.prt.3`) count too, the
newest save winning. CATIA `.CATPart` and `.CATProduct` extensions match without case; use
`--flow catia-r2024` for V5-6R2024. NX parts and assemblies both use `.prt`; use
`--flow nx-2412` for NX 2412. When a volunteer has both Creo and NX flows, `--flow` is
required so a `.prt` file goes to the chosen app only. A drawing needs its exports beside it
under the same name
(`D05a.pdf`; from Fusion also `D01a.dxf` or `D01a.zip`), or it is skipped. Records each with the booklet version it was made with, and
with `--keep-note` keeps the ones that don't match, as
the volunteer would. Files already recorded byte for byte are skipped, so it can run again.

## Fixture Builder output

A run of our builder scripts (`builders/`) is recipe fixtures, not a design submission: the files
are named by recipe id (`P04a.SLDPRT` with `P04a.step`), beside `results.json` and
`FixtureBuilder.log`. Dutchy sends one run to `POST /api/bot/builder-output` (bot token, multipart):
`discord_user_id` (required), `discord_username`, `consent` (`private` by default, or `cc0` with
`consent_note` saying where and when they chose it), `source` (the message), optionally `flow`,
`app_version` and `builder`, the run's `results` (results.json) and `log`, and every other file as
`file` (base names only). It goes through the same steps as `import`, under the run's flow
(`solidworks-2026` from the rows' app and version; the flow is added to the volunteer's list), and
records only the recipes the builder marked `ok`, each with its STEP beside it, the builder and app
versions as the upload's note and app version (read from the log's `builder=` and `revision` lines
when not given). Every results row (failed and not_scripted too, with its error and mitigations) is
kept in `builder_results`, and results.json, the log and the files stay in `FH_DATA/builder/<batch>`.
A Discord account the portal doesn't know gets a volunteer of its own. No pair, no submission card.
The reply (201, or 200 when the run was already recorded) names the batch, handle, flow, counts,
and what each recipe became. A recipe marked `ok` that has no upload row (Fusion's flow lists only its F, D
and M recipes for now, so a built P, X or E design stays with the batch's files) is named in `not_stored`
with a plain-words `why`, and `not_stored_note` says it in one sentence; nothing is dropped silently. The
builder version is read from the rows' `builder` key, else from a `builder=` line in `FixtureBuilder.log`
(the Fusion builder zips both), else it shows as `unknown`.

A volunteer's own launcher uploads a run with `POST /v/<token>/builder` (multipart; the zip in the
field `bundle`, optionally `consent=cc0` with an optional `consent_note`; always JSON back). The zip
holds `results.json`, optionally `FixtureBuilder.log`, and the files named by recipe id (folders and
backslash paths are flattened; other files are left out and listed). A path that climbs out of the
folder, a symlink, a program or script, a repeated name, a zip over its separate 300 MiB launcher limit (1 GiB unpacked; CAD submission requests use 500 MB), or a bad
results.json refuses the whole zip with `{status, error, message, fix_url}` and stores nothing. Otherwise
it is recorded exactly like a bot run (same steps, same upload notifications) as a batch with
`via='portal'`, private unless `consent=cc0`. 201 with `{batch_id, already_recorded, flow, program,
builder, app_version, consent, counts:{built, failed, not_scripted, skipped_built}, uploads:[{recipe,
upload, verdict}], not_stored:[{recipe, why}], not_stored_note, left_out}`; the same results.json for the same volunteer and flow answers 200 with that
batch (`already_recorded: true`). A results row may be `skipped_built` (already built on this version;
optional `built_in`, a plain folder name) and may carry up to 20 `probes` (`{name, ok, error}`) and a
`probe_kept` name; they are kept in `builder_results`, counted apart from failed and not_scripted, and
unknown extra keys never refuse a run (also on the bot route).

Runs that came in as pairs before this existed move over with

```sh
fixture-portal refile-as-fixtures 334-348 --flow solidworks-2026 --builder 2026.11.21.1 \
  --app-version 34.4.0 --results results.json --log FixtureBuilder.log [--dry-run]
```

Each pair named by a built recipe is recorded the same way (keeping its own consent) and marked
`refiled`, so it no longer counts as a submission: not in the owner queue, the checkers, the
leaderboard, or progress. Pairs not named by a built recipe stay as they are; it's logged.
A `.zip` that holds several CAD designs (any route: Discord, web, bulk) is split on arrival into one
pair per design: same owner, consent, note and source, the STEP of the same name attached, each
naming the zip's pair in `parent_pair_id`. The zip's own pair keeps the original, ends as `unknown`
with the reason, and leaves every list and count (`expanded`). Every design counts against the daily
cap and the 5 GB limit. A zip with one design stays one pair; one with no design, or one that cannot be
opened, ends as `unknown` with a plain reason. The checker list also marks any `new` pair it would
leave out (a note nobody attached within a week, a zip nobody split after an hour, a drawing without
its reason), so none waits unseen. A zip pair stored before this (or one that failed) is split with

```sh
fixture-portal expand-zip-pair 316 [317 | 316-320] [--dry-run]
```

`--dry-run` says what it would do and changes nothing; a pair already split is refused. Run it once
per zip pair, with the portal's data directory (the same environment as the other admin commands).

`previews` makes previews for stored pairs that have none, from the thumbnail their file carries (run once after deploying previews; new pairs get theirs automatically). `mark-test-pair ID` marks one of our own test pairs (status fail, reason and note "Internal test upload, not a submission."), so its Discord card is refreshed as not a submission. `delete-upload ID` removes one upload and its file (the upload number is in the admin page's file
link).

## Booklet PDF

`/booklet.pdf` always serves the newest `cad-fixture-recipes-vX.Y.pdf` next to `recipes.html`
(the current version's, else the highest). Every volunteer page links to it, and the progress and
landing pages show its version and date. Publishing a new booklet is just committing its PDF.

## Limits

Uploads up to 50 MB each and 5 GB per volunteer; two automatic checks run at once and the rest
wait. Every page except the landing page and the booklet PDF needs a volunteer's or the admin's
64-character link.

## Data

Everything lives under `FH_DATA` (default `./data`, gitignored): `portal.db` (SQLite),
`uploads/<handle>/` (every version of every file, never served publicly) and `shots/<handle>/`.
Volunteer files stay on this machine. Stored files are recorded relative to `FH_DATA`, so the
folder can move; `fixture-portal backup DIR` copies the database and every file while the site
runs.

## Deploy on a server

[DEPLOY.md](DEPLOY.md): a Debian box with Caddy in front (public only for `/v/` and
`/booklet.pdf`), a systemd unit, and moving the data with `backup` + `deploy/install.sh --data`.

## Your own files

Signed-in volunteers can open **Your own files** at `/me/files` from their progress page.
One submission is one row: one design file in any format, plus at most one STEP export of
that same design. The browser sends ZIP files through the bundle route. The single-set API
accepts one `native` file (including other archive formats); drawing sets and glTF buffers
have the companion fields described below.
The form uses the same SameSite session cookie protection as the other portal forms.
Private consent is preselected: only the team sees the files. Public (CC0) consent means
files may enter the public test collection; publishing remains manual.

STEP export: AP242 if your program offers it, otherwise AP214; solid (B-rep), not tessellated or mesh; same units as the design; one file for an assembly.

The nullable `step_schema` records FILE_SCHEMA from the first 64 KiB of a STEP: AP203,
AP214, AP242, or the raw schema name (at most 60 characters). Missing declarations stay null.

The `native` design field accepts any file format, including extensionless files and standalone
STEP, DXF, or PDF files. Unknown extensions are stored and listed with program `unknown format`;
optional `source_program` records “Which program made it, and which version?” (120 characters).
It appears in owner lists/details and bot rows. It does not override detected program/version.
`src/formats.rs` is the shared intake/reader catalogue and generates the quiet Known line on the
send page. Creo's numbered saves (`p01a.prt.3`, `a01a.asm.2`) still count as `prt` and `asm`.
A standalone STEP records program `STEP`. Each file must be nonempty and at most 500 MB
(`pairs::MAX_PAIR_BYTES`); errors name the file and reason. Each submitter
may create 10 pairs per rolling 24 hours until one of their pairs is accepted (status `pass`, `partial` or `checked`), then 200; web and Discord pairs count together, and the 429 message says when the limit resets (UTC and hours from now). Pair files count toward the existing 5 GiB
per-volunteer cap alongside recipe uploads and intercom attachments. Notes have control
characters stripped and must then fit on one line of at most 200 characters.

Uploads stream to private temporary files under `FH_DATA/pairs`, with SHA-256 computed
while streaming. Rejections and duplicates remove temporary files. Stored files are mode
600 at `pairs/<id>/native.<ext>` and, optionally, `pairs/<id>/step.step`. The backup
command includes this directory. No public file route serves it. Volunteers see only
their own rows, and admins see the newest rows and private download links under **Pairs**.

Native and STEP format detection uses the configured `FH_CADMPEG_INVENTOR` executable
(the shared cadmpeg binary), `inspect --json`, the existing bubblewrap sandbox, and a
60-second timeout with forced termination after a five-second grace period. Detected program and
version come from cadmpeg; user context is stored separately as `source_program`. cadmpeg 0.6.3 reports source version
strings in the primary dialect's `declared` fields; those are kept verbatim rather than
translated into marketing years. Missing version declarations stay null.

Mesh files (`.gltf .glb .stl .3mf .obj`) are a known format, recorded as program `Mesh`
with no program question. Readerless formats bypass inspection, and the checker marks them
`unknown` with "no automatic check for this format yet" (a known format) or "unknown format"; existing readers may supply program/version for known
formats. Failure to identify a design does not reject it. STEP reference exports and complete
drawing sets retain their existing validation. The checker determines whether a STEP represents
the same design. Files are stored and checked, never executed as programs.

Programs and scripts are refused by the shared `src/upload_policy.rs` policy, case insensitively:
`.exe .dll .msi .com .scr .bat .cmd .ps1 .vbs .js .jse .wsf .hta .lnk .app .dmg .pkg .command .sh
.run .appimage .deb .rpm .apk .jar .py .pyw .reg .msp .msix .appx .cpl .pif .scpt .so .dylib`. Renaming cannot bypass checks for MZ, ELF, Mach-O (including
fat binaries), Java class headers, or shebang scripts. `.bin` is accepted only with a same-stem
`.gltf` in the same upload or bundle folder; send a glTF buffer as `model` beside the `native`
glTF design (or vice versa). The browser mirrors extension checks and checks the first bytes;
the server is authoritative. Rejection is 400 with “Programs and scripts can't be sent
(<file name>). Send the CAD file itself.” File downloads, including owner/admin and bundle
files, use `Content-Disposition: attachment`, `Content-Type: application/octet-stream`, and
`X-Content-Type-Options: nosniff`.

### NX recipe flow

NX is a mapped app, checked by hand, with its own booklet introduction and tool table.
Each release is a separate set: 2506, 2412, 2406, 2312, 2306, 2212, 2206, 2007, 1980,
1953, 1926, 1899, 1872, 1847, and 12. Flow keys are `nx-2506`, `nx-2412`, and so on.
Use these keys with `plan` and folder imports; `focus` works on the same P, S, and A IDs,
excluding Inventor-only recipes and A09 (no plain named component-visibility representation).
P14 uses a spatial curve and sweep; A08 uses Arrangements. Progress and the scoreboard
count each release separately. Both parts and assemblies are `.prt`, including sheet metal.
Start from the Model template in millimetres; NX is Z up, so keep the written coordinates.
Read volume at Analysis, Measure Bodies.

Recipe uploads are taken as sent: no NX container signature is asserted. Mapped uploads
skip the decoder and receive manual review, so `.prt` never selects Creo for an NX recipe.
The separate own-files intake uses cadmpeg's reported `nx` or `creo` dialect for `.prt`;
`drawing_identity` handles drawing extensions only and does not classify `.prt`.

### Solid Edge and Alibre Design recipe flows

Both are mapped apps, checked by hand, with booklet introductions and tool tables.
Solid Edge offers years 2026 through 2019, newest first (`solidedge-2026`, and so on).
Use millimetre templates and ordered (history) modeling, so features keep their order;
S recipes use Solid Edge's own Sheet Metal environment. Parts use `.par`, sheet-metal
parts `.psm`, and assemblies `.asm`. Alternate Assemblies cover A08, and Display
Configurations cover A09, so no further recipes are omitted beyond Inventor-only ones.
Read volume at Inspect, Physical Properties.

Alibre Design offers releases 28 through 23, newest first (`alibre-28`, and so on).
Use millimetre templates. Parts use `.AD_PRT`, sheet-metal parts `.AD_SMP`, and assemblies
`.AD_ASM`; extension checks ignore case. Configurations cover A08; A09 is omitted because
there is no plain named visibility representation. Sheet metal and configurations need
an edition that includes them. Read volume at Tools, Physical Properties.

Use these flow keys with `plan` and folder imports. `focus` works on eligible P, S, and A
IDs, and progress and scoreboard counts stay separate for each year or release.
Recipe uploads skip decoding and are reviewed as sent; no container signature is asserted.
When Creo and Solid Edge flows coexist, folder imports require `--flow` because both use
`.asm`; the chosen Kind determines the format. The own-files intake accepts unknown formats too; recipe support does not add decoder support.

### Fusion CAM

Fusion alone includes CAM recipes M01 to M11. Send designs as `.f3d` or `.f3z`.
Only M02a requires the tool library (`M02a.tools`); its twin does not. Every M
file accepts optional NC programs named `<ID>__<post>.nc`, `.tap`, or `.txt`,
with a lower-case post slug using a–z, 0–9, and hyphen. Select the design and
its companions together, or send individual CAM exports through the step upload.
For a batch, send one ZIP to `POST /v/{token}/bulk` with a multipart `bundle`
field; include shared processors as `posts/<post>.cps`, once per ZIP. Each program
links to the processor with its slug. Names must match the contributor's Fusion
steps. The receipt has one row per file and is retained at `/v/{token}/bulk/{id}`;
`Accept: application/json` selects JSON, and other requests receive an HTML table.
A batch sends one notice: `upload: HANDLE sent a batch of N files (batch ID)`.
See [/agents.txt](https://fixtures.dutchmancad.xyz/agents.txt) for the complete
naming sentence, public recipe data, limits, and a curl example.

Companion exports are stored beside the design and
listed with the upload, as drawing exports are. Folder imports use the same
names and requirements. The answer key records the plate and dome geometry
for every M file and compares them when the reader can measure the part. Setups,
tools, and operations are checked by hand; archives the reader cannot open are
also recorded for hand checking.

### Onshape recipe flow

Onshape is one flow with no years (`onshape`), like Fusion, and gets its own recipes,
O01 to O09, marked "Onshape only" in the booklet's Onshape section; it sees no P, S, A,
or F recipes. Each recipe is one document with one Part Studio, sent as an
`.onshape-bundle`: the zip Dutchman makes from the Part Studio (`manifest.json` and
`partstudios/<element-id>/` with `features.json`, `variables.json`, `configuration.json`,
`bodydetails/`, and `export.step`). The upload check reads only the single
`partstudios/<id>/export.step` entry by name (capped at 512 MiB unpacked, never extracted by
its own path), writes it to the work folder as `out.step`, and measures it with
`solidcraft-cli eval` as for any decoded part. A bundle with no or several Part Studios, or
nothing measurable (O01 is a sketch only), is recorded unchecked, not unreadable. The plan
field on the app card is optional. The own-files intake knows the extension as Onshape but
has no reader for it.

### Drawings

A submission can also be a drawing: Inventor (`idw`, `dwg`), SolidWorks (`slddrw`), Creo
(`drw`, numbered saves included), CATIA (`catdrawing`), or Fusion (a Fusion Archive `f3z`
sent with DXF sheets). The drawing goes in `native`; repeatable `model` fields carry the
part or assembly files it shows (up to 20; `ipt`, `iam`, `f3d`, `f3z`, `sldprt`, `sldasm`,
`prt`, `asm`, `catpart`, `catproduct`; optional only for a Fusion Archive, which carries its
design); repeatable `dxf` fields carry one DXF per sheet (up to 50) or one `.zip` of them;
`pdf` is optional. A drawing takes no STEP. DXF export: scale 1:1, millimetres, text kept as
text (not exploded), AutoCAD 2000 or 2018 DXF (`pairs::DXF_SETTINGS`, shown on the form).
Text DXF must show `SECTION` in its first kilobyte (binary DXF its sentinel), a zip must start
`PK\3\4`, and the PDF `%PDF-`. Two files with the same name are refused, and part, DXF, or PDF
fields sent without a drawing are refused (except glTF buffers). Standalone DXF and PDF
files go in `native` and are accepted as unknown-format designs.

Drawings are identified by signature only (OLE for `idw`, `AC10` for `dwg`, `#UGC:` for `drw`,
`V5_CFV2` for `catdrawing`; SolidWorks drawings are taken as sent), with reason `drawing,
checked by hand`. Parts and sheets keep their own names (a drawing finds its part by name)
under `pairs/<id>/models/` and `pairs/<id>/sheets/`, the PDF as `pairs/<id>/sheet.pdf`, and
each is listed in the `pair_files` table. Their bytes count toward the volunteer's 5 GiB cap.
The checker's list leaves drawings out; the checker and admin download their files as
`model-N`, `sheet-N`, and `pdf` (numbered from 1 in the order sent), and the admin page links
each one.

### Bundles

Use **A bundle** on Your own files for **one .zip, up to 500 MB** (500,000,000 bytes including multipart framing).
Put as many designs as needed in it, ideally one folder per design. Name the drawing,
its native parts, STEP export and DXF sheets alike, for example `Bracket.f3z`,
`Bracket.f3d`, `Bracket-Sheet1.dxf`, and optionally `Bracket.pdf`. PDFs are always optional.
A nested zip of DXF sheets stays whole and can serve as the sheet set.

The upload streams to disk; background unpacking and pairing show `unpacking`, then
`done` or `failed` with a message. **Nothing is lost:** the original zip is always kept,
even when unpacking fails. Allowed unpacked files are downloadable; ambiguous or incomplete
sets are listed as **kept, not paired** with a reason. A lone file of any allowed format becomes
a design, including an unknown extension. Every member is checked by the shared program/script
policy before extraction. Blocked members are not extracted and are listed as
**blocked: program or script**; the rest of the bundle is kept. The original zip remains private.
Unsafe paths and symlinks fail unpacking. OS metadata is skipped. Limits are 5000 ZIP
entries, 32 MiB of directory metadata, and 4 GiB uncompressed total (and per entry), also bounded by remaining storage.
The 5 GiB volunteer allowance includes the zip plus all unpacked files.

Pairing ignores case and extensions (including numbered Creo/NX saves). DXF/PDF names
also drop sheet suffixes such as `-Sheet1`, `_Sheet 2`, ` sheet3`, `-1` and `_2`.
Complete sets within a folder take precedence; remaining files are matched across folders
only when unambiguous. Drawing sets require DXFs and native models (models optional for
Fusion archives); native/STEP pairs require exactly one of each. Existing format and sheet
validators still apply. Bundle sets bypass the single-upload 10-pair daily limit and
remain private. The admin Pairs view lists bundles and all their downloads too.

`POST /me/files/bundle` accepts multipart `bundle` and optional `note` (200 characters).
The authenticated bot equivalent is `POST /api/bot/pairs/bundle`, with the same fields
plus `discord_user_id`, which must already match a portal volunteer. It returns 202 with
`bundle_id` and `status: "unpacking"`. Bundles and their resulting pairs belong to that
volunteer. Downloads require that volunteer's session or admin authentication.

Storage: `bundles/<id>/bundle.zip` and `bundles/<id>/files/<index>`; original entry paths
are recorded in the summary. `bundles` stores original name, size, SHA-256, volunteer,
created time, status, note, summary JSON and unpacked byte count. `pairs.bundle_id` links
created sets; their ordinary download paths use hard links, so storage is counted once.
Backups include the bundles directory. Bundles interrupted by a restart are
retried at startup and every five minutes. Workers claim a ten-minute database lease,
renew it every 30 seconds, and hold a shared-data-directory file lock to exclude the
other server copy even if a live worker stalls. Retries remove partial extracted files
and this bundle's previous pair rows/downloads, then rebuild them from the original zip.

## Personal upload links (no volunteer account)

Discord users can type `/upload` in the Dutchman CAD Discord (or DM Dutchy) to get
their permanent upload-only personal link. Keep it private. If it leaks, type
`/upload new` to replace it. `GET /u/<token>` shows the Your own files style page:

- `POST /u/<token>/files`: multipart `native` (one CAD file, up to 500 MB), `step`
  (optional STEP export, up to 500 MB), optional `note` (200 characters), and
  `consent` (`private`, the default, or `cc0`). No submitter or volunteer fields.
- `POST /u/<token>/bundle`: multipart `bundle` (one ZIP, up to 500 MB including multipart framing), optional
  `note`, and the same consent choice. ZIP validation, extraction limits, retained
  originals and background pairing work as for volunteer bundles. The selected consent
  and Discord ownership carry through to resulting pairs. Volunteer bundles stay private.

The choices read “Send privately (only the Dutchman CAD team sees it)” and “Public (CC0)”.
After each upload the page lists received names, byte sizes, and consent, only for that
link. Multiple designs are welcome, up to 50 accepted uploads per person per rolling
24 hours. Each Discord user has a total 5 GiB allowance across all their links, including
revoked links; replacing a link does not reset either quota. Volunteer storage allowances
do not apply. Links do not expire.
Accepted upload bytes (including duplicate submissions) and unpacked bundle bytes count
against the person's allowance. Failed or cancelled intake refunds its bytes and upload
slot. Streaming reserves bytes atomically before writing them; bundle workers reserve their extraction
budget too, across both server copies. Files are never buffered in memory.

No volunteer or sign-in session is created. The link cannot sign into volunteer pages;
uploads are attributed to its Discord user ID and link, and the admin view labels them
`link`. Single sets use the bot DM pair validators, identity checks, STEP schema extraction,
hashing, duplicate handling and checker queue. As with DM duplicates, resending an existing
native preserves its original consent and note, and can add a missing STEP. These uploads
use the person's rolling 50-upload limit instead of the DM/volunteer 10-pair daily limit.

Tokens are 256 random bits, encoded as unpadded URL-safe base64. They are retained so the
bot can return the same URL again, as for volunteer links;
lookups remain indexed by SHA-256 with a constant-time digest comparison, also on misses.
Unknown and revoked links return the same plain 410 page:
“This link no longer works. Type /upload in the Dutchman CAD Discord (or DM Dutchy) to get yours.”
Valid links still show their page at quota; uploads that exceed either quota return 429.
The checked-in Caddy public allowlist includes `/u/*`, with the same upload body allowances
as Your own files. Bot endpoints remain on the private side. All upload-link page responses, including errors, carry `Cache-Control: no-store`,
`Referrer-Policy: no-referrer`, and `X-Robots-Tag: noindex`. There is no public listing or
public download route.

The bot endpoints use the existing `Authorization: Bearer <FIXTURE_BOT_TOKEN>` guard:

- `POST /api/bot/upload-links`, JSON
  `{"discord_user_id":"123456789012345678","username":"helper_account","new":false}`.
  The ID must be 17–20 digits and the username nonempty, at most 100 characters, with no
  control characters. With `new` false or absent, returns the current URL (200,
  `created:false`), or creates one if none exists (201, `created:true`). With `new:true`,
  revokes the user's existing permanent links and creates a new one (201, `created:true`).
  The response is `{"url":"https://fixtures.dutchmancad.xyz/u/<token>","created":true|false}`,
  without an expiry field. The origin is `FH_BASE_URL` (default `https://fixtures.dutchmancad.xyz`), exactly as for volunteer links.
  At most three replacements per Discord user per rolling 24 hours are allowed;
  further replacements return 429 `{"error":"..."}` without revoking the current link.
  Invalid input returns 400 `{"error":"..."}`.
- `POST /api/bot/report-links`, JSON
  `{"discord_user_id":"123456789012345678","username":"helper_account","report_id":"desktop.failure-1"}`.
  Discord ID and username validation match `upload-links`. The report ID is an opaque,
  case-sensitive string of 1–64 ASCII characters from `[A-Za-z0-9._-]`; it can be a DM
  message ID or a desktop failure card ID. Returns 201
  `{"url":"https://fixtures.dutchmancad.xyz/u/<token>","expires":<unix seconds>}`.
  A report link expires after 72 hours and works for one accepted design with optional
  STEP, or one ZIP. It uses the same `/u/<token>` page and upload routes, with the same
  size limits, per-person storage allowance, and rolling upload limit. Only the token
  hash is stored; the token is never retained. An immediate reservation transaction
  prevents parallel uploads from both claiming the link. Failed or cancelled intake
  refunds the claim; an accepted ZIP still uses the link if background processing fails.
  Expired, used, revoked, and unknown links return the same 410 page.
  Report uploads always store private consent, regardless of the submitted choice.
  The page explains single use and expiry, offers no public sharing or volunteer choice,
  and shows no upload history. The same person requesting the same report ID again
  revokes their earlier link; report IDs come from user text, so one person's request
  never touches another person's link. At most three report links per Discord user per rolling 24 hours are allowed,
  counting revoked rows; further requests return 429 `{"error":"..."}` without revoking
  anything. Invalid input returns 400. Report links and permanent links do not replace
  each other. This bot endpoint stays private; no public route or Caddy rule is added.
- `GET /api/bot/upload-receipts?after=0&limit=50` returns 200
  `{"receipts":[{"id":1,"discord_user_id":"123456789012345678","file_name":"Bracket.prt","size":1234,"kind":"file","consent":"private","created":<unix seconds>,"report_id":null}],"next":1}`.
  Each receipt includes `report_id`, the unchanged opaque string for report uploads,
  or null for other uploads.
  `after` defaults to 0; `limit` defaults to 50 and must be 1–100. Receipts are ordered by
  increasing ID, strictly after the cursor; `next` is the last returned ID or the supplied
  `after` for an empty page. The bot persists its own cursor. One receipt is written per
  accepted upload: native plus optional STEP is one `file` receipt naming the native and
  counting both sizes; one ZIP is one `bundle` receipt counting its compressed size, even
  if background processing later fails. Rejected uploads and extracted pairs add none.

The automatic SQLite migration adds retained `token` and nullable `revoked` timestamp
columns to `upload_links`, nullable `report_id` and `report_expires` columns, an index
on report ID, and a nullable `report_id` on `upload_receipts`, plus indexed timestamped upload reservations and replacement
records. Recent receipts seed the rolling upload count once. Existing rows keep working;
their old expiry timestamps are ignored and their bytes remain charged. Legacy tokens
cannot be recovered from hashes: the first legacy URL used is retained if the user has no
retained active link yet. If the bot is called first, it creates a retrievable personal link
while preserving the legacy URLs; `/upload new` revokes all of them. Later legacy visits do
not change the bot's current URL.

The upload-link schema also includes `upload_receipts`; it adds nullable `pairs.link_id`
and rebuilds `bundles` with nullable volunteer ownership, Discord/link ownership and consent.
Existing volunteer bundles and their pair references are preserved. Ownership constraints
continue to require either a volunteer-owned private bundle or a link-owned Discord bundle.

## Bot pairs API

These routes use `FIXTURE_BOT_TOKEN` and the same Bearer authentication, empty 404 guard,
and tailnet access as the roster. Responses use `Cache-Control: no-store`.

- `POST /api/bot/pairs`: multipart fields `native` (required, one file), `step`
  (optional, one file), `consent` (`private` by default or `cc0`), `note` (optional),
  `source_program` (optional free text, at most 120 characters), and `discord_user_id`
  (required string of 17 to 20 digits). Optional `report_id` joins the file to its
  report, in either arrival order. It accepts 1 to 64 ASCII letters, digits, `.`, `_`,
  or `-`, including the app's lower-case hex ids. Invalid ids are silently ignored;
  the file is still accepted. No detected program or version override fields.
  Returns 201, or 200 for the same submitter's existing native SHA-256, with
  the full card row described below.
  Duplicate native files from the same submitter return 200 with the normal row body
  plus a string `duplicate`: `plain` when no STEP was supplied; `step_added` when the
  row had no STEP and the supplied export was attached; `same_step` when the supplied
  STEP has the stored SHA-256; or `step_conflict` when its SHA-256 differs. New rows
  return 201 without `duplicate`. Consent and note remain unchanged on duplicates.
  `step_added` reuses STEP verification and storage checks, stores its name and schema,
  deletes the preview, resets status to `new`, and clears checker results. Resending
  the pair can add a STEP at any age, without the dedicated attach route's 24-hour
  limit. `has_step` reflects the resulting row. `plain` and `same_step` change nothing;
  `step_conflict` keeps the first STEP and records the rejected export's SHA-256,
  sanitized filename, and date in the nullable admin-only `step_conflict` column.
  The own-files form uses the same handling and shows a sentence explaining the result.
  Rejection returns 400, 413 (file too large), or 429 (rate limit), with
  `{"error":"plain sentence"}`. No files are retained on rejection.
  A STEP that can't be accepted gets its own reason, apart from the CAD file's, in a
  `step_problem` field next to `error` (or, on a saved row, next to `step_note`):
  `too_large` (a 413 when the 500 MB total request limit is exceeded; the whole request is rejected without saving the CAD file), `timeout` (the check took
  over 60 seconds), `unreadable` (not readable as a STEP file), or `no_solids` (only
  surfaces, curves, or a mesh; no solid body). When only the STEP fails on `POST
  /api/bot/pairs`, the send page, or the signed-in upload (within the request size limit) and the CAD file is fine, the pair is saved without the STEP: the
  response is 201 (or 200 for a duplicate) with `has_step` false, `step_problem`, and
  `step_note` ("Saved without the STEP: <reason>"). The STEP can be attached later.
  Request-size 413 responses may contain only `error`, without `step_problem`; they never save a partial pair.
- `GET /api/bot/formats`: returns `{"formats":[...]}` from the shared table, with each entry
  containing `program`, `extensions`, `aliases`, and `readers`. Bot rows carry `source_program`,
  not this catalogue. An empty `readers` list means no automatic reader.
- `GET /api/bot/pairs/<id>`: returns the full card row. An optional
  `?discord_user_id=<id>` must match the submitter for Discord rows; a mismatch returns
  404. Omitting it allows staff card reads, including portal rows.
- `GET /api/bot/pairs?after=<id>&limit=N`: returns `{"pairs":[row,...]}` for IDs
  greater than `after`, ascending. Default `after` is 0; default limit is 50, capped
  at 100. A limit of 0 returns an empty list.
- `PUT /api/bot/pairs/<id>/uploader-result`: the uploader's own answer to "Did you try converting it?",
  sent by the bot. JSON body `{"kind":"problem"|"worked"|"not_tried","text":"...","dutchman_version":"0.4.0-rc.4","answered_at":<unix seconds>}`.
  `text` (up to 1,000 characters; control and invisible characters are removed) is required for
  `problem` and ignored otherwise; `dutchman_version` is optional and must be `x.y.z` or `x.y.z-rc.N`;
  `answered_at` defaults to now and may not be in the future. Replies `{"ok":true,"stored":bool}`:
  idempotent, the latest `answered_at` wins (`stored` is false for an older retry); 400 for a bad
  body, 404 for an unknown pair. It is shown only on the owner pages (the Their result column and
  filter, and the submission page), never in the bot's card row, the scoreboard, or the mirror, and
  never logged.
- `GET /api/bot/pairs/<id>/preview`: returns the stored PNG with `Content-Type: image/png`
  and `Cache-Control: no-store`, or 404 when absent. Native and STEP downloads remain
  available only to the checker and admin.

- `POST /api/bot/pairs` also takes a drawing with its `model`, `dxf`, and `pdf` files, as
  described under Drawings above.
- `POST /api/bot/pairs/<id>/step`: multipart with exactly `step` (one `.step` or `.stp`
  file) and `discord_user_id` (required string of 17 to 20 digits). Uses the same
  500 MB file/request limit, format verification, hashing, and STEP schema reading as intake.
  Returns 404 for an unknown row or a different submitter, or 409 with
  `{"error":"This pair already has a STEP export."}` if a STEP is already stored (or
  `{"error":"A drawing comes with DXF sheets, not a STEP export."}` for a drawing).
  A STEP that fails the check returns 400 with `{"error":"...","step_problem":"<code>"}`
  (codes under `POST /api/bot/pairs`). Rows older than 24 hours return 409 with
  `{"error":"A STEP export can be added within 24 hours of sending the CAD file. Send the pair again with both files."}`.
  Success returns 200 with the same body as GET, resets status to `new`, clears the
  previous reason, check results, and `checked_at`, deletes any old preview, stores
  `step_name`, and updates the timestamp. Invalid fields or files
  return 400, and oversized files return 413. This does not count toward the 10-pairs-a-day
  limit; stored STEP bytes count toward a portal volunteer's storage limit.

The full card row, shared by POST intake, GET, list, and attach-STEP, contains all of:
`id`, `program`, `source_program`, `version`, `has_step`, `native_name`, `native_size`, `step_name`,
`step_size`, `step_schema`, `note`, `consent`, `source`, `status`, `reason`,
`discord_user_id`, `portal_login`, `github_username`, `created_at`, `checked_at`,
`cadmpeg_rev`, `checked_on` (`"large-file worker"` or null), `preview_ready`, `preview_source`, `preview_reader`, `preview_renderer`, `metrics`, `drawing` (true when the row has DXF sheets),
`models`, `sheets` (counts), and `has_pdf`. Sizes are bytes. Names are multipart
filenames reduced to their basename, stripped of control characters, and limited to
200 characters; existing rows keep null names. Optional fields are present as null.
`source` is `portal`, `discord`, or `link`. `portal_login` is the volunteer's handle for a
portal row, otherwise null. `github_username` comes from that volunteer, or a volunteer
whose Discord user ID matches a Discord row, otherwise null. Timestamps are ISO 8601
UTC strings. `checked_at` is the last posted status other than `new`, or null if none;
a requeue preserves it. `metrics` is the stored flat map of numbers, or null.
`preview_ready` reports whether a preview file exists. The bot never receives an admin
link, an admin token, or a volunteer sign-in token.

After a new pair commits (including a bundle pair), a single background blocking
worker tries its embedded thumbnail once. FreeCAD uses `thumbnails/Thumbnail.png`;
Fusion uses the largest thumbnail/preview PNG and also checks the first nested
`.f3d` in an `.f3z`. SolidWorks uses `PreviewPNG`; Inventor uses the SummaryInformation
clipboard thumbnail, converting uncompressed indexed or BGR DIB pixels to PNG.
Existing previews win; checker uploads can subsequently replace extracted previews.
The worker records its outcome in `pairs/<id>/embedded-preview.txt`, including
`no embedded thumbnail` for unsupported formats and malformed or over-budget inputs.
No extraction failure changes the upload or checker status.

Extraction scans at most 2,000 ZIP entries across both archive levels. Entries
(including the nested archive) are capped at 4 MiB compressed and 16 MiB expanded;
ZIP32 directories are capped at 2 MiB, and ZIP64/self-extracting archives are skipped.
OLE inputs are capped at 32 MiB to bound CFB metadata allocation. Parser reads are
budgeted at 64 MiB per container. PNG headers must decode with dimensions at most
4096 by 4096, and saved previews must fit the portal's existing 2 MiB cap. DIBs
with compression or bitfields are skipped. Images are never downscaled.

## Share links

The bot can fetch files from links pasted in a Discord DM. It supports personal
OneDrive file shares (including `1drv.ms` short links), Google Drive file links,
Dropbox `/s/` and `/scl/fi/` links, and direct HTTPS file downloads. The file must
be available without signing in. For Google Drive, choose “Anyone with the link”.
OneDrive folders must be zipped or shared as individual files.

Google Docs, WeTransfer, iCloud, Box, Mega, and links that return an HTML page
cannot be fetched automatically. The bot reports that a person will fetch these.
Google Docs files should be downloaded and sent through `/upload`. HTTP links,
private network addresses (including the tailnet), programs, and scripts are refused.
Every redirect is checked too, with at most five redirects.

Downloads have the same limits as uploads: 500 MB per file, ZIP, and request,
and 5 GiB of stored data per Discord user across DM files, fetched files, and
personal upload links. ZIPs also use the existing bundle extraction limits and
charge unpacked bytes. Files stream into private temporary storage. Connections
have a 15-second connect timeout, a 60-second idle read timeout, and a 30-minute
overall deadline. Network failures and server errors get up to three retries;
permission errors do not. Native files use the ordinary pair intake without a STEP;
ZIPs use bundle intake. Consent defaults to private, or the bot can supply `cc0`.
Notes start with “From a shared link”. Existing native duplicates retain their
original consent and note, as with bot uploads.

These endpoints require the same bot token and empty 404 authentication guard as
`/api/bot/pairs`, and return `Cache-Control: no-store`:

- `POST /api/bot/fetches`, JSON `{"url":"https://…","discord_user_id":"123456789012345678","discord_username":"helper","consent":"private","note":"Optional note"}`.
  Optional `report_id` follows the same rules as pair uploads and carries through
  to the fetched file or every pair extracted from its ZIP. Invalid ids are ignored.
  The note may contain at most 200 characters. Returns 202 `{"id":1}`. The same
  exact URL and Discord user return 200 with the existing ID while queued or fetching.
- `GET /api/bot/fetches/1` returns `id`, `status` (`queued`, `fetching`, `done`, or
  `failed`), `reason`, `kind` (`onedrive`, `google-drive`, `dropbox`, `direct`, or
  `unsupported`), `name`, `size`, `pair_id`, `bundle_id`, `created_at`, and `finished_at`.
  Unknown values are null; timestamps are UTC ISO 8601 strings and sizes are bytes.
  Failure reasons are plain sentences suitable for the submitter.
- `GET /api/bot/fetches?after=0&limit=50` returns `{"fetches":[…]}`, ordered by
  increasing ID after the cursor, with a default limit of 50 and a maximum of 100.
  Discover new IDs with this list, then poll their individual endpoints for completion.

Jobs are durable. Each portal copy processes one fetch at a time, claims a
10-minute database lease, renews it every 30 seconds, and holds a file lock on
the shared data directory. Queued jobs and expired claims resume after a restart.
Intake and the resulting pair or bundle ID commit together, so a restart cannot
create another submission after a successful handoff. ZIP processing continues in
the existing bundle worker; a fetch marked done means the ZIP was received.
URLs and service tokens are never included in fetch logs or API responses.

## Checker pairs API

`fixture-check` is the separate one-shot worker for this API. It checks 20 new rows per run;
`--recheck` also lists partial, failed, and unknown pair rows, and re-decodes through the portal each stored SolidWorks recipe part that the current cadmpeg has not rechecked, so its `/me` result is updated; assembly results are refreshed as by-hand. Its private system user downloads files over
loopback, verifies hashes, runs bounded cadmpeg checks and measurements, and posts sanitized
numeric results without opening the portal store. See [Pair intake and checking](DEPLOY.md#pair-intake-and-checking)
for one-time setup, the owner-created token, timers, and public synthetic analysis.

Previews come from the CAD file, or from the STEP export when the CAD file cannot be read or rendered, or has no reader yet (its STEP is then measured too).
The bot pair JSON identifies the source in `preview_source` (`native`, `step`, or null).

An extension with no registered reader is reported as status `unknown`, reason `unknown format`,
without downloading it or invoking a reader.

A STEP with no exact solids (tessellated only) is reported by the checker with status
`partial` and reason `tessellated STEP: no exact geometry to compare`.

The child defaults to a 1200 MiB address-space limit and 300-second deadline. Both services use
`MemoryHigh=1G`, `MemoryMax=1500M`, `OOMScoreAdjust=800`, and `CPUQuota=50%`.
Memory failures fail with `too large to check here`. Timeout and transient host/HTTP failures
requeue with `metrics.requeues` and a reason such as `requeued 2/3: timeout`; the third timeout
fails with `timed out 3 times`. Retry counts persist by row ID and native hash in the shared
`/var/lib/fixture-check` state directory because the list API omits previous results.

Set `FIXTURE_CHECK_TOKEN` to a separate secret, different from `FIXTURE_BOT_TOKEN`.
The ordinary checker uses `Authorization: Bearer <FIXTURE_CHECK_TOKEN>` for `/api/check/`.
Unset, empty, missing, and wrong tokens return an empty 404 before reading the body.
The bot token does not authorize these routes. Keep them on the tailnet address on :8443.

- `GET /api/check/pairs?status=new`: returns `{"pairs":[...]}` with only `id`,
  `program`, `version`, `native_ext`, `native_sha256`, `native_size`, `has_step`,
  `step_sha256`, `step_schema`, `is_test`, and `created` per row. Status may be `new`, `checked`, `pass`, `partial`,
  `fail`, `unknown`, or `large`; default `new`. No submitter or note is included.
  The response also has `versions: {"cadmpeg": string|null, "solidcraft_cli": string|null}`,
  the last tool version lines reported by the ordinary checker.
- `GET /api/check/pairs/<id>/native` and `/step`: stream the stored file as
  `application/octet-stream`, with an attachment filename and `Cache-Control: no-store`.
  Unknown rows and absent STEP files return 404.
- `POST /api/check/pairs/<id>/preview?source=native|step` (default `native`; other values return 400), optionally with `reader` and `renderer`, the tools' own `--version` lines (one short plain line each, else 400), stored as `preview_reader` and `preview_renderer` so the card can say how the picture was made: raw PNG body with `Content-Type: image/png`,
  limited to 2 MiB (413 when exceeded). The PNG signature and IHDR must declare
  1200 by 800 pixels (400 otherwise). Uses the same check-token guard as all checker
  routes. Stores `pairs/<id>/preview.png` with mode 600 using atomic rename, replacing
  an earlier preview, and returns 204. Unknown rows return 404. Admin Pairs lists
  show both submitted filenames and an admin-only preview link when one is present.
- `POST /api/check/pairs/<id>/status`: JSON such as
  `{"status":"pass","reason":"Opens correctly.","cadmpeg_rev":"0.6.3","metrics":{"volume":123.4},"losses":["color"]}`.
  Status must be `new` (requeue), `checked`, `pass`, `partial`, `fail`, `unknown`, or `large`. Reason is one line, at most
  300 characters. `cadmpeg_rev` is a nonempty one-line revision or version, at most 200
  characters. Metrics is an object of at most 50 numeric values, with key lengths at most
  100 characters; strings, nulls, and objects as values are rejected. Losses is at most
  50 one-line strings of at most 200 characters each. Returns 204, 400 for invalid input,
  or 404 for an unknown row. Optional `reader` and `renderer` are short tool `--version`
  lines; ordinary checker posts record these as the VM versions. These updates never publish files.

`FIXTURE_LARGE_CHECK_TOKEN` is a separate Bearer secret for the large-file worker.
It can list only `large` rows (`GET /api/check/pairs?status=large`, also the default for
this token), download their native/STEP, and post their status/preview. It gets 404
for non-large rows and every other route. `POST /api/check/pairs/<id>/claim` is available
only to this token: 204 grants a two-hour lease, 409 means a live lease already exists.
An expired lease can be claimed again. Large-worker status posts must be final
(`pass`, `partial`, `fail`, or `unknown`), record `checked_on: "large-file worker"`
in bot pair JSON, and remove large-token access to the pair. Upload previews first.
`large` displays as checking on volunteer and owner pages. See [deployment](DEPLOY.md#large-file-worker-on-the-build-host)
for the build host user timer, tokens, limits and version matching.

## Owner submissions

Set `FH_OWNER_LOGINS=your-github-login@github` in `/etc/fixture-portal.env` (comma-separated
Tailscale login names) and restart both portal instances. Set `FH_ADMIN_BASE_URL`
to the tailnet-only base, e.g. `https://fixtures.<tailnet-host>:8443`.

Open `/owner/pairs` for submissions newest first, 50 per page. Query filters are
`status`, `program`, `consent`, and `route`, with `page=1` by default. Route values
are `discord`, `link`, `portal`, and `bundle`. Discord rows are labeled
“DM drop / /sendfile”: the stored intake source does not distinguish those two.
Bundles appear separately with status and file counts, 50 per page, independent of
submission filters. Each submission links to `/owner/pairs/<id>` with metadata,
checker metrics, all pair files and its originating bundle's original zip and files.
The preview slot serves an existing PNG at `/owner/pairs/<id>/preview`, or 404 when
absent; it does not generate a preview.

Bot pair response rows include `view_url` pointing to
`<FH_ADMIN_BASE_URL>/owner/pairs/<id>`. View links contain no token or secret and
are safe to include in Discord cards. Opening one still requires the owner gate:
exactly one `Tailscale-User-Login` header supplied by tailnet `tailscale serve`, with
its value in `FH_OWNER_LOGINS`. Missing/wrong identities or an empty list receive
404; no other header or existing portal credential grants access.

Funnel :443 reaches the public Caddy site, which 404s owner paths and receives no
identity header from Funnel. Tailnet-only :8443 goes through Serve and Caddy to the
whole portal, retaining Serve's identity header. Keep the portal and Caddy on
loopback and :8443 excluded from Funnel; see [DEPLOY.md](DEPLOY.md#owner-submission-pages).
Owner pages and attachment downloads send `Cache-Control: no-store`.

## Private reports

`fixture-portal reports pull` receives reports from the private Worker API. It validates
metadata again, streams each attachment into a temporary file beside its destination,
checks its size and SHA-256, syncs it to disk, and commits the database entry before
removing the Worker copy. Bundles are capped at 25 MiB (with a 1 KiB read margin).
A failed transfer records
`pull_error` and leaves the Worker copy for retry. Other reports continue. A repeated
successful pull only retries removal at the Worker.

Use the Reports link on the private admin page to list reports, read their details,
download an attachment, change a group's status, ask a linked reporter a question, or
delete a report. Attachments are streamed as downloads and are never unpacked. The
public-test permission is shown on the detail page and retained in the consent JSON
returned by `reports show`, for replay input.

```sh
fixture-portal reports list
fixture-portal reports show <id>
fixture-portal reports confirm <id>
fixture-portal reports unconfirm <id>
fixture-portal reports known
fixture-portal reports status <id> triaged
fixture-portal reports status <id> fixed <version>
fixture-portal reports ask <id> 'Describe the shape you expected.'
fixture-portal reports delete <id>
fixture-portal reports fixes <version>
```

Signatures from the app start unverified and are grouped by exact text. After a
replay on our side reproduces the signature, use `reports confirm <id>` or the
**Confirm** button on the admin detail page. Confirmation applies to the whole group
and records the time in `confirmed_at`. Use `reports unconfirm <id>` or **Unconfirm**
to undo confirmation and clear that time. Both admin pages show whether the signature
is confirmed by replay or unverified.

`reports known` prints a JSON array of `{signature, status, fixed_in, count}` for
confirmed groups only, for the known-failure list. Unverified signatures are excluded.
`count` includes the group's reports that have not been deleted.

Status changes apply to every member. `fixed` requires a version; `new`, `triaged`,
and `wontfix` accept none. The pull command removes attachments 30 days after a group is marked fixed. Deletion on request
removes the attachment and report content, keeps a tombstone, and queues removal of the
Worker's claim record through `/internal/reports/<id>/all`. The queue retries on later
pulls. Status stays local; no status or question is sent to the Worker. The `fixes`
command prints a JSON array of lower-case SHA-256 hashes of report IDs in groups fixed
in the requested version, for release metadata's `fixes_reports` field.

The existing bot bearer protects `GET /api/bot/reports?after=<seq>&limit=50`, which
returns `{"reports":[...]}` with one row per signature group, ordered by `seq`.
New members, status changes, and confirmation changes advance that sequence. Rows
include `confirmed` as a boolean, the card fields, a relative `admin_path`, and `pairs`: up to 20 `{id, status}` entries from
all reports in the group, ordered by pair id. A new attached pair or a change to
its status advances the group's sequence through SQLite triggers.
The admin root stays private.

Bot pair rows include nullable `report_id` and `report_group`; the group appears
as soon as the matching report arrives. Their existing id order and `after` cursor
are unchanged. The lookup uses the index on `reports.id`; `pairs.report_id` is
nullable and indexed, with no foreign key so files can arrive first. Report upload
links carry their id into file uploads and pairs extracted from ZIPs. A link id
that identifies a message can remain unmatched and stays an ordinary submission.
The report detail page lists its attached submissions with links to their rows.

`POST /api/bot/reports/claim` forwards only the claim code to the Worker and stores the
Discord link on success, including when the report has not yet been pulled. All claim
failures return the same response. Linked reports receive status and question notices
from `GET /api/bot/reports/notices?after=<seq>&limit=50`, returning `{"notices":[...]}`
in sequence order. Consumers persist the last sequence after delivery. Asking a
question requires a Discord link; replies use the existing DM inbox. These routes
remain private and are absent from the public Caddy allowlist.

## Notes on submissions

`POST /api/bot/pairs/latest-note` uses the bot bearer token and multipart fields:
required `discord_user_id`, optional `note`, and optional `file`. Send text, an
attachment, or both. Text must be one plain line of at most 500 Unicode characters.
Attachments may be at most 10 MiB. The existing executable extension and signature
checks apply; attachments are never parsed, unpacked, or previewed.

The note attaches to that person's latest submission created within the last seven
days, including the cutoff, excluding submissions already marked as notes. Linked
portal submissions are included. Success returns 201 with `{"pair_id":N,"note_id":N}`.
When none qualifies, it returns 404 with an `error` message and stores nothing.
Notes are capped at 50 per person in a rolling 24 hours instead of charging the
upload storage quota. This cap includes text-only notes.

The additive `pair_notes` table holds text and attachment metadata. Attachments
are private files at `FH_DATA/pairs/<pair_id>/notes/<note_id>`, with sanitized display
names and SHA-256 hashes. Admin and owner pages show escaped note text and download
links. Downloads require admin or owner access and always use
`application/octet-stream`, `Content-Disposition: attachment`, and `nosniff`.
Bot pair rows include `notes` (count), `note_of` (id or null), and `updated`; adding a
note advances `updated` even if two changes happen in the same second. The checker
list excludes rows with `note_of` set.

`fixture-portal pair-note-of <id> <target>` reclassifies an existing submission as
a note on another submission from the same person. It preserves the original text
and native file, sets `pairs.note_of`, and records `pair_notes.source_pair_id` so the
attachment download continues to reach the original file. It deletes nothing.
Both submissions must belong to the same person, and neither may already be a note.
The target's `updated` advances.

Reference drawings are public under `/drawings/<ID>.pdf` and `.png`, beside
`/booklet.pdf`. Links come from the booklet's `drawing` spans and appear on file
screens and recipe lists. A sheet-metal twin has its own sheet where available;
other twins explicitly link their base reference. Drawing links are kept out of
recipe instructions and checks. Release installation copies `drawings/` beside
`recipes.html`; Caddy allows `/drawings/*` publicly. See
[`../drawings/README.md`](../drawings/README.md) for generation and coverage.

### Report cause groups

The client signature `converted-with-problem` stays generic until a linked pair
has a final check result. We then group it as
`converted-with-problem: <stopped_step> / <normalized stopped_why>` using
`pairs.report_id`, `checked_at`, `status`, `stopped_step` and `stopped_why`.
A passing check without a stop uses `converted-with-problem: no stop found`.
Numbers, identifiers, paths and quoted names are removed from the cause text;
whitespace and case are normalized. Other client signatures are unchanged.
When several checked pairs are linked, the latest `checked_at` wins, with pair
id breaking ties. Pending results do not replace a final result.

Run `fixture-portal reports resign` once to re-group stored generic reports
with checked pairs. Repeating it is safe. Live checks and late report intake
use the same database triggers; empty groups are removed. The original client
signature is retained for intake retry validation. Bundles remain opaque CADIR
fragments and are not parsed for cause fields. Re-grouping creates no notices.
Restart all portal processes together when deploying this schema: its triggers
use the signature function registered on each portal database connection.

### Permanent report reader

`GET /api/reports/<id-or-unique-hex-prefix>` returns one report object.
`GET /api/reports?status=new&since=0&limit=50` returns `{"reports":[...]}`,
newest first (id breaks ties). `since` is an inclusive Unix timestamp in seconds;
`limit` defaults to 50 and is clamped to 1–100. An exact id wins; an ambiguous
prefix returns 409, a missing report 404, and an invalid prefix 400.

Both routes require the dedicated report-reader bearer credential, minted with
`fixture-portal reports reader-token --out PATH`. This writes a new mode-0600 file,
prints no token, and stores only its SHA-256 digest in the portal settings. It
refuses an existing output path, including symlinks. Minting again to a new path
rotates the credential immediately for both running portal instances. The bot,
worker, volunteer and admin credentials do not grant report-reader access.
Authentication failures use 404, like the bot API.

The object includes all `reports show` fields, `kind`, `signature_group` (also
available as `group`), `bundle_path` when the stored bundle exists, and
`group_counts`: `{status,fixed_in,kind,n}` counts for the same signature group.
These are the summary/diagnostic fields currently retained by pull; bundles are
opaque files and are not decoded by this API. The only stored contact field,
`discord_user_id`, is omitted unless `personal=1` is supplied (on either route).
The portal does not currently store email, IP or user-agent fields for reports.
Deleted reports remain visible with `deleted: true` and their erased fields null.

Reading never updates the database or downloads/pulls a report. Responses use
`Cache-Control: no-store`. Each portal process allows 120 authenticated reader
requests in a rolling minute, then returns 429 with `Retry-After: 60`. Restarting
that process clears its in-memory budget. GET/HEAD are the only supported methods.
Keep these routes on the existing tailnet-only portal origin on port 8443;
the public Caddy allowlist excludes `/api/reports`.

Install the client on each reader machine (there is no shared portal client
installer):

```sh
install -Dm755 portal/deploy/report-read ~/.local/bin/report-read
report-read abcd1234
report-read abcd1234 --personal --json
report-read --list --status new --limit 20
```

It reads the token file `~/.config/fixture-portal/report-reader-token` (`FIXTURES_REPORT_TOKEN_FILE` overrides the path), sends
`User-Agent: fixtures-report-read/1.0`, and uses `FIXTURES_REPORT_URL` or
`FH_ADMIN_BASE_URL` if set. Otherwise it uses the origin of the existing
`~/.config/fixture-portal/admin-url` (`FIXTURES_ADMIN_URL_FILE` can override that
configuration path); the admin token in that URL is discarded. URLs must be HTTPS
origins; redirects are refused. The client needs Python 3 and tailnet access.
See [DEPLOY.md](DEPLOY.md#installing-the-report-reader) for credential installation.
