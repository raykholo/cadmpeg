# fixture-helpdesk

A guided website for the CAD fixture recipe volunteers. It replaces the Discord back-and-forth.

- **One private link per volunteer** (`/v/<64 hex chars>`). No accounts or passwords.
- **Card first:** app versions, licence, the "by hand" statement and the CC0 dedication. Nothing can
  be uploaded before both boxes are ticked.
- **Pick apps:** Inventor, Fusion and/or SolidWorks. Each app gets its own ordered list of files.
- **One file per screen:** what to make, the numbered steps, the booklet's figure, the file name to
  save as, an upload box and "skip for now".
- **Automatic check on upload:** cadmpeg decodes the file (in bubblewrap: no network, read-only
  system, 60 s limit, `nice 19`), `solidcraft-cli eval` measures it, and the result is compared
  with `../expect.json`. The volunteer sees "matches", or what differs plus a hint: it matches
  another twin (made from the wrong file), it's upside down, it's turned 90°, or a twin is identical
  to its `a` (the change didn't save). Assemblies and SolidWorks files are received and checked by hand.
- **Stuck?** Every screen has a question box with a screenshot upload. With `ANTHROPIC_API_KEY` set,
  an AI helper answers in seconds (recipe, latest check result and screenshot as context) and hands
  over to a person when unsure. The volunteer can always press "Ask a person".
- **Admin page:** volunteers and their progress, questions waiting for a person (answer in place),
  recent uploads with results, each volunteer's card, files, measurements and decoder logs.

The site reads `../recipes.html` directly (and re-reads it when it changes), so the booklet and
the site always agree. Expected values live in `../expect.json`, keyed by file id.

## Run it locally

```sh
cd ~/Documents/cad-fixture-recipes/helpdesk
CARGO_TARGET_DIR=$PWD/target nice cargo build --release
export FH_CADMPEG_INVENTOR=~/Documents/GitHub/cadmpeg/target/release/cadmpeg
export FH_CADMPEG_F3D=~/Documents/GitHub/cadmpeg-f3d-history/target/release/cadmpeg
export FH_SOLIDCRAFT_CLI=~/.local/bin/solidcraft-cli
./target/release/fixture-helpdesk invite testvol     # prints the volunteer link
./target/release/fixture-helpdesk serve              # prints the admin link
```

## Answer from the command line

```sh
./target/release/fixture-helpdesk questions
./target/release/fixture-helpdesk answer 3 "Open S02a, not S02c, then change only the angle."
```

## Data

Everything lives under `FH_DATA` (default `./data`, gitignored): `helpdesk.db` (SQLite),
`uploads/<handle>/` (every version of every file, never served publicly) and `shots/<handle>/`.
Volunteer files stay on this machine.
