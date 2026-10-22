# Review guide

For an agent (or person) reviewing this repo and filing issues on it.

## What's here

| Path | What it is |
|---|---|
| `recipes.html` | The recipe booklet source (print-styled HTML). The portal reads it directly. |
| `cad-fixture-recipes-vX.Y.pdf` | The booklet as sent to volunteers (built from `recipes.html`, see README). |
| `CHANGELOG.md` | One entry per booklet version. No names, ever. |
| `expect.json` | Analytic expected values per file id (volume, bounding box, size, flat-pattern size, hints for known mistakes), and each recipe's revisions after r1. |
| `portal/` | `fixture-portal`: the volunteer website (Rust, axum, SQLite). See `portal/README.md`. |
| `PORTAL-PLAN.md` | The plan and the decisions behind the portal. |

Not in git, and never to be added: `incoming/` (volunteers' files and reviews), `TRACKER.md`
(volunteer handles), `portal/data/` (database, uploads, screenshots), `portal/target/`.

## Run the portal locally

```sh
cd portal
CARGO_TARGET_DIR=$PWD/target nice cargo build --release
FH_BASE_URL=http://127.0.0.1:8787 FH_DATA=/tmp/portal-review ./run-local.sh invite reviewer
FH_BASE_URL=http://127.0.0.1:8787 FH_DATA=/tmp/portal-review ./run-local.sh serve
```

Use your own `FH_DATA` folder so you don't touch the live data. The automatic check needs the local
decoders (`run-local.sh` points at them); without them every upload reads "couldn't open it".
`cargo test` covers the booklet parser, the step list and dependencies, and the checker.

## What to look at

1. **Volunteer flow, as a newcomer:** welcome page, app + year, a file screen, the contents page,
   the questions widget. Is anything unclear, missing, or in the wrong order?
2. **File screens on a wide monitor (1920 × 1080):** nothing should need scrolling or expanding.
   Also check a phone width (390 px): it may scroll, but nothing should overflow sideways.
3. **Recipe correctness:** each recipe names its tool, every position by coordinates, twins start
   from `a`, sketches fully constrained, distinct sheet-metal values (thickness 2, bend radius 1,
   gap 0.5). Booklet wording should be our own, never copied from a CAD product's help.
4. **Expected values (`expect.json`):** analytic, never measured in a commercial CAD product.
   Flag any value you can't derive from the recipe.
5. **Dependencies and locking:** a file waits for the files it starts from; skipping one skips
   what depends on it.
6. **Robustness:** hostile uploads (wrong extension, huge files, non-image "screenshots"), bad
   links, the admin page without its token.
7. **Assets:** every drawing is our own inline SVG. No screenshots, icons or artwork from
   Inventor, Fusion or SolidWorks anywhere in the repo.

## Filing issues

- One problem per issue. Title: what's wrong, in plain words.
- Include: the page or file, steps to reproduce, what you expected, what happened, and a
  screenshot for anything visual (from a test volunteer, never a real one).
- Labels: `portal`, `booklet`, `checker`, `expected-values`, `docs`; plus `bug` or `idea`.
- Never paste volunteer names, handles, links (tokens), or their files into an issue.
