# Fixture helpdesk: plan (draft 2026-10-20)

Replace Discord back-and-forth with a guided web flow: one long private link per volunteer,
one recipe step at a time, upload, instant automatic check, ask for help in place.

## Why not a claude.ai Artifact
- Volunteers are outside Ray's org; artifact sign-in, db writes and uploads are org/guest only.
- Artifact uploads take images/PDF/text, not .ipt/.f3d/.sldprt.
- Rule: volunteer files stay local. An artifact puts them on a hosted service.
So: a small self-hosted app on Ray's own box. CAD files never leave it.

## Shape
- **Link = identity.** `https://<host>/v/<128-bit token>`; Ray mints one per volunteer with a CLI
  (`fixture-helpdesk invite <handle>`). No accounts, no passwords. Revocable.
- **Step 0: the card.** App + exact version, OS, licence type, CC0 tick, optional credit name.
  Nothing uploads before CC0 is ticked.
- **Pick software:** Inventor / Fusion / SolidWorks (several allowed). Builds that person's queue.
- **One step per screen:** ID, what to make, the "How" line, the figure, "start from: P01a"
  (twins always say which file to open), file name to save as, an upload box.
- **Upload → automatic check (the big win).** Runs cadmpeg `check` + `inventor-to-solidcraft` →
  `solidcraft-cli eval`, compares volume/bbox/radii with the recipe's analytic values, and says
  right away: "matches", or "volume 5961, expected 5983: looks like it was made from b, not a".
  Pass → next step. Fail → redo or "keep it and explain" (both are useful data).
- **Stuck?** On every step: a question box and a screenshot upload. An AI helper answers live with
  the recipe, the figure, the checker result and the volunteer's screenshot as context.
  If unsure, or if the volunteer asks for a person, it goes to the review queue.
- **Review queue (replaces Ray as relay).** Open questions, failed checks, new sets. The
  "solidcraft parts" session watches it and answers. Only product calls go to Ray.
- **Admin page for Ray:** one row per volunteer (progress, last seen, open questions). Replaces TRACKER.md.

## Single source of truth
The site parses `recipes.html` itself (rows, twins, How lines, figures, section notes, the
SolidWorks table) and re-reads it when it changes, so the booklet and the site never disagree.
Expected values per file live in `expect.json`. (Changed from the first draft's recipes.json:
same result, no duplicate data.)

## Safety
- Uploads are untrusted: size cap, extension allow-list, stored outside the web root, checked in
  a sandbox (bubblewrap, no network, `nice -n 19`, 30 s timeout), never served back publicly.
- Volunteer screenshots of commercial CAD UI are viewed privately only, never committed or published.
- The AI helper gets the booklet and that one step; it can't see other volunteers' files.

## Build order (each piece usable on its own)
1. Booklet parser + expect.json (done).
2. App skeleton: invite links, card, software pick, step pages, uploads to `incoming/` (~4 h).
3. Automatic check on upload, expected values per step (~4 h).
4. Help: questions + screenshots, AI answers, review queue (~3 h).
5. Admin page, deploy behind Tailscale Funnel, try one volunteer first (one who is mid-redo) (~2 h).

Stack: Rust (axum + server-rendered HTML, no JS framework), SQLite, files on disk.

## Needs Ray
- **Hosting (decided 2026-10-20):** Tailscale Funnel on a server Ray sets up (not xps-aurora).
  Public URL `https://<machine>.<tailnet>.ts.net/v/<token>`, no domain needed. Cloudflare
  Tunnel was ruled out: a stable public hostname needs a domain on Cloudflare, and the
  no-domain quick tunnels get a random URL that changes on every restart.
- **AI helper spend:** an Anthropic API key with a monthly cap, or no live AI (questions only go to the queue).
