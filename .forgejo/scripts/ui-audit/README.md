# UI audit

`audit.py` opens public pages in Chromium (GET only) at 390, 430, 768 and 1600 px wide, in en-US and de-DE, and
records page overflow, text under 12 px, tap targets under 40 px and, on phones (4x CPU throttle), load time.

* `urls-live.txt`: the live public pages (progress and fixtures sites). Run daily by `.forgejo/workflows/ui-audit.yml`.
* `urls-local.txt`: `/recipes` and the volunteer pages, which need a portal with a test volunteer. Run on portal PRs against a
  portal built from the PR (`PORTAL` and `VTOKEN` are filled from the environment).
* A job FAILS on page overflow, an HTTP error on a non-optional page, or a phone load or interactive time over 2 s that
  stays over 2 s on one re-measure (`--retry-timing`). Small taps and small text are reported, not failed.
* `--pseudo-de` lengthens every visible text by 35% plus German-like compounds and re-runs the checks at 390 and 1600
  (layout pass for a language the site does not have yet).

Run it by hand: `python3 audit.py urls-live.txt out/` (needs `pip install playwright==1.65.2` and a Chromium;
`--chromium PATH`). Not a required check.
