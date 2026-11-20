import { writeFileSync } from "node:fs";
import { tracker } from "./tracker.mjs";

const fixture = await tracker();
try {
  const empty = await (await fixture.fetch("/")).text();
  await fixture.settings({ public: "on", show_name: "on" });
  const shared = await (await fixture.fetch("/")).text();
  writeFileSync(new URL("../out.md", import.meta.url), `The progress host now serves a public tracker at / and /tracker. Pair sharing and display names start off. Each private pair page has a form for choosing a public title, sharing progress, and optionally showing a typed name. Project cards are always public. Cards sort by measurement time, and public responses are never cached. The new migration adds the sharing settings. The README describes the page, settings, and migration.

Tests: node --test in cloud/ passed all 20 tests, with no network requests. The tests cover privacy defaults, sharing, escaped display names, removal, origin checks, text validation, ordering, project cards, the empty state, batched queries, existing host behavior, and private pages. Node prints its experimental SQLite notice.

No changes have been pushed or deployed. Apply migration 0002_public_tracker.sql before deploying.

The following is the exact public HTML returned from the synthetic test fixtures, first with sharing off and then with sharing and the display name on. Generate it again with node test-support/review.mjs from cloud/.

Empty state with RailCore:

\`\`\`html
${empty}
\`\`\`

Shared pair and RailCore:

\`\`\`html
${shared}
\`\`\`
`);
} finally {
  fixture.DB.close();
}
