# Workflow counterparts

| Forgejo workflow | GitHub counterpart |
| --- | --- |
| `.forgejo/workflows/ci.yml` | `ci.yml`: portal tests, worker tests, and builder checks. |
| `.forgejo/workflows/audit.yml` | `audit.yml`: audits the portal lockfile on dependency pull requests and weekly, with manual runs available. Findings fail the run and appear in the job summary; no issues are created or updated. The source workflow has no advisory ignores. |
| `.forgejo/workflows/ui-audit.yml` | None: the live-page and local-portal browser audits remain on Forgejo. |

Not ported: the UI audits
