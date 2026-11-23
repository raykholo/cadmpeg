#!/usr/bin/env python3
"""Branch protection on main requires the checks 'ci / test (pull_request)' and 'ci / builders (pull_request)'.
A check's name is '<workflow name> / <job name> (<event>)', and a job's name is its id unless it sets 'name:'.
Fail if this workflow would no longer produce those names (merges would hang forever). To rename them,
change the branch protection first (ask server-setup), then this list."""
import re, sys
from pathlib import Path

REQUIRED = ('test', 'builders')
text = Path(sys.argv[1] if len(sys.argv) > 1 else '.forgejo/workflows/ci.yml').read_text()
problems = []
if not re.search(r'^name:\s*["\']?ci["\']?\s*$', text, re.M):
    problems.append("the workflow is no longer named 'ci'")
if not re.search(r'^\s+pull_request:', text, re.M):
    problems.append('the workflow no longer runs on pull_request')
jobs = text.split('\njobs:\n', 1)[1] if '\njobs:\n' in text else ''
blocks = dict(re.findall(r'^  ([A-Za-z0-9_-]+):\s*\n((?:(?:    .*|\s*)\n)*)', jobs + '\n', re.M))
for job in REQUIRED:
    if job not in blocks:
        problems.append(f"job '{job}' is gone")
    elif re.search(r'^    name:\s*(.+)$', blocks[job], re.M) and re.search(r'^    name:\s*(.+)$', blocks[job], re.M).group(1).strip('\'" ') != job:
        problems.append(f"job '{job}' sets a different display name")
if problems:
    sys.exit('required checks would change (branch protection needs ci / test and ci / builders): ' + '; '.join(problems))
print('required checks present: ci / test, ci / builders')
