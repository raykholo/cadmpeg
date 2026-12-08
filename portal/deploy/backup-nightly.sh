#!/bin/bash
# One dated, consistent copy of the portal (database + uploads) under /var/backups/fixture-portal,
# keeping the last 14. The build host pulls them (deploy/pull-backup.sh) for its restic backup.
set -euo pipefail
root=/var/backups/fixture-portal
dest=$root/$(date +%F)
[[ -e $dest ]] && dest=$dest-$(date +%H%M)
/opt/fixture-portal/portal/target/release/fixture-portal backup "$dest"
ls -1d "$root"/20* 2>/dev/null | sort | head -n -14 | xargs -r rm -rf
