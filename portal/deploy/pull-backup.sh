#!/bin/bash
# On the build host: copy the portal VM's nightly backups here, where restic-home picks them up.
#   pull-backup.sh [SSH_HOST]   (default: fixtures-vm)
set -euo pipefail
host=${1:-fixtures-vm}
dest=${FIXTURES_BACKUP_DIR:-$HOME/Backups/fixture-portal}
mkdir -p "$dest"
# The backups belong to the service user; read them with sudo on the VM.
rsync -a --delete --rsync-path="sudo rsync" "$host:/var/backups/fixture-portal/" "$dest/"
