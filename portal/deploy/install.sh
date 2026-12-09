#!/bin/bash
# Installs (or updates) the portal as a systemd service on a Debian box.
#   sudo portal/deploy/install.sh                 # fresh install, empty data
#   sudo portal/deploy/install.sh --data DIR      # bring in a `fixture-portal backup DIR` folder
# Run from the repo checkout at /opt/fixture-portal. See DEPLOY.md.
set -euo pipefail

REPO=/opt/fixture-portal
DATA=/var/lib/fixture-portal
ENV=/etc/fixture-portal.env
UNIT=/etc/systemd/system/fixture-portal.service
BIN=$REPO/portal/target/release/fixture-portal

from=""
if [[ "${1:-}" == "--data" ]]; then
	from=${2:?"--data needs a folder"}
fi

die() { echo "install: $*" >&2; exit 1; }

[[ $EUID -eq 0 ]] || die "run as root (sudo)"
[[ "$(cd "$(dirname "$0")/../.." && pwd)" == "$REPO" ]] || die "the repo must be checked out at $REPO"
command -v bwrap >/dev/null || die "bubblewrap is missing: apt install bubblewrap"
[[ -x $REPO/portal/target/release/fixture-check ]] || die "build both binaries first: cd $REPO/portal && cargo build --release"
[[ -x $BIN ]] || die "build the portal first: cd $REPO/portal && cargo build --release"

id fixtures >/dev/null 2>&1 || useradd --system --home-dir "$DATA" --shell /usr/sbin/nologin fixtures
mkdir -p "$DATA"

if [[ -n $from ]]; then
	[[ -f $from/portal.db ]] || die "$from has no portal.db (make it with: fixture-portal backup DIR)"
	[[ ! -e $DATA/portal.db ]] || die "$DATA already has a portal.db; move it away first"
	cp -a "$from"/. "$DATA"/
	echo "data copied from $from"
fi
chown -R fixtures:fixtures "$DATA"
chmod 750 "$DATA"

if [[ ! -f $ENV ]]; then
	install -m 640 -o root -g fixtures "$REPO/portal/deploy/fixture-portal.env.example" "$ENV"
	echo "wrote $ENV from the example: set FH_BASE_URL, FH_ADMIN_BASE_URL and the decoder paths"
fi
set -a
# shellcheck disable=SC1090
. "$ENV"
set +a
for k in FH_CADMPEG_INVENTOR FH_CADMPEG_F3D FH_SOLIDCRAFT_CLI; do
	[[ -x ${!k:-} ]] || echo "warning: $k (${!k:-unset}) is not an executable; uploads will read \"couldn't open\""
done

# Two copies (8787, 8788) behind Caddy, so deploys restart one at a time (deploy.sh). The
# binary is a release under /opt/fixture-portal/releases, linked from /opt/fixture-portal/current.
if [[ ! -e $REPO/current ]]; then
	install -d "$REPO/releases/initial"
	install -m 755 "$BIN" "$REPO/releases/initial/fixture-portal"
	ln -sfn "$REPO/releases/initial" "$REPO/current"
fi
install -m 755 "$REPO/portal/target/release/fixture-check" "$REPO/current/fixture-check"
id fixture-check >/dev/null 2>&1 || useradd --system --user-group --no-create-home --shell /usr/sbin/nologin fixture-check
for name in fixture-check fixture-check-recheck solidcraft-cli-update fixture-portal-canary; do
	install -m 644 "$REPO/portal/deploy/$name.service" "/etc/systemd/system/$name.service"
	install -m 644 "$REPO/portal/deploy/$name.timer" "/etc/systemd/system/$name.timer"
done
rm -f "$UNIT"
install -m 644 "$REPO/portal/deploy/fixture-portal@.service" /etc/systemd/system/fixture-portal@.service
# Nightly backups (the build host pulls them).
install -d -m 750 -o fixtures -g fixtures /var/backups/fixture-portal
install -m 644 "$REPO/portal/deploy/fixture-portal-backup.service" /etc/systemd/system/fixture-portal-backup.service
install -m 644 "$REPO/portal/deploy/fixture-portal-backup.timer" /etc/systemd/system/fixture-portal-backup.timer
systemctl daemon-reload
systemctl enable --now fixture-portal-backup.timer >/dev/null
systemctl enable --now fixture-check.timer fixture-check-recheck.timer solidcraft-cli-update.timer fixture-portal-canary.timer >/dev/null
for p in 8787 8788; do
	systemctl enable fixture-portal@$p >/dev/null
	systemctl restart fixture-portal@$p
done

for _ in 1 2 3 4 5 6 7 8 9 10; do
	if curl -fsS -o /dev/null http://127.0.0.1:8787/; then
		echo "fixture-portal is up on 127.0.0.1:8787"
		runuser -u fixtures -- env FH_DATA="$FH_DATA" "$BIN" status
		exit 0
	fi
	sleep 1
done
journalctl -u 'fixture-portal@*' -n 30 --no-pager
die "the service did not answer on 127.0.0.1:8787"
