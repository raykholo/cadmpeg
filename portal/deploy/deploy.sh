#!/bin/bash
# Deploys the portal to the VM with no gap for volunteers. Run on the build host from the main checkout:
#   portal/deploy/deploy.sh            # build, copy, restart the two copies one at a time
#   portal/deploy/deploy.sh --assets   # booklet, PDFs, expect.json only (no restart needed)
# Both end with refresh-static.sh: the public static mirror is rebuilt and checked against this deploy.
#   portal/deploy/deploy.sh --restart  # restart the running release, one copy at a time
#                                      # (after a change to /etc/fixture-portal.env)
# The binary is built here in a Debian 13 container (the VM's glibc), not on the VM, so the
# VM's two cores keep serving. Each copy is restarted only after the other is healthy; Caddy
# sends requests to the healthy one meanwhile.
#
# A release carries its own booklet, answer key and PDFs next to the binary, so a running copy
# never reads content its code can't parse: the old copy keeps its own until it is restarted.
# The checkout in /opt/fixture-portal (docs, scripts) is synced last.
set -euo pipefail

host=${FIXTURES_HOST:-fixtures-vm}
repo=$(cd "$(dirname "$0")/../.." && pwd)
cache=${FIXTURES_BUILD_CACHE:-$HOME/.cache/fixtures-build}
ports=(8788 8787)

die() { echo "deploy: $*" >&2; exit 1; }

cd "$repo"
[[ $(git rev-parse --abbrev-ref HEAD) == main ]] || die "deploy from main"
[[ -z $(git status --porcelain -- portal recipes.html expect.json drawings builders '*.pdf') ]] || die "uncommitted changes"
python3 tools/booklet_pdf.py check >/dev/null || die "the booklet PDF is older than recipes.html: python3 tools/booklet_pdf.py render, commit, then deploy"
rev=$(git rev-parse --short HEAD)

sync_checkout() {
	rsync -a --delete --exclude target --exclude data --exclude incoming --exclude TRACKER.md \
		--exclude /bin --exclude /releases --exclude /current --exclude .git --exclude 'grabcad-*' --exclude __pycache__ \
		"$repo/" "$host:/opt/fixture-portal/"
}
# Copies the booklet, answer key and PDFs into a release folder. Each file lands in a temporary
# folder and is then renamed into place, so a copy reloading meanwhile reads whole files; PDFs of
# older booklets are removed only after the new one is in.
install_content() {
	local dst=$1 pdfs bundle
	pdfs=$(cd "$repo" && ls -1 cad-fixture-recipes-v*.pdf)
	# The Inventor one-zip builder (Python + pywin32 + build_inventor.py + Run.bat) is assembled here, on the deploy host,
	# from two pinned, hash-checked downloads kept in $cache/inventor-bundle (fetched once, not on every deploy). It is never
	# stored in git. Built first, so a failed download stops the deploy before anything on the VM changes.
	bundle=$(mktemp -d)
	trap "rm -rf '$bundle'" EXIT   # on any exit, including a failed deploy
	python3 "$repo/builders/package/inventor_bundle.py" --cache-dir "$cache/inventor-bundle" --out-dir "$bundle" || die "the Inventor bundle did not build"
	ssh "$host" "rm -rf '$dst/content.new' && mkdir -p '$dst/content.new'"
	# Reference drawings are public release assets beside the booklet. rsync
	# renames complete files into place before recipes.html starts linking them.
	rsync -a --delete "$repo/drawings/" "$host:$dst/drawings/"
	# Fixture Builder scripts (generated, committed) are public downloads beside the drawings.
	ssh "$host" "mkdir -p '$dst/builders'"
	# (The Inventor bundle zips already on the VM are left alone by this sync, so the live link never 404s; stale ones go below.)
	rsync -a --delete --exclude '/inventor/Inventor-builder-*.zip' "$repo/builders/dist/" "$host:$dst/builders/"
	# Only the zip files, with explicit modes: copying the folder itself would put mktemp's 0700 on builders/inventor/ and the
	# portal (another user) could not read any Inventor download.
	rsync -rt --chmod=D755,F644 "$bundle"/*.zip "$host:$dst/builders/inventor/"
	# shellcheck disable=SC2046 # one zip name per word
	ssh -o ServerAliveInterval=30 -o ServerAliveCountMax=3 "$host" timeout 60 bash -s -- "$dst/builders/inventor" $(cd "$bundle" && ls -1 Inventor-builder-*.zip) <<'EOF2'
set -euo pipefail
cd "$1"; shift
for f in Inventor-builder-*.zip; do
	keep=0
	for k in "$@"; do [[ $f == "$k" ]] && keep=1; done
	[[ $keep == 1 ]] || rm -f "$f"
done
EOF2
	# Hand-written builder folders (the Solid Edge repro-pair generator and its README) are served beside them; the sync
	# above deletes anything not in dist, so this one comes after it.
	ssh "$host" "mkdir -p '$dst/builders/solidedge/repro'"
	rsync -a --delete "$repo/builders/solidedge/repro/" "$host:$dst/builders/solidedge/repro/"
	# shellcheck disable=SC2086 # one PDF name per word
	(cd "$repo" && scp -q recipes.html expect.json $pdfs "$host:$dst/content.new/")
	# shellcheck disable=SC2086
	ssh "$host" bash -s -- "$dst" $pdfs <<'EOF'
set -euo pipefail
cd "$1"; shift
mv -f content.new/* . && rmdir content.new
for f in cad-fixture-recipes-v*.pdf; do
	keep=0
	for k in "$@"; do [[ $f == "$k" ]] && keep=1; done
	[[ $keep == 1 ]] || rm -f "$f"
done
EOF
}

healthy() { ssh "$host" "curl -fsS -m 2 http://127.0.0.1:$1/healthz" >/dev/null 2>&1; }
rolling_restart() {
	local p other
	for p in "${ports[@]}"; do
		other=$([[ $p == 8787 ]] && echo 8788 || echo 8787)
		healthy "$other" || die "the other copy ($other) isn't healthy; not restarting $p"
		echo "deploy: restarting the copy on $p"
		ssh "$host" "sudo systemctl restart fixture-portal@$p"
		for _ in $(seq 1 60); do healthy "$p" && break; sleep 0.5; done
		healthy "$p" || die "the copy on $p didn't come back; the one on $other is still serving"
	done
}

if [[ ${1:-} == --restart ]]; then
	echo "deploy: restarting $(ssh "$host" "readlink -f /opt/fixture-portal/current")"
	rolling_restart
	echo "deploy: both copies restarted"
	exit 0
fi

if [[ ${1:-} == --assets ]]; then
	live=$(ssh "$host" "readlink -f /opt/fixture-portal/current")
	echo "deploy: booklet and answer key into the running release ($live)"
	install_content "$live"
	sync_checkout
	echo "deploy: assets done (the portal reloads the booklet itself)"
	"$repo/portal/deploy/refresh-static.sh" || die "the public mirror does not match this deploy yet (see above)"
	exit 0
fi

echo "deploy: building $rev in rust:1-trixie"
mkdir -p "$cache/target-portal" "$cache/cargo-home"
# 11-26 build-host post-mortem: every heavy run on a build host has a hard memory cap (outside the build queue it must set one).
docker run --rm --memory=8g --memory-swap=8g --user "$(id -u):$(id -g)" -v "$repo/portal:/src:ro,Z" -v "$cache:/b:Z" \
	-e CARGO_HOME=/b/cargo-home -e HOME=/b -w /src rust:1-trixie \
	nice cargo build --release --target-dir /b/target-portal -q
checker=$cache/target-portal/release/fixture-check
[[ -x $checker ]] || die "no checker binary at $checker"
bin=$cache/target-portal/release/fixture-portal
[[ -x $bin ]] || die "no binary at $bin"

echo "deploy: installing release $rev"
ssh "$host" "install -d /opt/fixture-portal/releases/$rev"
# Upload under a temporary name and rename into place: redeploying the live revision would otherwise
# overwrite a running binary in place, which scp refuses ("Text file busy").
scp -q "$bin" "$host:/opt/fixture-portal/releases/$rev/fixture-portal.new"
scp -q "$checker" "$host:/opt/fixture-portal/releases/$rev/fixture-check.new"
ssh "$host" "cd /opt/fixture-portal/releases/$rev && mv -f fixture-portal.new fixture-portal && mv -f fixture-check.new fixture-check"
install_content "/opt/fixture-portal/releases/$rev"
ssh "$host" "ln -sfn /opt/fixture-portal/releases/$rev /opt/fixture-portal/current.new && mv -T /opt/fixture-portal/current.new /opt/fixture-portal/current"

rolling_restart

echo "deploy: syncing the checkout"
sync_checkout

# Install the independent checker without changing the portal rolling restart.
ssh "$host" bash -s <<'EOF'
set -euo pipefail
changed=0
for name in fixture-check fixture-check-recheck solidcraft-cli-update fixture-reports-pull fixture-portal-canary; do
    for kind in service timer; do
        src="/opt/fixture-portal/portal/deploy/$name.$kind"
        dst="/etc/systemd/system/$name.$kind"
        if ! cmp -s "$src" "$dst"; then
            sudo install -m 644 "$src" "$dst"
            changed=1
        fi
    done
done
# On-demand services (no timer): cadmpeg-update runs `sudo systemctl start cadmpeg-update.service` after a candidate is staged.
for name in cadmpeg-update; do
    src="/opt/fixture-portal/portal/deploy/$name.service"
    dst="/etc/systemd/system/$name.service"
    if ! cmp -s "$src" "$dst"; then
        sudo install -m 644 "$src" "$dst"
        changed=1
    fi
done
if [[ $changed == 1 ]]; then sudo systemctl daemon-reload; fi
sudo systemctl enable --now fixture-portal-canary.timer
EOF

# The front's Caddyfile (which paths are public) lives in the repo too; install it when it changed,
# after validating it with the same Caddy image, and reload Caddy in place (no dropped requests).
echo "deploy: checking the front's Caddyfile"
scp -q "$repo/portal/deploy/stack/Caddyfile" "$host:/tmp/Caddyfile.deploy"
ssh -o ServerAliveInterval=30 -o ServerAliveCountMax=3 "$host" 'timeout 300 bash -s' <<'EOF2'
set -euo pipefail
cd /opt/stacks/fixtures
die() { echo "deploy: $*" >&2; exit 1; }
# Docker must not read this heredoc's stdin: on 11-27 the container file check
# swallowed the rest of the script, so the reload never ran. Redirect every Docker call.
# Unchanged files still need verification: the running config can lag the file.
if cmp -s /tmp/Caddyfile.deploy Caddyfile; then
  rm -f /tmp/Caddyfile.deploy
else
  image=$(sed -n 's/^ *image: *\(caddy:[^ #]*\).*/\1/p' compose.yaml)
  sudo docker run --rm -v /tmp/Caddyfile.deploy:/etc/caddy/Caddyfile:ro "$image" \
    caddy validate --config /etc/caddy/Caddyfile --adapter caddyfile </dev/null >/dev/null
  sudo cp -p Caddyfile "Caddyfile.bak-$(date +%Y%m%d%H%M%S)"
  sudo sh -c 'cat /tmp/Caddyfile.deploy > Caddyfile'
  # Preserve the bind-mounted inode and confirm the container sees the installed file.
  sudo docker compose exec -T caddy cat /etc/caddy/Caddyfile </dev/null | cmp -s - /tmp/Caddyfile.deploy \
    || die "Caddy still sees the old Caddyfile"
  rm -f /tmp/Caddyfile.deploy
fi

check_dir=$(mktemp -d)
trap 'rm -rf "$check_dir"' EXIT
normalize() {
  if command -v jq >/dev/null 2>&1; then
    jq -S -c . "$1"
  else
    python3 - "$1" <<'PYJSON'
import hashlib
import json
import sys
with open(sys.argv[1]) as source:
    canonical = json.dumps(json.load(source), sort_keys=True, separators=(",", ":"))
print(hashlib.sha256(canonical.encode()).hexdigest())
PYJSON
  fi
}
sudo docker compose exec -T caddy caddy adapt --config /etc/caddy/Caddyfile --adapter caddyfile \
  </dev/null >"$check_dir/installed.json"
normalize "$check_dir/installed.json" >"$check_dir/installed.normalized"
config_matches() {
  sudo docker compose exec -T caddy wget -qO- http://127.0.0.1:2019/config/ \
    </dev/null >"$check_dir/live.json" || die "cannot fetch Caddy's running config from the admin API"
  normalize "$check_dir/live.json" >"$check_dir/live.normalized" \
    || die "cannot normalize Caddy's running config"
  cmp -s "$check_dir/installed.normalized" "$check_dir/live.normalized"
}
timeout 60 sudo docker compose exec -T caddy caddy reload --config /etc/caddy/Caddyfile --adapter caddyfile \
  </dev/null >/dev/null || die "Caddy reload failed or exceeded 60 seconds"
if ! config_matches; then
  echo "deploy: running Caddy config differs; retrying with --force"
  timeout 60 sudo docker compose exec -T caddy caddy reload --force --config /etc/caddy/Caddyfile --adapter caddyfile \
    </dev/null >/dev/null || die "forced Caddy reload failed or exceeded 60 seconds"
  config_matches || die "running Caddy config still differs from the installed Caddyfile after forced reload"
fi

# Use the container's environment, just as Caddy does when adapting the port placeholder.
public_port=$(sudo docker compose exec -T caddy sh -c 'printf "%s" "${FIXTURES_PUBLIC_PORT:-8080}"' </dev/null)
mapfile -t public_paths < <(awk '$1 == "@public" && $2 == "path" { for (i=3; i<=NF; i++) { if ($i ~ /^#/) break; print $i } }' Caddyfile)
[[ ${#public_paths[@]} -gt 0 ]] || die "no @public paths found in Caddyfile"
for path in "${public_paths[@]}"; do
  [[ $path == *'*'* || $path == *'?'* || $path == *'['* ]] && continue
  status=$(curl -sS --max-time 10 --path-as-is -o "$check_dir/body" -w '%{http_code}' \
    "http://127.0.0.1:$public_port$path") || die "public path $path could not be reached"
  if [[ $status == 404 && $(cat "$check_dir/body") == "Not found" ]]; then
    die "public path $path returned Caddy's Not found 404 on port $public_port"
  fi
done
echo "deploy: Caddy running config verified and public paths checked"
EOF2

# From outside, through Cloudflare and the Funnel, as a volunteer or their agent reaches it.
# Right after the restart and Caddy reload, a large file's first HEAD can time out (11-26: the Inventor zip
# answered 000 once, then 200 in 0.1 s), so one failed pass is retried after 30 s; a second failure is real.
if ! "$repo/portal/deploy/smoke-public.sh"; then
  echo "deploy: a public path failed right after the restart; checking again in 30 s"
  sleep 30
  "$repo/portal/deploy/smoke-public.sh" || die "a public path failed from outside (see above)"
fi

# Keep the last five releases.
ssh "$host" 'cd /opt/fixture-portal/releases && ls -1t | tail -n +6 | xargs -r rm -rf'
echo "deploy: $rev is live on both copies"
# The public builders come from the GitHub Pages mirror: refresh it now and wait until it matches (12-12: 15 min stale otherwise).
"$repo/portal/deploy/refresh-static.sh" || die "the public mirror does not match this deploy yet (see above)"
