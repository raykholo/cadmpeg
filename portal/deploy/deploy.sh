#!/bin/bash
# Deploys the portal to the VM with no gap for volunteers. Run on aurora from the main checkout:
#   portal/deploy/deploy.sh            # build, copy, restart the two copies one at a time
#   portal/deploy/deploy.sh --assets   # booklet, PDFs, expect.json only (no restart needed)
# The binary is built here in a Debian 13 container (the VM's glibc), not on the VM, so the
# VM's two cores keep serving. Each copy is restarted only after the other is healthy; Caddy
# sends requests to the healthy one meanwhile.
set -euo pipefail

host=${FIXTURES_HOST:-fixtures-vm}
repo=$(cd "$(dirname "$0")/../.." && pwd)
cache=${FIXTURES_BUILD_CACHE:-$HOME/.cache/fixtures-build}
ports=(8788 8787)

die() { echo "deploy: $*" >&2; exit 1; }

cd "$repo"
[[ $(git rev-parse --abbrev-ref HEAD) == main ]] || die "deploy from main"
[[ -z $(git status --porcelain -- portal recipes.html expect.json '*.pdf') ]] || die "uncommitted changes"
rev=$(git rev-parse --short HEAD)

echo "deploy: booklet and assets ($rev)"
rsync -a --delete --exclude target --exclude data --exclude incoming --exclude TRACKER.md \
	--exclude /bin --exclude /releases --exclude /current --exclude .git --exclude 'grabcad-*' \
	"$repo/" "$host:/opt/fixture-portal/"
[[ ${1:-} == --assets ]] && { echo "deploy: assets done (the portal reloads the booklet itself)"; exit 0; }

echo "deploy: building $rev in rust:1-trixie"
mkdir -p "$cache/target-portal" "$cache/cargo-home"
docker run --rm --user "$(id -u):$(id -g)" -v "$repo/portal:/src:ro,Z" -v "$cache:/b:Z" \
	-e CARGO_HOME=/b/cargo-home -e HOME=/b -w /src rust:1-trixie \
	nice cargo build --release --target-dir /b/target-portal -q
bin=$cache/target-portal/release/fixture-portal
[[ -x $bin ]] || die "no binary at $bin"

echo "deploy: installing release $rev"
ssh "$host" "install -d /opt/fixture-portal/releases/$rev"
scp -q "$bin" "$host:/opt/fixture-portal/releases/$rev/fixture-portal"
ssh "$host" "ln -sfn /opt/fixture-portal/releases/$rev /opt/fixture-portal/current.new && mv -T /opt/fixture-portal/current.new /opt/fixture-portal/current"

healthy() { ssh "$host" "curl -fsS -m 2 http://127.0.0.1:$1/healthz" >/dev/null 2>&1; }
for p in "${ports[@]}"; do
	other=$([[ $p == 8787 ]] && echo 8788 || echo 8787)
	healthy "$other" || die "the other copy ($other) isn't healthy; not restarting $p"
	echo "deploy: restarting the copy on $p"
	ssh "$host" "sudo systemctl restart fixture-portal@$p"
	for _ in $(seq 1 60); do healthy "$p" && break; sleep 0.5; done
	healthy "$p" || die "the copy on $p didn't come back; the one on $other is still serving"
done

# Keep the last five releases.
ssh "$host" 'cd /opt/fixture-portal/releases && ls -1t | tail -n +6 | xargs -r rm -rf'
echo "deploy: $rev is live on both copies"
