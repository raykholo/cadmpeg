#!/bin/bash
# Keeps the checker's solidcraft-cli on SolidCraft's latest release (solidcraft-cli-update.timer).
# A release is installed only if its tarball matches the release's SHA256SUMS.txt and it measures
# the reference files in cli-smoke/ exactly as baseline.json says (bodies, faces, volume, box: what
# the checker reads). Otherwise the current CLI stays and the reason is in $STATE/status. The
# previous CLI is kept beside it as solidcraft-cli.<version>. A new install leaves $STATE/recheck
# for the unit to start fixture-check-recheck.
#
# Since 0.53.0 solidcraft-cli is a small launcher that refuses to start unless the solidcraft
# program sits beside it. So each release goes into releases/<version>/ with both programs, and
# solidcraft-cli and the kept solidcraft-cli.<version> are symlinks into it (the launcher finds
# its program beside the real file). Kept copies of older single-file CLIs stay plain files.
#
# `--version X.Y.Z` (or SC_TARGET_VERSION) installs exactly that release instead of the latest, in
# either direction: the large-file worker uses it to FOLLOW the VM's version (large-follow-vm.sh)
# and never run ahead of it. A kept solidcraft-cli.X.Y.Z copy is switched to at once; otherwise the
# release is downloaded and checked as above. Without it nothing changes: the VM runs it bare.
set -euo pipefail

target=${SC_TARGET_VERSION:-}
if [[ ${1:-} == --version ]]; then
	target=${2:-}
	[[ $# == 2 ]] || { echo 'usage: solidcraft-cli-update.sh [--version X.Y.Z]' >&2; exit 2; }
elif [[ $# != 0 ]]; then
	echo 'usage: solidcraft-cli-update.sh [--version X.Y.Z]' >&2
	exit 2
fi
if [[ -n $target && ! $target =~ ^[0-9]+\.[0-9]+\.[0-9]+$ ]]; then
	echo "invalid --version: $target" >&2
	exit 2
fi

BIN=${SC_BIN_DIR:-/opt/fixture-portal/bin}
SMOKE=${SC_SMOKE_DIR:-/opt/fixture-portal/portal/deploy/cli-smoke}
STATE=${STATE_DIRECTORY:-/var/lib/solidcraft-cli-update}
API=${SC_RELEASES_API:-https://api.github.com/repos/tangency-labs/solidcraft/releases/latest}
KEEP=3

say() { printf '%s %s\n' "$(date -u +%FT%TZ)" "$*" >"$STATE/status"; echo "$*"; }

# Keep the CLI being replaced as solidcraft-cli.$cur: a symlink into its release, or a copy of a single-file CLI.
keep_current() {
	[[ -n $cur && ! -e $BIN/solidcraft-cli.$cur && ! -L $BIN/solidcraft-cli.$cur ]] || return 0
	if [[ -L $BIN/solidcraft-cli ]]; then
		ln -s "$(readlink "$BIN/solidcraft-cli")" "$BIN/solidcraft-cli.$cur"
	else
		cp -p "$BIN/solidcraft-cli" "$BIN/solidcraft-cli.$cur"
	fi
}
# Make $BIN/solidcraft-cli the given CLI, in one rename: a symlink for a release folder
# (releases/<version>/solidcraft-cli, relative to $BIN), a copy of a single-file CLI otherwise.
use_cli() {
	local src=$1
	[[ -L $src ]] && src=$(readlink "$src")
	if [[ $src == releases/* ]]; then
		ln -sfn "$src" "$BIN/solidcraft-cli.new"
	else
		install -m 755 "$src" "$BIN/solidcraft-cli.new"
	fi
	mv -fT "$BIN/solidcraft-cli.new" "$BIN/solidcraft-cli"
}

work=$(mktemp -d "$STATE/work.XXXXXX")
trap 'rm -rf "$work"' EXIT

cur=$("$BIN/solidcraft-cli" --version 2>/dev/null | awk 'NR == 1 { print $2 }') || cur=""
if [[ -n $target ]]; then
	API=${API%/latest}/tags/v$target
	if [[ $cur == "$target" ]]; then
		say "up to date: $cur (following the requested $target)"
		exit 0
	fi
	# A kept copy of that exact version: switch back or forward without a download.
	if [[ -x $BIN/solidcraft-cli.$target && $("$BIN/solidcraft-cli.$target" --version 2>/dev/null | head -1) == "solidcraft-cli $target" ]]; then
		keep_current
		use_cli "$BIN/solidcraft-cli.$target"
		echo "solidcraft v$target release (switched to the kept copy by solidcraft-cli-update --version)${cur:+; previous $cur kept as solidcraft-cli.$cur}" >"$BIN/solidcraft-cli.VERSION"
		touch "$STATE/recheck"
		say "switched to $target (was ${cur:-none}), kept copy"
		exit 0
	fi
fi

etag=
[[ -n $target ]] || etag=$(cat "$STATE/etag" 2>/dev/null || true)
code=$(curl -sS -m 60 -o "$work/latest.json" -D "$work/headers" -w '%{http_code}' \
	-H 'Accept: application/vnd.github+json' ${etag:+-H "If-None-Match: $etag"} "$API") || code=000
case $code in
304) exit 0 ;;
200) ;;
*) say "error: the releases API answered $code"; exit 1 ;;
esac
new_etag=$(sed -n 's/^[Ee][Tt][Aa][Gg]: *//p' "$work/headers" | tr -d '\r')
done_with_release() { [[ -z $target && -n $new_etag ]] && printf '%s\n' "$new_etag" >"$STATE/etag"; return 0; }

tag=$(jq -r '.tag_name // ""' "$work/latest.json")
if [[ $(jq -r '.draft or .prerelease' "$work/latest.json") != false || ! $tag =~ ^v([0-9]+\.[0-9]+\.[0-9]+)$ ]]; then
	say "skipped ${tag:-a release without a tag}: not a plain release"
	done_with_release
	# Following the VM, a different version is still installed: fail so the unit alerts.
	[[ -n $target ]] && { say "kept ${cur:-none}: v$target is not a plain release, cannot follow the VM"; exit 1; }
	exit 0
fi
ver=${BASH_REMATCH[1]}
if [[ -n $target && $ver != "$target" ]]; then
	say "kept ${cur:-none}: the release for v$target is tagged $tag"
	exit 1
fi
if [[ -z $target && -n $cur && $(printf '%s\n%s\n' "$cur" "$ver" | sort -V | tail -1) == "$cur" ]]; then
	say "up to date: $cur (latest release $ver)"
	done_with_release
	exit 0
fi

# A release that failed the reference check is tried again only when the baseline changes.
key="$tag $(sha256sum "$SMOKE/baseline.json" | cut -d' ' -f1)"
if [[ $(cat "$STATE/rejected" 2>/dev/null || true) == "$key" ]]; then
	# Say the refusal again so a passing API error can't leave cli-watch without it.
	why=$(cat "$STATE/rejected-why" 2>/dev/null || true)
	[[ -n $why ]] && say "$why"
	[[ -n $target ]] && { say "kept ${cur:-none}: $tag was rejected by the reference check, cannot follow the VM"; exit 1; }
	exit 0
fi

asset() { jq -r --arg n "$1" '.assets[] | select(.name == $n) | .browser_download_url' "$work/latest.json"; }
tarball=solidcraft-$ver-linux-x86_64.tar.gz
url=$(asset "$tarball")
sums=$(asset SHA256SUMS.txt)
if [[ -z $url || -z $sums ]]; then
	say "skipped $ver: the release has no $tarball or SHA256SUMS.txt"
	done_with_release
	[[ -n $target ]] && { say "kept ${cur:-none}: the release for $ver has no $tarball or SHA256SUMS.txt, cannot follow the VM"; exit 1; }
	exit 0
fi
curl -fsSL -m 600 -o "$work/$tarball" "$url"
curl -fsSL -m 60 -o "$work/SHA256SUMS.txt" "$sums"
if ! (cd "$work" && grep -E "^[0-9a-f]{64} [ *]$tarball\$" SHA256SUMS.txt | sha256sum -c --status -); then
	say "kept ${cur:-none}: $tarball doesn't match the release's SHA256SUMS.txt"
	exit 1
fi
# The whole bin/ folder: solidcraft-cli starts only with the solidcraft program beside it.
tar -xzf "$work/$tarball" -C "$work" "solidcraft-$ver-linux-x86_64/bin"
cli=$work/solidcraft-$ver-linux-x86_64/bin/solidcraft-cli
if [[ $("$cli" --version 2>/dev/null | head -1) != "solidcraft-cli $ver" ]]; then
	say "kept ${cur:-none}: the $ver CLI doesn't start or reports another version"
	exit 1
fi

mkdir "$work/eval"
for f in "$SMOKE"/*.step; do
	name=$(basename "$f" .step)
	(cd "$work" && timeout 300 "$cli" eval "$f" --json-out "$work/eval/$name.json" >/dev/null 2>&1) || true
done
if ! diff=$(python3 "$SMOKE/compare.py" "$SMOKE/baseline.json" "$work/eval"); then
	printf '%s\n' "$key" >"$STATE/rejected"
	why="kept ${cur:-none}: $ver measures the reference files differently: $(echo "$diff" | head -5 | paste -sd ';' -)"
	printf '%s\n' "$why" >"$STATE/rejected-why"
	say "$why"
	# No done_with_release: keeping the old ETag means the next run fetches the release again
	# (not a 304) and reaches the baseline check above, so a fixed baseline lets it through.
	exit 1
fi

rel=$BIN/releases/$ver
mkdir -p "$BIN/releases"
rm -rf "$rel.new"
cp -a "$work/solidcraft-$ver-linux-x86_64/bin" "$rel.new"
rm -rf "$rel"
mv "$rel.new" "$rel"
keep_current
use_cli "releases/$ver/solidcraft-cli"
echo "solidcraft v$ver release (GitHub, SHA256SUMS checked, reference files match; installed by solidcraft-cli-update)${cur:+; previous $cur kept as solidcraft-cli.$cur}" >"$BIN/solidcraft-cli.VERSION"
# Keep the newest few previous versions.
find "$BIN" -maxdepth 1 -name 'solidcraft-cli.[0-9]*' -printf '%f\n' | sort -V | head -n -$KEEP |
	while read -r old; do rm -f -- "$BIN/$old"; done
# Drop release folders nothing points at any more.
for d in "$BIN"/releases/*/; do
	[[ -d $d ]] || continue
	v=$(basename "$d")
	[[ $(readlink "$BIN/solidcraft-cli" 2>/dev/null) == "releases/$v/solidcraft-cli" ]] && continue
	[[ $(readlink "$BIN/solidcraft-cli.$v" 2>/dev/null) == "releases/$v/solidcraft-cli" ]] && continue
	rm -rf -- "$d"
done
rm -f "$STATE/rejected"
touch "$STATE/recheck"
say "installed $ver${cur:+ (was $cur)}"
done_with_release
