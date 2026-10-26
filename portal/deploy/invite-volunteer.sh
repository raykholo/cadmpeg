#!/usr/bin/env bash
# Keep all portal output in memory; only the final contract may contain a link.
set +x
set -u
export LC_ALL=C
fail() { printf '%s\n' "$2" >&2; exit "$1"; }
[[ $# == 1 && $1 =~ ^[a-z0-9_.]{2,32}$ ]] || fail 11 'Discord name was not accepted'
username=$1
# The validated alphabet contains no shell quoting characters.
result=$(ssh -o BatchMode=yes -o ConnectTimeout=10 fixtures-vm "sudo -u fixtures bash -s -- '$username'" 2>/dev/null <<'REMOTE'
{ set -a; . /etc/fixture-portal.env || exit 13; set +a; } >/dev/null 2>&1
set +x
set -u
export LC_ALL=C
portal=/opt/fixture-portal/current/fixture-portal
# Serialize this helper's check/create sequence, including concurrent approvals.
exec 9>/tmp/fixture-portal-invite-volunteer.lock
flock -x 9 || exit 13
rows=$("$portal" discord list </dev/null 2>/dev/null) || exit 13
username=$1
handle=
while IFS=$'\t' read -r candidate discord rest; do
  if [[ ${discord,,} == "${username,,}" ]]; then handle=$candidate; break; fi
done <<< "$rows"
if [[ -n $handle ]]; then
  [[ $handle =~ ^[a-zA-Z0-9_-]+$ ]] || exit 13
  output=$("$portal" invite "$handle" </dev/null 2>/dev/null) || exit 13
else
  base=${username,,}
  base=$(printf '%s' "$base" | sed -E 's/_[0-9]+$//; s/\./-/g; s/[^a-z0-9_-]//g')
  [[ -n $base ]] || exit 13
  for ((n=1; n<=20; n++)); do
    handle=$base
    if (( n > 1 )); then handle=$base-$n; fi
    occupied=false
    while IFS=$'\t' read -r candidate rest; do
      if [[ ${candidate,,} == "$handle" ]]; then occupied=true; break; fi
    done <<< "$rows"
    if [[ $occupied == false ]]; then break; fi
    handle=
  done
  [[ -n $handle ]] || exit 13
  output=$("$portal" invite "$handle" --discord "$username" </dev/null 2>/dev/null) || exit 13
  # If another caller created this handle, never disclose their existing link.
  [[ $output != *' already has a link: '* ]] || exit 13
fi
link=${output##* }
[[ $link == https://*/v/* && $link != *[$'\r\n\t ']* ]] || exit 13
"$portal" intercom trust "$handle" on </dev/null >/dev/null 2>&1 || exit 14
printf 'handle %s\nlink %s\n' "$handle" "$link"
REMOTE
)
code=$?
case $code in
  0) ;;
  13) fail 13 'Portal invite failed' ;;
  14) fail 14 'Turning on team chat failed' ;;
  *) fail 12 'Could not reach the portal server' ;;
esac
handle=${result%%$'\n'*}
link=${result#*$'\n'}
[[ $handle =~ ^handle\ [a-zA-Z0-9_-]+$ && $link == 'link https://'*'/v/'* && $link != *[$'\r\n\t']* ]] || fail 13 'Portal invite failed'
url=${link#link }
http=$(curl -s -o /dev/null -w '%{http_code}' --max-time 15 "$url" </dev/null 2>/dev/null)
[[ $http == 200 ]] || { [[ $http =~ ^[0-9]{3}$ ]] || http=000; fail 15 "Link did not load (HTTP $http)"; }
printf '%s\n%s\n' "$handle" "$link"
