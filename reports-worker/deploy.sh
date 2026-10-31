#!/usr/bin/env bash
set -euo pipefail
# Disable inherited tracing before reading credentials.
set +x
cd -- "$(dirname -- "${BASH_SOURCE[0]}")"
credential="$HOME/.secrets/cloudflare-dutchman-token"
pull_token="$HOME/.secrets/dutchman-reports-pull-token"
if [[ ! -s "$credential" ]]; then
  printf '%s\n' 'Missing Cloudflare credential file.' >&2
  exit 1
fi
CLOUDFLARE_API_TOKEN="$(cat -- "$credential")"
export CLOUDFLARE_API_TOKEN
export WRANGLER_SEND_METRICS=false CI=true
umask 077
state_dir="$(mktemp -d)"
trap 'rm -rf -- "$state_dir"' EXIT
export REPORTS_DEPLOY_STATE="$state_dir"
# Provision through the API so already existing resources are distinguished from failures.
# Credentials stay in the environment and request headers, never process arguments or output.
node --input-type=module <<'JS'
import { readFile, writeFile } from 'node:fs/promises';
const root = 'https://api.cloudflare.com/client/v4';
async function api(path, method = 'GET', body, allowMissing = false) {
  const response = await fetch(root + path, { method, headers: {
    Authorization: `Bearer ${process.env.CLOUDFLARE_API_TOKEN}`, 'Content-Type': 'application/json',
  }, body: body === undefined ? undefined : JSON.stringify(body) });
  if (allowMissing && response.status === 404) return null;
  const result = await response.json();
  if (!response.ok || !result.success) throw new Error(`Provisioning failed (${response.status}).`);
  return result.result;
}
try {
  let account = process.env.CLOUDFLARE_ACCOUNT_ID;
  if (!account) {
    const accounts = await api('/accounts?per_page=50');
    if (accounts.length !== 1) throw new Error('Set CLOUDFLARE_ACCOUNT_ID to select an account.');
    account = accounts[0].id;
  }
  const base = `/accounts/${account}`;
  const name = 'dutchman-reports';
  if (!await api(`${base}/r2/buckets/${name}`, 'GET', undefined, true))
    await api(`${base}/r2/buckets`, 'POST', { name });
  await api(`${base}/r2/buckets/${name}/lifecycle`, 'PUT', { rules: [{
    id: 'expire-seven-days', enabled: true, conditions: { prefix: '' },
    deleteObjectsTransition: { condition: { type: 'Age', maxAge: 604800 } },
    abortMultipartUploadsTransition: { condition: { type: 'Age', maxAge: 86400 } },
  }] });
  let database;
  for (let page = 1; ; page++) {
    const databases = await api(`${base}/d1/database?per_page=100&page=${page}`);
    database = databases.find(db => db.name === name);
    if (database || databases.length < 100) break;
  }
  if (!database) database = await api(`${base}/d1/database`, 'POST', { name });
  let config = await readFile('wrangler.toml', 'utf8');
  config = config.replace(/^database_id = .*$/m, `database_id = "${database.uuid}"`);
  let namespace = 1001;
  config = config.replace(/^namespace_id = .*$/gm, () => `namespace_id = "${namespace++}"`);
  await writeFile('wrangler.toml', config);
  await writeFile(`${process.env.REPORTS_DEPLOY_STATE}/account`, account);
} catch (error) {
  console.error(error.message === 'Set CLOUDFLARE_ACCOUNT_ID to select an account.' ? error.message : 'Cloudflare provisioning failed.');
  process.exitCode = 1;
}
JS
export CLOUDFLARE_ACCOUNT_ID="$(cat -- "$state_dir/account")"
./node_modules/.bin/wrangler d1 execute dutchman-reports --remote --file schema.sql --yes
if [[ ! -e "$pull_token" ]]; then
  # Noclobber prevents simultaneous runs from replacing an existing token.
  (set -o noclobber; openssl rand -hex 32 > "$pull_token")
fi
[[ -s "$pull_token" ]] || { printf '%s\n' 'Pull token file is empty.' >&2; exit 1; }
chmod 600 -- "$pull_token"
./node_modules/.bin/wrangler secret put PULL_TOKEN < "$pull_token"
./node_modules/.bin/wrangler deploy > "$state_dir/deploy.log"
worker_url="$(node --input-type=module - "$state_dir/deploy.log" <<'JS'
import { readFileSync } from 'node:fs';
const urls = readFileSync(process.argv[2], 'utf8').match(/https:\/\/[a-z0-9.-]+\.workers\.dev/g);
if (!urls?.length) { console.error('Worker URL missing from deployment result.'); process.exit(1); }
process.stdout.write(urls[0]);
JS
)"
ssh fixtures-vm 'sudo install -m 600 -o fixtures -g fixtures /dev/stdin /etc/fixture-reports.token' < "$pull_token"
printf 'FIXTURE_REPORTS_URL=%s\n' "$worker_url" | ssh fixtures-vm 'sudo install -m 600 -o fixtures -g fixtures /dev/stdin /etc/fixture-reports.env'
ssh fixtures-vm 'sudo systemctl enable --now fixture-reports-pull.timer'
printf '%s\n' 'Report endpoint deployed.'
