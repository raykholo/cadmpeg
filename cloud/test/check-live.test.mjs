import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';

test('telemetry probes and before/after activation transitions', () => {
  // Load the real probe code without requiring Playwright or making HTTP requests.
  const result = spawnSync('python3', ['-c', `
import runpy, sys, types, urllib.error
from unittest.mock import patch
playwright = types.ModuleType('playwright')
sync = types.ModuleType('playwright.sync_api')
sync.sync_playwright = None
sys.modules['playwright'] = playwright
sys.modules['playwright.sync_api'] = sync
m = runpy.run_path('cloud/scripts/check-live.py')
def response(code):
    if code == 'unavailable':
        raise OSError('offline')
    raise urllib.error.HTTPError('https://example.invalid', code, '', {}, None)
for codes, active, valid in [
    ([404,404,404], False, True),
    ([405,404,404], False, True),
    ([400,405,401], True, True),
    ([400,404,401], False, False),
    ([500,500,500], False, False),
    (['unavailable']*3, False, False),
    ([200,200,200], False, False),
]:
    with patch('urllib.request.urlopen', side_effect=lambda *a, **kw: response(next(iterator))):
        iterator = iter(codes)
        got_active, errors = m['telemetry_probes']()
        assert got_active == active, codes
        assert (not errors) == valid, (codes, errors)
for before, after, valid in [(False,False,True),(False,True,True),(True,True,True),(True,False,False)]:
    assert (not m['telemetry_transition'](before, after)) == valid
`], { cwd: new URL('../../', import.meta.url), encoding: 'utf8', timeout: 10000 });
  assert.equal(result.status, 0, result.stderr || result.error?.message);
});

test('deploy guard runs before/deploy/after and reports failures', () => {
  const result = spawnSync('bash', ['cloud/scripts/check-live-run-test.sh'], {
    cwd: new URL('../../', import.meta.url), encoding: 'utf8', timeout: 15000,
  });
  assert.equal(result.status, 0, result.stdout + result.stderr);
});
