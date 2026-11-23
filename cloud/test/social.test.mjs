import { test } from 'node:test';
import assert from 'node:assert/strict';
import { renderHome, renderFixtures, renderShowcase } from '../src/pages.js';
import { socialTags, CARD_IMAGE } from '../src/social.js';

const need = ['og:title', 'og:description', 'og:url', 'og:image', 'og:image:width', 'og:image:height', 'og:image:alt', 'twitter:title', 'twitter:description', 'twitter:image'];
function tags(html) {
  const out = {};
  for (const m of html.matchAll(/<meta (?:property|name)="([^"]+)" content="([^"]*)">/g)) out[m[1]] = m[2];
  return out;
}

test('every progress page carries a social card with absolute URLs and its own title', () => {
  const titles = new Set();
  for (const html of [renderHome([], '', {}, {}, []), renderShowcase([], '', {}, []), renderFixtures({}, {}, '')]) {
    const t = tags(html);
    for (const k of need) assert.ok(t[k], k);
    assert.equal(t['og:type'], 'website');
    assert.equal(t['twitter:card'], 'summary_large_image');
    assert.equal(t['og:image:width'], '1200');
    assert.equal(t['og:image:height'], '630');
    for (const k of ['og:url', 'og:image', 'twitter:image']) assert.match(t[k], /^https:\/\/progress\.dutchmancad\.xyz\//);
    assert.equal(t['og:image'], CARD_IMAGE);
    titles.add(t['og:title']);
  }
  assert.equal(titles.size, 3);
});

test('social tags escape their text', () => {
  const t = socialTags({ title: 'A "b" <c>', description: 'x & y', path: '/d/z' });
  assert.ok(!t.includes('<c>'));
  assert.ok(t.includes('A &quot;b&quot; &lt;c&gt;') && t.includes('x &amp; y'));
});
