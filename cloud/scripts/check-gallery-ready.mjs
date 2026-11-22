#!/usr/bin/env node
import { readFileSync } from 'node:fs';
import { pathToFileURL } from 'node:url';
import { renderPath, designPictures } from '../src/scoreboard.js';

// Accept one live project snapshot or an array of {kind, key, title, snapshot}.
// Check every project model, regardless of status; fixtures and private pairs
// must not be used to satisfy the headline-picture gate.
// A model also counts as covered when the publisher's designs index (/scoreboard/designs/index.json) has its picture.
export function missingRenders(input, designs = {}) {
  const projects = Array.isArray(input) ? input.filter(p => p.kind === 'project') : [{kind:'project', snapshot:input}];
  if (!projects.length) throw Error('No project snapshots supplied');
  return projects.flatMap(p => {
    const title = p.title || p.key || 'Project';
    if (!Array.isArray(p.snapshot?.models) || !p.snapshot.models.length) throw Error(`${title}: no model snapshot supplied`);
    return p.snapshot.models.flatMap(m => {
      if (typeof m.name !== 'string' || !m.name) throw Error(`${title}: unnamed model`);
      if (designPictures(designs, {kind:'project', key:p.key}, m).sc) return [];
      return typeof m.render === 'string' && /^designs\/[A-Za-z0-9._ -]+\/[A-Za-z0-9._ -]+\.png$/.test(m.render) && renderPath(m.render)
        ? [] : [`${title} · ${m.name}`];
    });
  });
}
if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) {
  try {
    if (process.argv.length !== 3 && process.argv.length !== 4) throw Error('Usage: node cloud/scripts/check-gallery-ready.mjs <live-snapshot.json|-> [designs-index.json]');
    const designs = process.argv[3] ? JSON.parse(readFileSync(process.argv[3], 'utf8')) : {};
    const missing = missingRenders(JSON.parse(readFileSync(process.argv[2] === '-' ? 0 : process.argv[2], 'utf8')), designs);
    if (missing.length) {
      console.error(`Gallery is not ready. Project cards without a render:\n${missing.map(name => `- ${name}`).join('\n')}`);
      process.exitCode = 1;
    } else console.log('Gallery ready: every project card has a render.');
  } catch (error) {
    console.error(error.message);
    process.exitCode = 1;
  }
}
