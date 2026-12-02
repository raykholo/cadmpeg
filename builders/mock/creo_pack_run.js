// Runs the zip maker of build_creo.html (CreoPack, from builders/gen/creo_pack.js) under Node for the tests.
// Usage: node creo_pack_run.js <build_creo.html> <job.json>; bytes go in and out as base64.
// Jobs: {"op": "pack", "rows": [...], "log": "...", "files": {name: b64}, "who": {...}, "label": "..."} -> {zip, rows, left, missing}
//       {"op": "leaks", "who": {...}, "data": b64} | {"op": "inflate", "data": b64, "at": 0} | {"op": "scrub", "who": {...}, "text": "..."}
//       {"op": "cleanStep", "data": b64, "name": "p01a.step"} | {"op": "patterns"}
'use strict';
const fs = require('fs');
const vm = require('vm');
const [page, jobPath] = process.argv.slice(2);
const job = JSON.parse(fs.readFileSync(jobPath, 'utf8'));
const html = fs.readFileSync(page, 'utf8');
const block = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].map((m) => m[1]).filter((b) => b.includes('var CreoPack ='));
if (block.length !== 1) throw new Error('expected one CreoPack block, found ' + block.length);
const context = { TextDecoder, TextEncoder, Uint8Array, Uint16Array, Uint32Array, DataView, Date, JSON, Math, String, Object, Array,
                  RegExp, Error, parseInt };
vm.createContext(context);
vm.runInContext(block[0] + '\nthis.CreoPack = CreoPack;', context);
const P = context.CreoPack;
const bytes = (b64) => new Uint8Array(Buffer.from(b64, 'base64'));
const b64 = (u8) => Buffer.from(u8).toString('base64');
let out;
if (job.op === 'pack') {
  const files = Object.fromEntries(Object.entries(job.files).map(([k, v]) => [k, bytes(v)]));
  const r = P.pack(job.rows, job.log, files, job.who, job.label);
  out = { zip: b64(r.zip), rows: r.rows, left: r.left, missing: r.missing };
} else if (job.op === 'leaks') out = new P.Privacy(job.who).leaks(bytes(job.data));
else if (job.op === 'inflate') { const r = P.inflate(bytes(job.data), job.at || 0); out = r ? b64(r) : null; }
else if (job.op === 'scrub') out = new P.Privacy(job.who).scrub(job.text);
else if (job.op === 'personal') out = new P.Privacy(job.who).personal(job.text);
else if (job.op === 'cleanStep') out = Buffer.from(P.cleanStep(bytes(job.data), job.name)).toString('latin1');
else if (job.op === 'patterns') out = P.patterns;
else throw new Error('unknown op ' + job.op);
process.stdout.write(JSON.stringify(out));
