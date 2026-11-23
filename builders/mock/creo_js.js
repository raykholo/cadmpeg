// A recording stand-in for the Creo.JS calls build_creo.html makes, so its parent logic runs under Node.
// Usage: node creo_js.js <build_creo.html> <scenario.json>   prints {"result": ..., "calls": [...], "files": {...}}
// Scenario: {"options": {...runBuilder options}, "hand": {"p01a.prt": {"dims": [20, 30, 10]}}, "recipes": "<js source>"}
// A model is a block centred on X and Y, standing on z = 0: its first three dimension values are x, y and z.
'use strict';
const fs = require('fs');
const vm = require('vm');
const [page, scenarioPath] = process.argv.slice(2);
const scenario = JSON.parse(fs.readFileSync(scenarioPath, 'utf8'));
const html = fs.readFileSync(page, 'utf8');
const blocks = [...html.matchAll(/<script type="text\/creojs" id="[^"]+">([\s\S]*?)<\/script>/g)].map((m) => m[1]);
if (blocks.length !== 1) throw new Error('expected one inline creojs block, found ' + blocks.length);

const calls = [];
const written = {};
const seq = (items) => ({ Count: items.length, Item: (i) => items[i] });

function makeModel(name, dims, params) {
  const model = {
    FileName: name,
    dims: dims.map((v) => ({ DimValue: v })),
    params: Object.assign({ MODELED_BY: { Value: { s: 'someone' } } }, params || {}),
    ListItems(type) { calls.push(['ListItems', name, type]); return seq(this.dims); },
    Regenerate() { calls.push(['Regenerate', name]); },
    GetMassProperty() { const [x, y, z] = this.dims.map((d) => d.DimValue); return { Volume: x * y * z }; },
    get GeomOutline() {
      const [x, y, z] = this.dims.map((d) => d.DimValue);
      const p = (a) => seq(a);
      return seq([p([-x / 2, -y / 2, 0]), p([x / 2, y / 2, z])]);
    },
    GetParam(n) { return this.params[n] || null; },
    CreateParam(n, v) { this.params[n] = { Value: v }; return this.params[n]; },
    Save() { calls.push(['Save', name, JSON.stringify(this.params.MODELED_BY.Value)]); },
    ExportIntf3D(file, type) { calls.push(['ExportIntf3D', name, file, type]); },
    CopyAndRetrieve(newName) {
      calls.push(['CopyAndRetrieve', name, newName]);
      return makeModel(newName + (name.endsWith('.asm') ? '.asm' : '.prt'), this.dims.map((d) => d.DimValue));
    },
  };
  return model;
}

const session = {
  RetrieveModel(descr) {
    calls.push(['RetrieveModel', descr.name]);
    const hand = (scenario.hand || {})[descr.name];
    if (!hand) { const e = new Error('file not found'); e.name = 'pfcXToolkitNotFound'; throw e; }
    return makeModel(descr.name, hand.dims);
  },
  RunMacro(text) { calls.push(['RunMacro', text]); },
};

const context = {
  console,
  JSON, Math, Date, Error, Array, Object, String, Number,
  pfcGetCurrentSession: () => session,
  pfcModelDescriptor: { CreateFromFileName: (n) => ({ name: n }) },
  pfcModelItemType: { ITEM_DIMENSION: 'ITEM_DIMENSION' },
  pfcExportType: { EXPORT_STEP: 'EXPORT_STEP' },
  pfcCreateStringParamValue: (s) => ({ s }),
  pfcCreateDoubleParamValue: (d) => ({ d }),
  writeFileAsString: (n, t) => { written[n] = t; },
};
context.globalThis = context;
vm.createContext(context);
if (scenario.recipes) vm.runInContext(scenario.recipes, context);
vm.runInContext(blocks[0], context);
const result = JSON.parse(vm.runInContext('runBuilder(' + JSON.stringify(JSON.stringify(scenario.options || {})) + ')', context));
process.stdout.write(JSON.stringify({ result, calls, files: written }));
