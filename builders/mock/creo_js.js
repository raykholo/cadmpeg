// A recording stand-in for the Creo.JS calls build_creo.html makes, so its parent logic runs under Node.
// Usage: node creo_js.js <build_creo.html> <scenario.json>   prints {"result": ..., "calls": [...], "files": {...}}
// Scenario: {"cwd": Creo's working directory (default C:\Users\Public\FixtureOut\creo-1\), "options": {...runBuilder options}, "hand": {"p01a.prt": {"dims": [20, 30, 10], "unit": "in"}}, "recipes": "<js source>",
//   "config": {config option: value} (template_solidpart defaults to a mm template that exists), "templates": {template path: "mm" | "in"}
//   (the templates that exist; a new part from any other throws), "convert": false (SetPrincipalUnits does nothing),
//   "save_fails" / "step_fails": the precheck part's save / STEP export throws, "tick": ms Date.now() moves per call,
//   "env": {USERNAME: ...} (process.env as Creo.JS would show it)}
// A model is a block centred on X and Y, standing on z = 0: its first three dimension values are x, y and z.
// An assembly is {"components": [{"model": "p01a.prt", "dims": [20, 30, 10], "t": [x, y, z], "R": 3x3 (default
// identity), "suppressed": false} or {"model": "sub.asm", "t": ..., "R": ..., "components": [...]}]}.
'use strict';
const fs = require('fs');
const vm = require('vm');
const [page, scenarioPath] = process.argv.slice(2);
const scenario = JSON.parse(fs.readFileSync(scenarioPath, 'utf8'));
const html = fs.readFileSync(page, 'utf8');
const blocks = [...html.matchAll(/<script type="text\/creojs" id="[^"]+">([\s\S]*?)<\/script>/g)].map((m) => m[1]);
if (blocks.length !== 1) throw new Error('expected one inline creojs block, found ' + blocks.length);

const calls = [];
const MM_PART = '$PRO_DIRECTORY\\templates\\mmns_part_solid_abs.prt';
const MM_ASM = '$PRO_DIRECTORY\\templates\\mmns_asm_design_abs.asm';
const config = Object.assign({ template_solidpart: MM_PART, template_designasm: MM_ASM }, scenario.config || {});
const templates = scenario.templates || { [MM_PART]: 'mm', [MM_ASM]: 'mm' };
let clock = 1767000000000;
const MockDate = class extends Date { static now() { clock += scenario.tick || 0; return clock; } };
const written = {};
const seq = (items) => ({ Count: items.length, Item: (i) => items[i] });

const I3 = [[1, 0, 0], [0, 1, 0], [0, 0, 1]];
const mul = (R, v) => R.map((row) => row[0] * v[0] + row[1] * v[1] + row[2] * v[2]);
const mulR = (A, B) => A.map((row) => [0, 1, 2].map((j) => row[0] * B[0][j] + row[1] * B[1][j] + row[2] * B[2][j]));
const add = (a, b) => a.map((v, i) => v + b[i]);
const vec = (xyz) => { const v = xyz.slice(); return { Set: (i, x) => { v[i] = x; }, Item: (i) => v[i], v }; };
const triple = (xs) => ({ Item: (i) => xs[i] });

// Components of an assembly as features: Id is the 1-based position, ModelDescr names the file.
function componentFeatures(asm) {
  return (asm.spec.components || []).map((c, i) => ({
    Id: i + 1,
    Status: c.suppressed ? 'FEAT_SUPPRESSED' : 'FEAT_ACTIVE',
    ModelDescr: { InstanceName: c.model.replace(/\.(prt|asm)$/, '').toUpperCase(), Type: c.model.endsWith('.asm') ? 'MDL_ASSEMBLY' : 'MDL_PART', spec: c },
  }));
}
// The transform from a component path's leaf to the root: world = R * local + t.
function pathTransform(root, ids) {
  let R = I3, t = [0, 0, 0], spec = root.spec;
  for (const id of ids) {
    const c = spec.components[id - 1];
    t = add(mul(R, c.t || [0, 0, 0]), t);
    R = mulR(R, c.R || I3);
    spec = c;
  }
  return {
    TransformPoint: (p) => triple(add(mul(R, [p.Item(0), p.Item(1), p.Item(2)]), t)),
    TransformVector: (p) => triple(mul(R, [p.Item(0), p.Item(1), p.Item(2)])),
  };
}
// Exact box of every active leaf block of an assembly spec, in its frame.
function assemblyBox(spec, R = I3, t = [0, 0, 0]) {
  let lo = [Infinity, Infinity, Infinity], hi = [-Infinity, -Infinity, -Infinity];
  for (const c of spec.components || []) {
    if (c.suppressed) continue;
    const Rc = mulR(R, c.R || I3), tc = add(mul(R, c.t || [0, 0, 0]), t);
    let boxes = [];
    if (c.components) boxes = [assemblyBox(c, Rc, tc)];
    else {
      const [x, y, z] = c.dims;
      for (const cx of [-x / 2, x / 2]) for (const cy of [-y / 2, y / 2]) for (const cz of [0, z]) { const w = add(mul(Rc, [cx, cy, cz]), tc); boxes.push([w, w]); }
    }
    for (const [a, b] of boxes) for (let k = 0; k < 3; k++) { lo[k] = Math.min(lo[k], a[k]); hi[k] = Math.max(hi[k], b[k]); }
  }
  return [lo, hi];
}

function makeModel(name, dims, params, spec, unit) {
  const model = {
    FileName: name,
    unit: unit || 'mm',
    GetPrincipalUnits() { const u = this.unit; return { GetUnit: (type) => ({ Name: type === 'UNIT_LENGTH' ? u : '?' }) }; },
    ListUnitSystems() { return seq([{ Name: 'inch lbm Second (IPS)' }, { Name: 'millimeter Newton Second (mmNs)' }]); },
    SetPrincipalUnits(system, options) {
      calls.push(['SetPrincipalUnits', name, system.Name, options.how]);
      if (scenario.convert !== false && /mmNs/.test(system.Name)) this.unit = 'mm';
    },
    Delete() { calls.push(['Delete', name]); },
    Erase() { calls.push(['Erase', name]); },
    dims: dims.map((v) => ({ DimValue: v })),
    params: Object.assign({ MODELED_BY: { Value: { s: 'someone' } } }, params || {}),
    ListItems(type) { calls.push(['ListItems', name, type]); return seq(this.dims); },
    Regenerate() { calls.push(['Regenerate', name]); },
    GetMassProperty() { const [x, y, z] = this.dims.map((d) => d.DimValue); return { Volume: x * y * z }; },
    spec,
    ListFeaturesByType(visibleOnly, type) { calls.push(['ListFeaturesByType', name, type]); return seq(type === 'FEATTYPE_COMPONENT' && spec ? componentFeatures(this) : []); },
    get GeomOutline() {
      if (spec) return seq(assemblyBox(spec).map(triple));
      const [x, y, z] = this.dims.map((d) => d.DimValue);
      const p = (a) => seq(a);
      return seq([p([-x / 2, -y / 2, 0]), p([x / 2, y / 2, z])]);
    },
    GetParam(n) { return this.params[n] || null; },
    ListParams() {
      const holder = this.params;
      return seq(Object.keys(holder).map((k) => ({
        Name: k,
        get Value() { const v = holder[k].Value; return Object.assign({ StringValue: v.s }, v); },
        set Value(v) { holder[k].Value = v; },
      })));
    },
    CreateParam(n, v) { this.params[n] = { Value: v }; return this.params[n]; },
    Save() {
      if (name.startsWith('fixture_precheck') && scenario.save_fails) throw new Error('cannot write C:\\Users\\bob\\x');
      calls.push(['Save', name, JSON.stringify(this.params.MODELED_BY.Value)]);
      calls.push(['Params', name, Object.fromEntries(Object.entries(this.params).map(([k, p]) => [k, p.Value.s]))]);
    },
    ExportIntf3D(file, type) {
      if (name.startsWith('fixture_precheck') && scenario.step_fails) throw new Error('export not licensed');
      calls.push(['ExportIntf3D', name, file, type]);
    },
    CopyAndRetrieve(newName) {
      calls.push(['CopyAndRetrieve', name, newName]);
      return makeModel(newName + (name.endsWith('.asm') ? '.asm' : '.prt'), this.dims.map((d) => d.DimValue), null, spec, this.unit);
    },
  };
  return model;
}

const session = {
  RetrieveModel(descr) {
    calls.push(['RetrieveModel', descr.name]);
    const hand = (scenario.hand || {})[descr.name];
    if (!hand) { const e = new Error('file not found'); e.name = 'pfcXToolkitNotFound'; throw e; }
    const params = Object.fromEntries(Object.entries(hand.params || {}).map(([k, v]) => [k, { Value: { s: v } }]));
    return makeModel(descr.name, hand.dims || [], params, hand.components ? hand : null, hand.unit);
  },
  CreatePart(n) { return session.create(n, '.prt', 'template_solidpart'); },
  CreateAssembly(n) { return session.create(n, '.asm', 'template_designasm'); },
  create(n, ext, option) {
    const template = config[option];
    calls.push(['Create' + (ext === '.prt' ? 'Part' : 'Assembly'), n, template]);
    if (!(template in templates)) { const e = new Error('template not found'); e.name = 'pfcXToolkitError'; throw e; }
    return makeModel(n + ext, [0, 0, 0], null, null, templates[template]);
  },
  GetConfigOption(o) { return config[o] === undefined ? '' : config[o]; },
  SetConfigOption(o, v) { calls.push(['SetConfigOption', o, v]); config[o] = v; },
  GetModelFromDescr(descr) { return makeModel(descr.InstanceName.toLowerCase() + '.asm', [], null, descr.spec); },
  RunMacro(text) { calls.push(['RunMacro', text]); },
  GetCurrentDirectory() { return scenario.cwd || 'C:\\Users\\Public\\FixtureOut\\creo-1\\'; },
};

const context = {
  console,
  JSON, Math, Date: MockDate, Error, Array, Object, String, Number,
  process: { env: scenario.env || {} },
  pfcUnitType: { UNIT_LENGTH: 'UNIT_LENGTH' },
  pfcUnitDimensionConversion: { UNITCONVERT_SAME_DIMS: 'SAME_DIMS' },
  pfcUnitConversionOptions: { Create: (how) => ({ how }) },
  pfcGetCurrentSession: () => session,
  pfcModelDescriptor: { CreateFromFileName: (n) => ({ name: n }) },
  pfcModelItemType: { ITEM_DIMENSION: 'ITEM_DIMENSION' },
  pfcExportType: { EXPORT_STEP: 'EXPORT_STEP' },
  pfcFeatureType: { FEATTYPE_COMPONENT: 'FEATTYPE_COMPONENT' },
  pfcFeatureStatus: { FEAT_ACTIVE: 'FEAT_ACTIVE', FEAT_SUPPRESSED: 'FEAT_SUPPRESSED' },
  pfcModelType: { MDL_ASSEMBLY: 'MDL_ASSEMBLY', MDL_PART: 'MDL_PART' },
  MpfcAssembly: { CreateComponentPath: (root, ids) => ({ GetTransform: () => pathTransform(root, ids.items) }) },
  pfcCreate: (cls) => {
    if (cls === 'intseq') { const items = []; return { items, Append: (v) => items.push(v) }; }
    if (cls === 'pfcPoint3D' || cls === 'pfcVector3D') return vec([0, 0, 0]);
    throw new Error('mock pfcCreate: ' + cls);
  },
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
