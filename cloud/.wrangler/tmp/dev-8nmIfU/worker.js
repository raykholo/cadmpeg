var __defProp = Object.defineProperty;
var __name = (target, value) => __defProp(target, "name", { value, configurable: true });

// worker.js
var ORIGIN = "https://fixtures.tailb5574c.ts.net";
var worker_default = {
  async fetch(req, options = {}) {
    const u = new URL(req.url);
    const target = ORIGIN + u.pathname + u.search;
    const headers = new Headers(req.headers);
    headers.set("X-Forwarded-Host", u.host);
    headers.set("X-Forwarded-Proto", "https");
    const init = { ...options.cacheTtl ? { cf: { cacheTtl: options.cacheTtl, cacheEverything: true } } : {}, method: req.method, headers, redirect: "manual" };
    if (!["GET", "HEAD"].includes(req.method)) init.body = req.body;
    const res = await fetch(target, init);
    const out = new Response(res.body, res);
    const loc = out.headers.get("Location");
    if (loc && loc.startsWith(ORIGIN)) out.headers.set("Location", loc.replace(ORIGIN, "https://" + u.host));
    return out;
  }
};

// src/scoreboard.js
async function publicScoreboard() {
  try {
    const response = await worker_default.fetch(new Request("https://progress.dutchmancad.xyz/scoreboard/score.json"), { cacheTtl: 60 });
    if (!response.ok) return { rows: [], unavailable: true };
    const score = await response.json();
    if (!Array.isArray(score.rows)) return { rows: [], unavailable: true };
    return score;
  } catch {
    return { rows: [], unavailable: true };
  }
}
__name(publicScoreboard, "publicScoreboard");
async function publicDesigns() {
  try {
    const response = await worker_default.fetch(new Request("https://progress.dutchmancad.xyz/scoreboard/designs/index.json"), { cacheTtl: 60 });
    if (!response.ok) return {};
    const index = await response.json();
    return index && typeof index === "object" && !Array.isArray(index) ? index : {};
  } catch {
    return {};
  }
}
__name(publicDesigns, "publicDesigns");
var designPath = /* @__PURE__ */ __name((path) => typeof path === "string" && /^[A-Za-z0-9._ -]+(?:\/[A-Za-z0-9._ -]+)?\.png$/.test(path) && !path.split("/").includes("..") ? `/scoreboard/designs/${path.split("/").map(encodeURIComponent).join("/")}` : null, "designPath");
var own = /* @__PURE__ */ __name((o, k) => o && typeof o === "object" && Object.prototype.hasOwnProperty.call(o, k) ? o[k] : void 0, "own");
function designPictures(designs, reg, model) {
  const entry = reg.kind === "project" ? own(own(own(own(designs, "projects"), reg.key), "models"), model?.name) : reg.kind === "pair" && reg.public === 1 ? own(own(designs, "pairs"), reg.key) : void 0;
  const project = reg.kind === "project" ? own(own(designs, "projects"), reg.key) : void 0;
  const credit2 = typeof project?.credit === "string" && project.credit.length <= 300 ? project.credit : null;
  const creditUrl = typeof project?.credit_url === "string" && /^https:\/\/github\.com\/[A-Za-z0-9._\/-]+$/.test(project.credit_url) ? project.credit_url : null;
  const kd = entry?.known_difference;
  const known = kd && typeof kd.title === "string" && kd.title.length <= 120 && typeof kd.url === "string" && /^https:\/\/github\.com\/[A-Za-z0-9._-]+\/[A-Za-z0-9._-]+\/(issues|pull)\/\d+$/.test(kd.url) ? { title: kd.title, url: kd.url } : null;
  return { sc: designPath(entry?.sc), original: designPath(entry?.original), credit: credit2, creditUrl, known };
}
__name(designPictures, "designPictures");
var renderPath = /* @__PURE__ */ __name((path) => typeof path === "string" && /^(?:img|designs)\/[A-Za-z0-9._ /-]+\.png$/.test(path) && !path.split("/").includes("..") ? `/scoreboard/${path}` : null, "renderPath");
var rank = /* @__PURE__ */ __name((r) => /✅|complete|full/i.test(r.status) ? 3 : /partial/i.test(r.status) ? 2 : /geometry/i.test(r.status) ? 1 : 0, "rank");
function fixtureCards(score = {}) {
  const groups = /* @__PURE__ */ new Map();
  const recipes = new Map((Array.isArray(score.recipes) ? score.recipes : []).map((r) => [r.id, r.family]));
  for (const row of score.rows ?? []) {
    if (typeof row.recipe !== "string" || typeof row.program !== "string" || typeof row.status !== "string") continue;
    const family = recipes.get(row.recipe) || row.recipe.match(/^[A-Za-z]+\d+/)?.[0] || row.recipe;
    const key2 = JSON.stringify([family, row.program]);
    if (!groups.has(key2)) groups.set(key2, { family, program: row.program, rows: [] });
    groups.get(key2).rows.push(row);
  }
  return [...groups.values()].map(({ family, program, rows: rows2 }) => {
    const ranked = [...rows2].sort((a, b) => rank(b) - rank(a) || Number(b.matches === true) - Number(a.matches === true) || (b.total ? b.rebuilt / b.total : 0) - (a.total ? a.rebuilt / a.total : 0) || a.recipe.localeCompare(b.recipe));
    const best = ranked[0];
    const statuses = /* @__PURE__ */ new Map();
    for (const r of rows2) statuses.set(r.status, (statuses.get(r.status) || 0) + 1);
    const statusText = [...statuses].map(([s, n]) => `${n} \xD7 ${s}`).join(" \xB7 ");
    return {
      fixture: true,
      family,
      program,
      rows: rows2,
      best,
      title: `${family} \xB7 ${program}`,
      render: ranked.map((r) => renderPath(r.thumb)).find(Boolean) ?? ranked.map((r) => renderPath(r.render)).find(Boolean) ?? null,
      full: ranked.map((r) => renderPath(r.render)).find(Boolean) ?? null,
      url: `/d/fixture/${encodeURIComponent(program)}/${encodeURIComponent(family)}`,
      status: statuses.size === 1 ? `fixture:${best.status}` : "fixture:mixed",
      statusText,
      snapshot: { dutchman: score.dutchman, measured_at: score.generated_at },
      history: [],
      reg: { kind: "fixture" },
      n: best.rebuilt,
      total: best.total
    };
  });
}
__name(fixtureCards, "fixtureCards");

// src/validation.js
var bytes = /* @__PURE__ */ __name((s) => new TextEncoder().encode(s).length, "bytes");
function bounded(v, p = "snapshot") {
  if (typeof v === "string" && (bytes(v) > 2048 || /[\x00-\x1f\x7f-\x9f]/u.test(v)))
    throw Error(
      `${p}: string exceeds 2048 bytes or contains control characters`
    );
  if (v && typeof v === "object") {
    if (Object.keys(v).length > 5e3) throw Error(`${p}: exceeds 5000 entries`);
    for (const [k, x] of Object.entries(v)) {
      if (bytes(k) > 256) throw Error(`${p}: key exceeds 256 bytes`);
      bounded(x, `${p}.${k}`);
    }
  }
}
__name(bounded, "bounded");
function obj(v, p, fields, optional = []) {
  if (!v || typeof v !== "object" || Array.isArray(v))
    throw Error(`${p}: expected object`);
  for (const k of Object.keys(v))
    if (!fields.includes(k)) throw Error(`${p}.${k}: unknown field`);
  for (const k of fields)
    if (!(k in v) && !optional.includes(k)) throw Error(`${p}.${k}: required`);
}
__name(obj, "obj");
function type(v, p, t) {
  if (typeof v !== t) throw Error(`${p}: expected ${t}`);
}
__name(type, "type");
function str(v, p, nonempty = false) {
  type(v, p, "string");
  if (nonempty && !v) throw Error(`${p}: empty`);
}
__name(str, "str");
function num(v, p) {
  if (!Number.isInteger(v) || v < 0 || v > 4294967295)
    throw Error(`${p}: expected u32`);
}
__name(num, "num");
function list(v, p) {
  if (!Array.isArray(v)) throw Error(`${p}: expected list`);
}
__name(list, "list");
function choice(v, p, choices) {
  if (!choices.includes(v)) throw Error(`${p}: unsupported value`);
}
__name(choice, "choice");
function iso(v, p) {
  str(v, p);
  const m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,9})?(?:Z|[+-](\d{2}):(\d{2}))$/.exec(
    v
  );
  if (!m || +m[1] < 1 || +m[2] < 1 || +m[2] > 12 || +m[3] < 1 || +m[3] > new Date(Date.UTC(+m[1], +m[2], 0)).getUTCDate() || +m[4] > 23 || +m[5] > 59 || +m[6] > 59 || +(m[7] || 0) > 23 || +(m[8] || 0) > 59)
    throw Error(`${p}: invalid ISO time`);
}
__name(iso, "iso");
function counts(v, p, fields, total = "total") {
  for (const k of fields) {
    num(v[k], `${p}.${k}`);
    if (k !== total && v[k] > v[total])
      throw Error(`${p}.${k}: exceeds ${total}`);
  }
}
__name(counts, "counts");
function features(v, p, unique = true) {
  list(v, p);
  const seen = /* @__PURE__ */ new Set();
  v.forEach((f, i) => {
    const q = `${p}[${i}]`;
    obj(f, q, ["ordinal", "name", "kind", "status", "reason", "loss_codes"]);
    num(f.ordinal, `${q}.ordinal`);
    if (unique && seen.has(f.ordinal)) throw Error(`${q}.ordinal: duplicated`);
    seen.add(f.ordinal);
    str(f.name, `${q}.name`, true);
    str(f.kind, `${q}.kind`, true);
    str(f.reason, `${q}.reason`);
    choice(f.status, `${q}.status`, ["rebuilt", "geometry", "blocked"]);
    if (f.status === "rebuilt" && f.reason)
      throw Error(`${q}.reason: must be empty for rebuilt`);
    list(f.loss_codes, `${q}.loss_codes`);
    if (f.loss_codes.length > 64)
      throw Error(`${q}.loss_codes: exceeds 64 entries`);
    f.loss_codes.forEach((x) => str(x, `${q}.loss_codes`));
  });
}
__name(features, "features");
function validateSnapshot(kind, s) {
  if (bytes(JSON.stringify(s)) > (kind === "pair" ? 2 : 8) * 1024 * 1024)
    throw Error("snapshot: exceeds size limit");
  bounded(s);
  if (kind === "pair") {
    obj(s, "snapshot", [
      "schema",
      "submission",
      "sha256",
      "measured_at",
      "trigger",
      "dutchman",
      "solidcraft",
      "steps",
      "features",
      "losses"
    ]);
    choice(s.schema, "schema", ["dutchman.submission-progress/1"]);
    if (!Number.isSafeInteger(s.submission) || s.submission <= 0)
      throw Error("submission: expected positive integer");
    if (typeof s.sha256 !== "string" || !/^[a-f\d]{64}$/i.test(s.sha256))
      throw Error("sha256: expected 64 hexadecimal characters");
    choice(s.trigger, "trigger", ["nightly", "main-merge", "release", "rc"]);
    obj(s.dutchman, "dutchman", ["version", "commit", "released"]);
    str(s.dutchman.version, "dutchman.version", true);
    str(s.dutchman.commit, "dutchman.commit", true);
    type(s.dutchman.released, "dutchman.released", "boolean");
    obj(
      s.steps,
      "steps",
      ["opens", "converts", "step_match", "placements", "history"],
      ["placements"]
    );
    obj(s.steps.opens, "steps.opens", ["ok"]);
    type(s.steps.opens.ok, "steps.opens.ok", "boolean");
    obj(s.steps.converts, "steps.converts", ["ok", "mode"]);
    type(s.steps.converts.ok, "steps.converts.ok", "boolean");
    choice(s.steps.converts.mode, "steps.converts.mode", [
      "partial_history",
      "full_history",
      "geometry_only",
      "failed"
    ]);
    obj(s.steps.step_match, "steps.step_match", ["status", "has_step"]);
    type(s.steps.step_match.has_step, "steps.step_match.has_step", "boolean");
    choice(s.steps.step_match.status, "steps.step_match.status", [
      "verified",
      "partial",
      "mismatch",
      "not_checked"
    ]);
    if (s.steps.placements != null) {
      obj(s.steps.placements, "steps.placements", [
        "placed",
        "total",
        "assumed"
      ]);
      counts(s.steps.placements, "steps.placements", [
        "placed",
        "total",
        "assumed"
      ]);
    }
    if (s.steps.placements && s.steps.placements.assumed > s.steps.placements.placed)
      throw Error("steps.placements.assumed: exceeds placed");
    obj(s.steps.history, "steps.history", ["mapped", "rebuilt", "total"]);
    counts(s.steps.history, "steps.history", ["mapped", "rebuilt", "total"]);
    features(s.features, "features");
    list(s.losses, "losses");
    s.losses.forEach((l, i) => {
      obj(l, `losses[${i}]`, ["code", "count"]);
      str(l.code, `losses[${i}].code`);
      num(l.count, `losses[${i}].count`);
    });
  } else {
    obj(s, "snapshot", [
      "schema",
      "measured_at",
      "solidcraft",
      "variants",
      "models",
      "dutchman",
      "project"
    ], ["dutchman", "project"]);
    if ("project" in s && (typeof s.project !== "string" || !/^[A-Za-z0-9._-]{1,60}$/.test(s.project)))
      throw Error("project: a short name (letters, digits, . _ -)");
    if ("dutchman" in s) {
      obj(s.dutchman, "dutchman", ["version", "commit"]);
      str(s.dutchman.version, "dutchman.version", true);
      str(s.dutchman.commit, "dutchman.commit", true);
    }
    choice(s.schema, "schema", ["dutchman.railcore-progress/1"]);
    obj(s.variants, "variants", ["main", "stacked"], ["stacked"]);
    obj(s.variants.main, "variants.main", ["commit", "cadmpeg"]);
    str(s.variants.main.commit, "variants.main.commit");
    str(s.variants.main.cadmpeg, "variants.main.cadmpeg");
    if (s.variants.stacked) {
      obj(s.variants.stacked, "variants.stacked", [
        "description",
        "cadmpeg_branch",
        "dutchman_prs"
      ]);
      str(s.variants.stacked.description, "variants.stacked.description");
      str(s.variants.stacked.cadmpeg_branch, "variants.stacked.cadmpeg_branch");
      list(s.variants.stacked.dutchman_prs, "variants.stacked.dutchman_prs");
      s.variants.stacked.dutchman_prs.forEach(
        (x) => github(x, "variants.stacked.dutchman_prs")
      );
    }
    list(s.models, "models");
    const names = /* @__PURE__ */ new Set();
    s.models.forEach((m, i) => {
      const p = `models[${i}]`;
      obj(m, p, ["name", "variants", "render"], ["render"]);
      if ("render" in m) {
        str(m.render, `${p}.render`, true);
        if (!/^designs\/[A-Za-z0-9._ -]+\/[A-Za-z0-9._ -]+\.png$/.test(m.render)) throw Error(`${p}.render: invalid render path`);
      }
      str(m.name, `${p}.name`, true);
      if (names.has(m.name)) throw Error(`${p}.name: duplicated`);
      names.add(m.name);
      obj(m.variants, `${p}.variants`, ["main", "stacked"], ["stacked"]);
      for (const [k, v] of Object.entries(m.variants)) {
        const q = `${p}.variants.${k}`;
        const extra = ["placed", "placements", "parts_with_history", "parts_total", "headline", "note", "bodies_visible_ok", "bodies_visible", "failed_features", "unplaced"];
        obj(
          v,
          q,
          ["mapped", "total", "rebuilt", "bodies_ok", "bodies_total", "features", "blockers", ...extra],
          extra
        );
        counts(v, q, ["mapped", "total", "rebuilt"]);
        if ("failed_features" in v) num(v.failed_features, `${q}.failed_features`);
        if ("unplaced" in v) {
          num(v.unplaced, `${q}.unplaced`);
          if ("placements" in v && v.unplaced > v.placements) throw Error(`${q}.unplaced: more than placements`);
        }
        for (const [a, b] of [["placed", "placements"], ["parts_with_history", "parts_total"], ["bodies_visible_ok", "bodies_visible"]]) {
          if (a in v !== b in v) throw Error(`${q}.${a in v ? b : a}: required with ${a in v ? a : b}`);
          if (a in v) counts(v, q, [a, b], b);
        }
        if ("headline" in v) choice(v.headline, `${q}.headline`, ["history", "placements"]);
        if (v.headline === "placements" && !("placed" in v)) throw Error(`${q}.placed: required for headline placements`);
        if ("note" in v) {
          str(v.note, `${q}.note`, true);
          if (v.note.length > 300 || /[\n\r]/.test(v.note)) throw Error(`${q}.note: one line, at most 300 characters`);
        }
        if (v.bodies_ok !== null || v.bodies_total !== null)
          counts(v, q, ["bodies_ok", "bodies_total"], "bodies_total");
        features(v.features, `${q}.features`, false);
        list(v.blockers, `${q}.blockers`);
        v.blockers.forEach((b, j) => {
          const r = `${q}.blockers[${j}]`;
          obj(b, r, ["family", "count", "owner", "url"]);
          str(b.family, `${r}.family`, true);
          num(b.count, `${r}.count`);
          str(b.owner, `${r}.owner`);
          str(b.url, `${r}.url`);
          if (b.url) github(b.url, `${r}.url`);
        });
      }
    });
  }
  iso(s.measured_at, "measured_at");
  str(s.solidcraft, "solidcraft");
  return s;
}
__name(validateSnapshot, "validateSnapshot");
function github(v, p) {
  str(v, p);
  if (!/^https:\/\/github\.com\/[^\s\\]+$/.test(v))
    throw Error(`${p}: expected https://github.com/...`);
}
__name(github, "github");
function validateLinks(v) {
  bounded(v, "loss_links");
  if (!v || typeof v !== "object" || Array.isArray(v))
    throw Error("loss_links: expected object");
  for (const [k, l] of Object.entries(v)) {
    if (!k) throw Error("loss_links: empty code");
    obj(l, `loss_links.${k}`, ["title", "url"]);
    str(l.title, `loss_links.${k}.title`, true);
    github(l.url, `loss_links.${k}.url`);
  }
  return v;
}
__name(validateLinks, "validateLinks");
function publicSettings(form) {
  const text = /* @__PURE__ */ __name((key2, max) => {
    const value = form.get(key2) ?? "";
    if (typeof value !== "string") throw Error(`${key2}: expected text`);
    const clean = value.replace(/[\x00-\x1f\x7f-\x9f]/gu, "").trim();
    if ([...clean].length > max) throw Error(`${key2}: at most ${max} characters`);
    return clean;
  }, "text");
  const flag = /* @__PURE__ */ __name((key2) => {
    const value = form.get(key2);
    if (value !== null && value !== "on" && value !== "off")
      throw Error(`${key2}: expected on or off`);
    return value === "on";
  }, "flag");
  const result = {
    public: flag("public"),
    title: text("title", 60),
    show_name: flag("show_name"),
    name: text("name", 40)
  };
  if (result.public && !result.title) throw Error("title: required to show publicly");
  return result;
}
__name(publicSettings, "publicSettings");

// src/progress.js
var label = /* @__PURE__ */ __name((k) => {
  const s = k.replace(/[_-]/g, " ");
  return s.charAt(0).toUpperCase() + s.slice(1);
}, "label");
function grouped(old, features3, status) {
  const matches = /* @__PURE__ */ __name((f) => status === "mapped" ? f.status !== "blocked" : f.status === status, "matches");
  const before = /* @__PURE__ */ new Map();
  for (const f of old || [])
    if (matches(f)) {
      const key2 = `${f.ordinal}:${f.kind}:${status === "mapped" ? f.name : ""}`;
      before.set(key2, (before.get(key2) || 0) + 1);
    }
  const kinds = /* @__PURE__ */ new Map();
  for (const f of features3)
    if (matches(f)) {
      const key2 = `${f.ordinal}:${f.kind}:${status === "mapped" ? f.name : ""}`;
      if (before.get(key2)) before.set(key2, before.get(key2) - 1);
      else kinds.set(f.kind, (kinds.get(f.kind) || 0) + 1);
    }
  return [
    Array.from(kinds.values()).reduce((a, b) => a + b, 0),
    Array.from(kinds).sort(([a], [b]) => a.localeCompare(b)).map(([k, n]) => label(k) + (n > 1 ? ` \xD7${n}` : "")).join(", ")
  ];
}
__name(grouped, "grouped");
function placements(s) {
  const p = s?.steps.placements;
  return p ? { confirmed: p.placed - p.assumed, assumed: p.assumed, total: p.total } : null;
}
__name(placements, "placements");
function placementDone(s) {
  const p = placements(s);
  return !!p && p.confirmed === p.total && (p.assumed === 0 || s.steps.step_match.status === "verified");
}
__name(placementDone, "placementDone");
function changes(kind, old, s) {
  const count = /* @__PURE__ */ __name((n2, verb) => `${n2} ${n2 === 1 ? "feature" : "features"} ${n2 === 1 ? `${verb}s` : verb}`, "count");
  if (kind === "project")
    return s.models.flatMap((m) => {
      const o2 = old?.models.find((x) => x.name === m.name)?.variants.main;
      const v = m.variants.main;
      const [n2, k2] = grouped(o2?.features, v.features, "mapped");
      const delta = v.mapped - (o2?.mapped || 0);
      return !old ? [`Now: ${m.name}: ${v.mapped} of ${count(v.total, "map")}`] : delta > 0 ? [`${m.name}: ${delta} more ${count(delta, "map").replace(/^\d+ /, "")}${n2 ? ` (${k2})` : ""}`] : [];
    });
  const [n, k] = grouped(old?.features, s.features, "rebuilt");
  const out = [];
  if (n) out.push(`${old ? `${n} more` : "Now:"} ${old ? count(n, "rebuild").replace(/^\d+ /, "") : count(n, "rebuild")}: ${k}`);
  if (!old && !n && s.steps.history.total > 0)
    out.push(
      `Now: ${s.steps.history.rebuilt} of ${count(s.steps.history.total, "rebuild")}`
    );
  if (s.steps.opens.ok && !old?.steps.opens.ok)
    out.push("Now opens in Dutchman");
  if (s.steps.step_match.status === "verified" && old?.steps.step_match.status !== "verified")
    out.push("Shape now matches your STEP");
  const p = placements(s), o = placements(old);
  if (p?.total > 0 && placementDone(s) && !(placementDone(old) && o.total === p.total))
    out.push(`All ${p.total} parts confirmed in place`);
  if (s.dutchman.released && !(old?.dutchman.released && old.dutchman.version === s.dutchman.version))
    out.push(`Now in Dutchman ${s.dutchman.version}`);
  return out;
}
__name(changes, "changes");
var thresholds = /* @__PURE__ */ __name((n, total, ts) => ts.filter((t) => total > 0 && n * 100 >= total * t).map((t) => `history${t}`), "thresholds");
function milestones(kind, s) {
  if (!s) return kind === "pair" ? [] : {};
  if (kind === "project")
    return Object.fromEntries(
      s.models.map((m) => [
        m.name,
        thresholds(
          m.variants.main.mapped,
          m.variants.main.total,
          [50, 75, 90, 100]
        )
      ])
    );
  const out = [];
  if (s.steps.step_match.status === "verified") out.push("shape");
  if (placementDone(s)) out.push("placed");
  out.push(
    ...thresholds(
      s.steps.history.rebuilt,
      s.steps.history.total,
      [25, 50, 75, 100]
    )
  );
  if (s.dutchman.released) out.push("released");
  return out;
}
__name(milestones, "milestones");
function crossings(kind, old, s) {
  const before = milestones(kind, old), after = milestones(kind, s);
  if (kind === "pair")
    return after.filter((x) => !before.includes(x)).map((milestone) => ({
      milestone,
      text_numbers: {
        rebuilt: s.steps.history.rebuilt,
        total: s.steps.history.total,
        model: null
      }
    }));
  return s.models.flatMap(
    (m) => (old && !Object.hasOwn(before, m.name) ? [] : after[m.name] || []).filter(
      (x) => !(Object.hasOwn(before, m.name) ? before[m.name] : []).includes(x)
    ).map((milestone) => ({
      milestone,
      text_numbers: {
        mapped: m.variants.main.mapped,
        total: m.variants.main.total,
        model: m.name
      }
    }))
  );
}
__name(crossings, "crossings");
function card(reg, history2) {
  const s = history2.at(-1), old = history2.at(-2), kind = reg.kind;
  const common = {
    discord_user_id: reg.discord_user_id,
    url: `https://progress.dutchmancad.xyz/s/${reg.token}`,
    measured_at: s?.measured_at ?? null,
    milestones: milestones(kind, s),
    now: s ? changes(kind, null, s)[0] ?? null : null,
    latest_change: old ? changes(kind, old, s)[0] ?? null : null
  };
  if (kind === "project")
    return {
      ...common,
      slug: reg.key,
      title: reg.title,
      models: s?.models.map((m) => {
        const v = m.variants.main;
        const b = [...v.blockers].sort((a, b2) => b2.count - a.count)[0];
        return {
          name: m.name,
          mapped: v.mapped,
          total: v.total,
          rebuilt: v.rebuilt,
          bodies: [v.bodies_ok, v.bodies_total],
          stacked_mapped: m.variants.stacked?.mapped ?? null,
          top_blocker: b ? { family: b.family, url: b.url } : null,
          placed: "placed" in v ? [v.placed, v.placements] : null,
          parts_with_history: "parts_with_history" in v ? [v.parts_with_history, v.parts_total] : null,
          // null when the feed says nothing: a default would read as a claim.
          headline: v.headline ?? null,
          note: v.note ?? null
        };
      }) || []
    };
  return {
    ...common,
    pair: Number(reg.key),
    file: reg.file_name,
    has_step: !!reg.has_step,
    steps: s ? {
      received: true,
      opens: s.steps.opens.ok,
      step_match: s.steps.step_match.status,
      placements: placements(s),
      history: [s.steps.history.rebuilt, s.steps.history.total],
      released: s.dutchman.released ? s.dutchman.version : null
    } : { received: true }
  };
}
__name(card, "card");
function projectShape(model) {
  const v = model?.variants?.main;
  const measured = v?.bodies_visible_ok != null && v?.bodies_visible != null;
  const n = measured ? v.bodies_visible_ok : null;
  const total = measured ? v.bodies_visible : null;
  return {
    n,
    total,
    measured,
    verified: measured && total > 0 && n === total,
    // Never "not measured" when a number exists: fall back to all bodies (hidden ones included).
    text: measured ? `Shape: ${n} of ${total} visible bodies match the original within 0.1 mm` : v?.bodies_ok != null && v?.bodies_total > 0 ? `Shape: ${v.bodies_ok} of ${v.bodies_total} bodies match the original within 0.1 mm` : "Shape: not measured yet"
  };
}
__name(projectShape, "projectShape");
function galleryStatus(kind, s, model) {
  if (!s || kind === "project" && !model) return { status: "pending", statusText: "Not checked yet", n: 0, total: 0 };
  const v = model?.variants?.main;
  if (kind === "project") {
    const n2 = v?.rebuilt ?? 0, total2 = v?.total ?? 0;
    const shape = projectShape(model);
    const noResult = !v || v.bodies_total == null && !shape.measured && !n2 && !v.placed && !v.features?.length;
    const failed = noResult || v.bodies_total === 0 || v.failed_features > 0 || shape.measured && shape.n < shape.total;
    const status2 = failed ? "failing" : total2 > 0 && n2 === total2 ? "full" : shape.verified ? "shape" : n2 === 0 ? "geometry" : "unmeasured";
    return { status: status2, statusText: { full: "Full history", shape: "Shape verified, history partial", geometry: "Geometry only", unmeasured: "Shape not measured", failing: "Failing" }[status2], n: n2, total: total2 };
  }
  const n = s.steps.history.rebuilt;
  const total = s.steps.history.total;
  let status;
  if (kind === "pair" && (!s.steps.opens.ok || !s.steps.converts.ok || s.steps.converts.mode === "failed")) status = "failing";
  else if (kind === "pair" && s.steps.converts.mode === "geometry_only") status = "geometry";
  else if (total > 0 && n === total) status = "full";
  else if (kind === "pair" && n > 0) status = "partial";
  else status = "geometry";
  return { status, statusText: status === "partial" ? `Partial: ${n} of ${total} features` : { full: "Full history", shape: "Shape verified, history partial", geometry: "Geometry only", failing: "Failing" }[status], n, total };
}
__name(galleryStatus, "galleryStatus");

// src/showcase.js
var STATUS_WORDS = {
  full: "Full history",
  partial: "Partial history",
  geometry: "Geometry only",
  placed: "Parts placed",
  failing: "Failing",
  pending: "Not checked yet"
};
var KEY_STATUS = [
  ["full", "every feature came through as an editable feature."],
  ["partial", "some features came through editable; the rest is solid shape."],
  ["geometry", "the shape came through, with no editable features yet."],
  ["placed", "an assembly with every part where its designer put it; features not counted."],
  ["failing", "the conversion did not finish, or the shape does not match the original."]
];
var KEY_MEASURES = [
  ["Shape", "bodies that match the original within 0.1 mm."],
  ["Parts in place", "parts at the position the designer gave them."],
  ["Editable history", "features that came through as features you can edit."],
  ["Parts with history", "parts that have at least one editable feature."]
];
var fmt = /* @__PURE__ */ __name((n) => Number(n).toLocaleString("en-US"), "fmt");
var has = /* @__PURE__ */ __name((n, t) => Number.isFinite(n) && Number.isFinite(t) && t > 0, "has");
function modelMeasures(model) {
  const v = model?.variants?.main ?? {};
  const out = [];
  if (has(v.bodies_visible_ok, v.bodies_visible)) out.push(["Shape", `${fmt(v.bodies_visible_ok)} of ${fmt(v.bodies_visible)} visible bodies match the original within 0.1 mm`]);
  else if (has(v.bodies_ok, v.bodies_total)) out.push(["Shape", `${fmt(v.bodies_ok)} of ${fmt(v.bodies_total)} bodies match the original within 0.1 mm`]);
  if (has(v.placed, v.placements)) out.push(["Parts in place", `${fmt(v.placed)} of ${fmt(v.placements)}`]);
  if (has(v.mapped, v.total)) out.push(["Editable history", `${fmt(v.mapped)} of ${fmt(v.total)} features`]);
  if (has(v.parts_with_history, v.parts_total)) out.push(["Parts with history", `${fmt(v.parts_with_history)} of ${fmt(v.parts_total)}`]);
  return out;
}
__name(modelMeasures, "modelMeasures");
function modelStatus(model) {
  const v = model?.variants?.main;
  if (!v) return "failing";
  const visibleWrong = has(v.bodies_visible_ok, v.bodies_visible) && v.bodies_visible_ok < v.bodies_visible;
  if (v.failed_features > 0 || v.bodies_total === 0 || visibleWrong) return "failing";
  if (!has(v.mapped, v.total) && !has(v.bodies_ok, v.bodies_total) && !has(v.placed, v.placements)) return "failing";
  if (has(v.mapped, v.total)) return v.mapped === v.total ? "full" : v.mapped > 0 ? "partial" : "geometry";
  return "geometry";
}
__name(modelStatus, "modelStatus");
var DEMO = "https://dutchman-cad.github.io/demo/";
var str2 = /* @__PURE__ */ __name((x, max) => typeof x === "string" && x.length > 0 && x.length <= max ? x : null, "str");
var https = /* @__PURE__ */ __name((x) => typeof x === "string" && /^https:\/\/[A-Za-z0-9.-]+\/[^\s"'<>]*$/.test(x) && x.length <= 300 ? x : null, "https");
function demoEntries(list2) {
  if (!Array.isArray(list2)) return [];
  return list2.slice(0, 50).flatMap((e) => {
    const id = typeof e?.id === "string" && /^[a-z0-9-]{1,60}$/.test(e.id) ? e.id : null;
    const thumb = typeof e?.thumb === "string" && /^demo\/thumbs\/[a-z0-9-]{1,60}\.png$/.test(e.thumb) ? `https://dutchman-cad.github.io/${e.thumb}` : null;
    const title2 = str2(e?.title, 120);
    if (!id || !title2) return [];
    const c = e.credit && typeof e.credit === "object" ? e.credit : {};
    return [{
      id,
      title: title2,
      thumb,
      program: str2(e.source_app, 40) ?? "Program not recorded",
      what: str2(e.what, 400),
      stats: (str2(e.stats, 300) ?? "").split(" \xB7 ").map((s) => s.trim()).filter(Boolean),
      credit: { author: str2(c.author, 200), licence: str2(c.licence, 60), licenceLink: https(c.licence_link), link: https(c.link) },
      notice: str2(e.notice, 400),
      browser: str2(e.design, 200) ? `${DEMO}d/${id}/` : null,
      download: https(e.download?.url)
    }];
  });
}
__name(demoEntries, "demoEntries");
async function publicDemo() {
  try {
    const r = await fetch(`${DEMO}gallery.json`, { cf: { cacheTtl: 300 } });
    return r.ok ? demoEntries(await r.json()) : [];
  } catch {
    return [];
  }
}
__name(publicDemo, "publicDemo");
function demoStatus(d) {
  const s = d.stats.join(" ").toLowerCase();
  const m = /([\d,]+) of ([\d,]+) features editable/.exec(s);
  if (m) return m[1] === m[2] ? "full" : "partial";
  if (/editable history steps/.test(s) && /verified/.test(s)) return "full";
  if (/parts placed|joints|parts\b/.test(s)) return "placed";
  return "pending";
}
__name(demoStatus, "demoStatus");
var rowWord = /* @__PURE__ */ __name((status) => /✅|complete|full/i.test(status) ? "full" : /partial/i.test(status) ? "partial" : /geometry/i.test(status) ? "geometry" : "failing", "rowWord");
var rank2 = { full: 3, partial: 2, geometry: 1, failing: 0 };
var APP = { solidworks: "SolidWorks", inventor: "Inventor", fusion: "Fusion", "solid-edge": "Solid Edge", solidedge: "Solid Edge", freecad: "FreeCAD", onshape: "Onshape", creo: "Creo", catia: "CATIA", nx: "NX", alibre: "Alibre Design" };
function appName(row) {
  const m = /^([a-z-]+?)-(\d{4}(?:\.\d+)*)$/.exec(row.app ?? "");
  return m ? `${APP[m[1]] ?? row.program} ${m[2]}` : row.program;
}
__name(appName, "appName");
function recipeCards(score = {}, designs = {}) {
  const meta = new Map((Array.isArray(score.recipes) ? score.recipes : []).map((r) => [r.id, r]));
  const groups = /* @__PURE__ */ new Map();
  const privateRows = (Array.isArray(score.private_results) ? score.private_results : []).map((r) => ({ recipe: r?.recipe, program: r?.program, app: r?.app, status: r?.status, rebuilt: r?.rebuilt, total: r?.total, matches: r?.matches, wrong_bodies: r?.wrong_bodies, private: true }));
  for (const row of [...score.rows ?? [], ...privateRows]) {
    if (typeof row.recipe !== "string" || !/^[A-Za-z0-9]{1,12}$/.test(row.recipe) || typeof row.program !== "string" || typeof row.status !== "string") continue;
    if (!groups.has(row.recipe)) groups.set(row.recipe, []);
    groups.get(row.recipe).push(row);
  }
  for (const id of meta.keys()) if (typeof id === "string" && /^[A-Za-z0-9]{1,12}$/.test(id) && !groups.has(id)) groups.set(id, []);
  const ours = designs?.projects?.recipes?.models;
  return [...groups].sort((a, b) => a[0].localeCompare(b[0], "en", { numeric: true })).map(([recipe, rows2]) => {
    const lines = rows2.map((r) => {
      const word = rowWord(r.status);
      const parts = [STATUS_WORDS[word]];
      if (Number.isInteger(r.total) && r.total > 0 && Number.isInteger(r.rebuilt)) parts.push(`${r.rebuilt} of ${r.total} features editable`);
      if (r.matches === true) parts.push("shape matches");
      else if (r.matches === false) parts.push(`shape differs${Number.isInteger(r.wrong_bodies) && r.wrong_bodies > 0 ? ` (${r.wrong_bodies} ${r.wrong_bodies === 1 ? "body" : "bodies"})` : ""}`);
      return { word, program: r.program, text: `${appName(r)}: ${parts.join(", ")}` };
    }).sort((a, b) => a.text.localeCompare(b.text));
    const listed = Array.isArray(meta.get(recipe)?.programs) ? meta.get(recipe).programs.filter((p) => typeof p === "string") : [];
    for (const p of listed) if (!rows2.some((r) => r.program === p)) lines.push({ word: "none", program: p, text: `${p}: no result yet` });
    const best = rows2.map((r) => rowWord(r.status)).sort((a, b) => rank2[b] - rank2[a])[0] ?? "pending";
    const pub = rows2.filter((r) => !r.private);
    const own2 = ours && Object.prototype.hasOwnProperty.call(ours, recipe) && ours[recipe]?.sc === `${recipe}.png` ? `/scoreboard/designs/recipes/${ours[recipe].sc}` : null;
    const picture2 = own2 ?? pub.map((r) => renderPath(r.thumb)).find(Boolean) ?? pub.map((r) => renderPath(r.render)).find(Boolean) ?? null;
    const name = typeof meta.get(recipe)?.name === "string" ? meta.get(recipe).name.slice(0, 200) : null;
    return {
      fixture: true,
      recipe,
      title: `Recipe ${recipe}`,
      what: name,
      family: typeof meta.get(recipe)?.family === "string" ? meta.get(recipe).family : recipe.replace(/[a-z]+$/, ""),
      rows: rows2,
      lines,
      programs: [.../* @__PURE__ */ new Set([...rows2.map((r) => r.program), ...listed])],
      program: "Fixture recipe",
      status: best,
      picture: picture2,
      full: pub.map((r) => renderPath(r.render)).find(Boolean) ?? picture2,
      url: null,
      checkedAt: score.generated_at,
      dutchman: score.dutchman
    };
  });
}
__name(recipeCards, "recipeCards");
function projectCredit(key2, modelName) {
  if (key2 === "railcore") return { text: `RailCore\xAE II ${modelName} by J. Steve White and Tony Akens (RailCore Labs), CC BY-SA 4.0`, link: "https://github.com/railcore/parts", linkText: "github.com/railcore/parts" };
  if (key2 === "voron") return { text: `Voron ${modelName} by Voron Design, GPL-3.0. Not affiliated with Voron Design.`, link: "https://github.com/VoronDesign", linkText: "github.com/VoronDesign" };
  return null;
}
__name(projectCredit, "projectCredit");

// src/render.js
var esc = /* @__PURE__ */ __name((x) => String(x ?? "").replace(
  /[&<>"']/g,
  (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]
), "esc");
var bar = /* @__PURE__ */ __name((n, t, name = "Editable history") => `<progress value="${esc(n)}" max="${esc(Math.max(t, 1))}" aria-label="${esc(name)}">${esc(n)} of ${esc(t)}</progress>`, "bar");
function features2(fs, links2) {
  return `<h2>Features</h2><table><thead><tr><th>Feature</th><th>Progress</th></tr></thead><tbody>${fs.map((f) => {
    const l = f.loss_codes.map((c) => links2[c] || links2[c.split(".")[0]]).find(Boolean);
    return `<tr><td>${esc(f.name)}<br><small>${esc(label(f.kind))}</small></td><td>${{ rebuilt: "\u2705 rebuilt", geometry: "\u{1F7E1} geometry only", blocked: "\u274C not yet" }[f.status]}<br>${esc(f.reason)} ${l ? `<a rel="noreferrer" href="${esc(l.url)}">${esc(l.title)}</a>` : ""}</td></tr>`;
  }).join("")}</tbody></table>`;
}
__name(features2, "features");
var easternTime = new Intl.DateTimeFormat("en-US", {
  timeZone: "America/New_York",
  day: "numeric",
  month: "short",
  hour: "numeric",
  minute: "2-digit",
  hour12: true
});
function formatTime(value) {
  const raw = String(value ?? ""), date = new Date(raw);
  if (!Number.isFinite(date.getTime())) return raw;
  const parts = Object.fromEntries(easternTime.formatToParts(date).map(({ type: type2, value: value2 }) => [type2, value2]));
  return `${parts.day} ${parts.month}, ${parts.hour}:${parts.minute} ${parts.dayPeriod} ET`;
}
__name(formatTime, "formatTime");
var tick = /* @__PURE__ */ __name((done, text, partial = false) => `${done ? "\u2705" : partial ? "\u{1F504}" : "\u{1F7E1}"} ${text}`, "tick");
function shapeLine(s, hasStep) {
  if (!hasStep) return "\u{1F4CE} shape check: send your STEP export to compare";
  if (s?.steps.opens.ok === false) return "\u{1F7E1} shape check against your STEP: after it opens";
  switch (s?.steps.step_match.status) {
    case "verified":
      return "\u2705 shape matches STEP";
    case "partial":
      return "\u{1F504} shape: checked in part, no difference found yet";
    case "mismatch":
      return s.steps.placements?.total > 1 ? "\u{1F7E1} shape: some parts differ from your STEP. We're on it." : "\u{1F7E1} shape differs from your STEP. We're on it.";
    default:
      return "\u23F3 shape not checked yet";
  }
}
__name(shapeLine, "shapeLine");
function render(reg, history2, links2) {
  const s = history2.at(-1);
  let body2 = `<h1>${reg.kind === "pair" ? "Your file in Dutchman" : esc(reg.title)}</h1>`;
  if (reg.kind === "pair") {
    body2 += `<h2>${esc(reg.file_name)}</h2><p>Received ${esc(formatTime(reg.received))}</p>${reg.has_step ? `<p>STEP reference: ${esc(reg.step_name)}</p>` : ""}<ol><li>\u2705 Received</li>`;
    if (s) {
      const h = s.steps.history, p = placements(s);
      body2 += `<li>${s.steps.opens.ok ? "\u2705" : "\u274C"} Opens in Dutchman</li><li>${s.steps.step_match.status === "verified" ? "\u2705" : "\u{1F7E1}"} Shape matches your STEP (${esc(s.steps.step_match.status)})</li>${p ? `<li>${placementDone(s) && p.assumed === 0 ? "\u2705" : "\u{1F7E1}"} ${p.confirmed} of ${p.total} parts confirmed in place, ${p.assumed} assumed</li>` : ""}<li>Editable history ${h.rebuilt} of ${h.total}${bar(h.rebuilt, h.total)}</li><li>${s.dutchman.released ? `\u2705 In a released Dutchman (${esc(s.dutchman.version)})` : "\u{1F7E1} In a released Dutchman \u2014 awaiting release"}</li></ol>${features2(s.features, links2)}`;
    } else
      body2 += `<li>Opens in Dutchman \u2014 awaiting measurement</li><li>Shape matches your STEP \u2014 awaiting measurement</li><li>Editable history \u2014 awaiting measurement<progress value="0" max="1" aria-label="Editable history awaiting measurement"></progress></li><li>In a released Dutchman \u2014 awaiting measurement</li></ol>`;
  } else if (s)
    for (const m of s.models) {
      const v = m.variants.main;
      body2 += `<section><h2>${esc(m.name)}</h2><p>${v.mapped}/${v.total} features map; ${v.rebuilt} rebuild</p>${bar(v.mapped, v.total)}<p>${esc(projectShape(m).text)}</p>${m.variants.stacked ? `<p>With open fixes: ${m.variants.stacked.mapped}/${m.variants.stacked.total}</p>` : ""}<h3>Top blockers</h3><ul>${[
        ...v.blockers
      ].sort((a, b) => b.count - a.count).map(
        (b) => `<li>${b.url ? `<a rel="noreferrer" href="${esc(b.url)}">${esc(b.family)}</a>` : esc(b.family)} \xD7${b.count} (${esc(b.owner)})</li>`
      ).join("")}</ul>${features2(v.features, links2)}</section>`;
    }
  body2 += `<h2>Changes</h2><ul>${history2.length ? history2.flatMap(
    (s2, i) => changes(reg.kind, history2[i - 1], s2).map(
      (line) => `<li>${esc(formatTime(s2.measured_at))}: ${esc(line)}</li>`
    )
  ).reverse().join("") : "<li>Waiting for the first measurement.</li>"}</ul>`;
  if (reg.kind === "pair") body2 += publicForm(reg);
  return document(body2);
}
__name(render, "render");
function document(body2, privatePage = true) {
  return `<!doctype html><html lang="en"><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">${privatePage ? '<meta name="robots" content="noindex,nofollow">' : ""}<meta name="referrer" content="no-referrer"><title>Dutchman progress</title><style>:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c}@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.5 system-ui,sans-serif}main{max-width:760px;margin:auto;padding:${privatePage ? "20px" : "20px 16px"};overflow-wrap:anywhere}header{font-weight:750;color:var(--accent);font-size:1.4rem}a{color:var(--accent)}small{color:var(--muted)}li{padding:8px 0}table{width:100%;table-layout:fixed;border-collapse:collapse;background:var(--panel)}td,th{padding:10px;text-align:left;border-bottom:1px solid var(--line);overflow-wrap:anywhere}progress{display:block;width:100%;accent-color:var(--accent)}section{margin:28px 0}.card{background:var(--panel);border:1px solid var(--line);border-radius:12px;padding:16px;margin:24px 0;min-width:0}label{display:block;margin:12px 0}input[type=text]{display:block;width:100%;max-width:100%;font:inherit;padding:8px}button{font:inherit;padding:8px 16px}</style><main><header>Dutchman</header>${body2}</main></html>`;
}
__name(document, "document");
function publicForm(reg) {
  return `<section><h2>Public tracker</h2><p>Choose a public title that is safe to share. Only the title, progress, and optional display name appear publicly.</p><form method="POST" action="/s/${esc(reg.token)}/public"><label><input type="checkbox" name="public"${reg.public ? " checked" : ""}> Show on the public tracker</label><label>Public title (required when sharing, at most 60 characters)<input type="text" name="title" maxlength="60" value="${esc(reg.public_title)}"></label><label><input type="checkbox" name="show_name"${reg.show_name ? " checked" : ""}> Show my name</label><label>Display name (at most 40 characters)<input type="text" name="name" maxlength="40" value="${esc(reg.public_name)}"></label><button type="submit">Save</button></form></section>`;
}
__name(publicForm, "publicForm");
var percent = /* @__PURE__ */ __name((n, total) => total ? Math.round(n * 100 / total) : 0, "percent");
function publicPair(s, reg) {
  const received = "<li>\u2705 received</li>";
  if (!s) return `<ol>${received}<li>\u23F3 opens: not checked yet</li><li>${esc(shapeLine(s, !!reg.has_step))}</li><li>\u23F3 placements: not checked yet</li><li>\u23F3 editable history: not checked yet</li><li>\u23F3 not in a released Dutchman yet</li></ol>`;
  const h = s.steps.history, p = placements(s);
  const missing = p ? Math.max(0, p.total - p.confirmed - p.assumed) : 0;
  const placed = !p ? "\u23F3 placements: not checked yet" : p.confirmed === p.total && !p.assumed ? "\u2705 every part placed" : `${p.confirmed || p.assumed ? "\u{1F504}" : "\u{1F7E1}"} ${p.confirmed} of ${p.total} parts confirmed in place${p.assumed ? `, ${p.assumed} assumed` : ""}${missing ? `, ${missing} not placed yet` : ""}`;
  const opens = s.steps.opens.ok ? "\u2705 opens" : "\u{1F7E1} opens: it doesn't convert yet. We're on it.";
  const history2 = h.total > 0 ? `${esc(tick(h.rebuilt === h.total, `Editable history: ${percent(h.rebuilt, h.total)}% (${h.rebuilt} of ${h.total})`, h.rebuilt < h.total))}${bar(h.rebuilt, h.total)}` : esc(s.steps.opens.ok ? "\u23F3 editable history: no features found yet" : "\u23F3 editable history: after it opens");
  const families = /* @__PURE__ */ new Map();
  for (const loss of s.losses) {
    const family = loss.code.split(".")[0];
    if (loss.count > 0) families.set(family, (families.get(family) ?? 0) + loss.count);
  }
  const blocker = [...families].sort((a, b) => b[1] - a[1])[0]?.[0];
  return `<ol>${received}<li>${esc(opens)}</li><li>${esc(shapeLine(s, !!reg.has_step))}</li><li>${esc(placed)}${p ? bar(p.confirmed, p.total, "Placements") : ""}</li><li>${history2}</li><li>${esc(s.dutchman.released ? `\u2705 in Dutchman ${s.dutchman.version}` : "\u23F3 not in a released Dutchman yet")}</li></ol>${blocker ? `<p>What's left: ${esc(label(blocker))}</p>` : ""}`;
}
__name(publicPair, "publicPair");
function publicProject(s) {
  if (!s) return `<p>Waiting for the first measurement.</p>`;
  return s.models.map((m) => {
    const v = m.variants.main;
    return `<section><h3>${esc(m.name)}</h3><ul>${modelMeasures(m).map(([k, x]) => `<li>${esc(k)}: ${esc(x)}</li>`).join("")}</ul><p>${esc(v.rebuilt)} of ${esc(v.total)} features rebuild after conversion.</p>${m.variants.stacked ? `<p>With open fixes: ${esc(m.variants.stacked.mapped)} of ${esc(m.variants.stacked.total)} features editable</p>` : ""}${v.note ? `<p>${esc(v.note)}</p>` : ""}</section>`;
  }).join("");
}
__name(publicProject, "publicProject");
function galleryCards(cards, designs = {}) {
  const seen = /* @__PURE__ */ new Set();
  return cards.filter(({ reg }) => reg.kind === "project" || reg.public === 1 && reg.public_title).flatMap(({ reg, history: history2 }) => {
    const identity2 = `${reg.kind}:${reg.key}`;
    if (seen.has(identity2)) return [];
    seen.add(identity2);
    const snapshot = history2.at(-1);
    const models = reg.kind === "project" && snapshot?.models?.length ? snapshot.models : [null];
    return models.map((model) => {
      const program = sourceProgram(reg, snapshot);
      const title2 = reg.kind === "pair" ? reg.public_title : `${reg.title}${model ? ` \xB7 ${model.name}` : ""}`;
      const url = `/d/${reg.kind}/${encodeURIComponent(reg.key)}${model ? `/${encodeURIComponent(model.name)}` : ""}`;
      const pictures = designPictures(designs, reg, model);
      return { reg, history: history2, snapshot, model, program, title: title2, url, render: renderPath(model?.render) ?? pictures.sc, original: pictures.original, credit: reg.kind === "project" && model ? projectCredit(reg.key, model.name)?.text ?? pictures.credit : pictures.credit, creditUrl: reg.kind === "project" && model ? projectCredit(reg.key, model.name)?.link ?? pictures.creditUrl : pictures.creditUrl, ...reg.kind === "project" && model ? { status: modelStatus(model), statusText: STATUS_WORDS[modelStatus(model)], n: model.variants?.main?.mapped ?? 0, total: model.variants?.main?.total ?? 0 } : galleryStatus(reg.kind, snapshot, model) };
    });
  });
}
__name(galleryCards, "galleryCards");
function sourceProgram(reg, s) {
  const ext = reg.file_name?.split(".").at(-1)?.toLowerCase();
  const types = { f3d: "Fusion", f3z: "Fusion", ipt: "Inventor", iam: "Inventor", sldprt: "SolidWorks", sldasm: "SolidWorks", par: "Solid Edge", psm: "Solid Edge", fcstd: "FreeCAD", "onshape-bundle": "Onshape" };
  if (reg.kind === "pair") return types[ext] ?? "Program not recorded";
  return s?.schema === "dutchman.railcore-progress/1" ? "Fusion" : "Program not recorded";
}
__name(sourceProgram, "sourceProgram");
function checked(c) {
  const s = c.snapshot;
  if (!s) return `<p class="checked">Waiting for the first measurement.</p>`;
  const commit = s.dutchman?.commit || s.variants?.main.commit;
  const build = s.dutchman?.version ? `Dutchman ${s.dutchman.version}` : commit ? `Dutchman build ${commit.slice(0, 8)}` : null;
  return `<p class="checked">${s.measured_at ? `Checked <time datetime="${esc(s.measured_at)}">${esc(formatTime(s.measured_at))}</time>` : "Check date not measured yet"}${build ? ` \xB7 ${esc(build)}` : ""}</p>`;
}
__name(checked, "checked");
function shared(c) {
  return c.reg.kind === "pair" && c.reg.show_name && c.reg.public_name ? `<p class="checked">Shared by ${esc(c.reg.public_name)}</p>` : "";
}
__name(shared, "shared");
var pairTile = /* @__PURE__ */ __name((c, big) => `<div class="picture pair${big ? " big" : ""}"><figure><img src="${esc(c.original)}" alt="${esc(c.title)}: original" loading="lazy"><figcaption>Original</figcaption></figure><figure><img src="${esc(c.render)}" alt="${esc(c.title)}: in SolidCraft after Dutchman" loading="lazy"><figcaption>SolidCraft (Dutchman)</figcaption></figure></div>`, "pairTile");
function credit(c) {
  if (!c.credit) return "";
  const text = esc(c.credit);
  const linkText = c.creditUrl ? c.creditUrl.replace(/^https:\/\//, "") : "";
  return `<p class="credit">${c.creditUrl && text.includes(linkText) ? text.replace(linkText, `<a rel="noreferrer" href="${esc(c.creditUrl)}">${esc(linkText)}</a>`) : text}</p>`;
}
__name(credit, "credit");
var tile = /* @__PURE__ */ __name((c, big = false) => c.render && c.original ? pairTile(c, big) : c.render ? `<div class="picture"><img src="${esc(c.render)}" alt="${esc(c.title)}" loading="lazy"></div>` : `<div class="picture" aria-label="No preview available"><span>${esc(c.program)}</span><small>No preview available</small></div>`, "tile");
function projectLines(c) {
  if (!c.model) return "";
  return `<ul class="metrics">${modelMeasures(c.model).map(([k, v]) => `<li>${esc(k)}: ${esc(v)}</li>`).join("")}</ul>`;
}
__name(projectLines, "projectLines");
function fixtureFix(fix) {
  const url = typeof fix === "string" ? fix : fix?.url;
  const title2 = typeof fix === "object" ? fix?.title : "Issue / fix";
  return typeof url === "string" && /^https:\/\/github\.com\/[^\s\\]+$/.test(url) ? `<p><a href="${esc(url)}" rel="noreferrer">${esc(title2 || "Issue / fix")}</a></p>` : typeof fix === "string" ? `<p>${esc(fix)}</p>` : "";
}
__name(fixtureFix, "fixtureFix");
function fixtureDetail(c) {
  return galleryDocument(`<p><a href="/">\u2190 All designs</a></p><p class="program">${esc(c.program)}</p><h1>${esc(c.title)}</h1>${tile(c)}<p class="status">${esc(c.statusText)}</p>${checked(c)}<section><h2>Published fixture results</h2>${c.rows.map((r) => `<section><h3>${esc(r.recipe)} \xB7 ${esc(r.status)}</h3><p>Editable history: features kept ${esc(r.rebuilt)} of ${esc(r.total)}</p>${(r.lines ?? []).map((line) => `<p>${esc(line)}</p>`).join("")}<p>Shape matches: ${esc(r.matches ?? "not checked")}; wrong bodies: ${esc(r.wrong_bodies ?? "not checked")}</p>${r.first_fallback ? `<p>${esc(r.first_fallback)}</p>` : ""}${fixtureFix(r.fix)}</section>`).join("")}</section><p><a href="/scoreboard/">Full scoreboard</a></p>`, true);
}
__name(fixtureDetail, "fixtureDetail");
var blockerWords = {
  "unsupported feature": "This feature is not supported yet",
  "unknown family": "The feature type is not recognized yet",
  "native sketch profile": "The source sketch outline needs support",
  "native face reference": "Some source faces cannot be found yet",
  "native body reference": "Some source bodies cannot be found yet",
  "nonplanar sketch": "Sketches outside a flat plane need support",
  "face absent on replay": "A face is missing when the history is rebuilt",
  "source body check": "The rebuilt body still needs a shape check",
  "edge midpoint unproven": "Some edges still need to be matched",
  "unresolved reference": "A feature refers to geometry that cannot be found yet"
};
function blockerList(c, links2) {
  const entries = c.model ? c.model.variants.main.blockers : c.snapshot?.losses.map((l) => ({ family: l.code, count: l.count })) ?? [];
  const blockers = entries.filter((b) => b.count > 0).map((b) => {
    const link = links2[b.family] || links2[b.family.split(".")[0]];
    const name = blockerWords[b.family] ?? link?.title ?? label(b.family.split(".")[0]);
    const url = link?.url || b.url;
    return `<li>${esc(name)} \xB7 ${b.count}${b.owner ? ` <small>(${esc(b.owner)})</small>` : ""}${url ? ` \u2014 <a rel="noreferrer" href="${esc(url)}">Issue / fix</a>` : " \u2014 No linked fix yet"}</li>`;
  });
  return blockers.length ? `<ul>${blockers.join("")}</ul>` : `<p>${c.snapshot ? "No blockers reported in this measurement." : "Blockers have not been checked yet."}</p>`;
}
__name(blockerList, "blockerList");
function renderDetail(c, links2 = {}) {
  if (c.fixture) return fixtureDetail(c);
  const s = c.snapshot;
  let body2 = `<p><a href="/">\u2190 All designs</a></p><p class="program">${esc(c.program)}</p><h1>${esc(c.title)}</h1>${c.render ? `<a class="enlarge" href="${esc(c.render)}">${tile(c, true)}</a>` : ""}${credit(c)}${shared(c)}<p class="status ${c.status}">${esc(c.statusText)}</p>${checked(c)}${projectLines(c)}<section><h2>What converts</h2>`;
  if (c.model) {
    body2 += publicProject({ models: [c.model] });
    body2 += `<p>Editable history counts features rebuilt successfully. Mapped features are reported separately.</p>`;
  } else body2 += c.reg.kind === "project" ? "<p>No models measured yet.</p>" : publicPair(s, c.reg);
  body2 += `</section><section><h2>What still needs work</h2>${blockerList(c, links2)}</section>`;
  if (c.model) {
    body2 += `<section><h2>Feature details</h2><details><summary>Show all ${c.model.variants.main.features.length} features</summary>${features2(c.model.variants.main.features, links2).replace("<h2>Features</h2>", "")}</details></section>`;
    const stacked = c.model.variants.stacked;
    if (stacked) body2 += `<section><h2>Open fixes</h2><p>${esc(s.variants.stacked?.description ?? "Results with open fixes")}</p><p>${stacked.mapped} of ${stacked.total} features map; ${stacked.rebuilt} rebuild.</p>${(s.variants.stacked?.dutchman_prs ?? []).map((url) => `<p><a rel="noreferrer" href="${esc(url)}">${esc(url)}</a></p>`).join("")}</section>`;
  }
  body2 += `<section><h2>Recent progress</h2><ul>${c.history.flatMap((s2, i) => {
    if (c.reg.kind === "pair") return changes("pair", c.history[i - 1], s2).map((line) => `<li>${esc(formatTime(s2.measured_at))}: ${esc(line)}</li>`);
    const model = s2.models.find((m) => m.name === c.model?.name);
    if (!model) return [];
    return [`<li>${esc(formatTime(s2.measured_at))}: ${model.variants.main.mapped} of ${model.variants.main.total} features map; ${model.variants.main.rebuilt} rebuild.</li>`];
  }).reverse().join("") || "<li>Waiting for the first measurement.</li>"}</ul></section>`;
  return galleryDocument(body2, true);
}
__name(renderDetail, "renderDetail");
function galleryDocument(body2, detail = false, page2 = "designs") {
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="referrer" content="no-referrer"><title>Dutchman progress</title><style>
:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#5b6662;--line:#d9dfdb;--accent:#1f6f5c;--soft:#e9eeeb}@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--soft:#252e29}}*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.5 system-ui,sans-serif}main{max-width:${detail ? "900" : "1180"}px;margin:auto;padding:28px 20px 56px;overflow-wrap:anywhere}a{color:var(--accent);text-underline-offset:3px}a:focus-visible{outline:3px solid var(--accent);outline-offset:4px}.top{display:flex;justify-content:space-between;gap:16px;align-items:center;border-bottom:1px solid var(--line);padding-bottom:20px;margin-bottom:36px}.brand{font-weight:750;text-decoration:none;font-size:1.2rem}h1{font-size:clamp(30px,4vw,44px);line-height:1.15;letter-spacing:-.035em;margin:16px 0}h2{font-size:22px}.lead{color:var(--muted);font-size:18px;margin-bottom:28px}.summary{display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:12px;margin:28px 0}.summary>div{padding:16px;background:var(--panel);border:1px solid var(--line);border-radius:10px}.summary strong{display:block;font-size:30px;line-height:1.2}.summary span{color:var(--muted);font-size:14px}.filters{display:flex;flex-wrap:wrap;gap:8px;margin:28px 0 20px}.filters a{border:1px solid var(--line);border-radius:999px;padding:8px 16px;text-decoration:none;font-size:14px}.filters a[aria-current]{background:var(--accent);color:var(--bg);border-color:var(--accent)}.filters span{margin-left:8px}.results{font-size:14px;font-weight:500;color:var(--muted);margin:0 0 16px}.gallery{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:24px}.design{min-width:0;border:1px solid var(--line);background:var(--panel);border-radius:12px;overflow:hidden;display:flex;flex-direction:column}.card-link{color:inherit;text-decoration:none;display:flex;flex-direction:column;flex:1}.card-link:hover h2{color:var(--accent);text-decoration:underline}.picture{height:172px;display:flex;flex-direction:column;justify-content:center;align-items:center;gap:8px;background:var(--soft);border-bottom:1px solid var(--line);color:var(--muted)}.picture img{width:100%;height:100%;object-fit:contain}.metrics{font-size:13px;line-height:1.65;margin:0 0 12px}.picture span{font-size:25px;font-weight:600;letter-spacing:-.03em}.picture small{font-size:12px}.card-body{padding:20px;display:flex;flex-direction:column;flex:1}.program{text-transform:uppercase;letter-spacing:.09em;font-size:11px;font-weight:700;color:var(--muted);margin:0 0 8px}.design h2{font-size:21px;line-height:1.3;margin:0 0 16px}.status{font-weight:600;font-size:14px;margin:0 0 12px}.partial{color:var(--accent)}.checked,small{color:var(--muted);font-size:12px}.checked{line-height:1.65;margin:16px 0}.design>.checked{padding:0 20px}.view{font-size:14px;font-weight:600;color:var(--accent);margin-top:auto;padding-top:8px}progress{display:block;width:100%;height:6px;accent-color:var(--accent)}footer{border-top:1px solid var(--line);margin-top:40px;padding-top:20px;color:var(--muted);font-size:13px;max-width:80ch}section{margin:28px 0;border-top:1px solid var(--line);padding-top:12px}section section{border:0;padding:0;margin:16px 0}summary{cursor:pointer;color:var(--accent);padding:8px 0}li{padding:6px 0}table{width:100%;table-layout:fixed;border-collapse:collapse;background:var(--panel)}td,th{text-align:left;vertical-align:top;padding:12px;border-bottom:1px solid var(--line);overflow-wrap:anywhere}th{font-size:14px}ul,ol{padding-left:24px}@media(max-width:850px){.gallery{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:560px){main{padding:20px 16px 40px}.top{margin-bottom:28px}.summary{grid-template-columns:repeat(2,minmax(0,1fr));gap:8px}.summary>div{padding:12px}.gallery{grid-template-columns:minmax(0,1fr);gap:20px}.picture{height:160px}.card-body{padding:18px}td,th{padding:8px;font-size:14px}.top a{font-size:14px}}.tabs{display:flex;gap:16px;flex-wrap:wrap}.tabs a[aria-current]{font-weight:700;text-decoration:none;border-bottom:2px solid var(--accent)}.pair{display:grid;grid-template-columns:1fr 1fr;gap:1px;background:var(--line);padding:0;align-items:stretch}.pair figure{margin:0;background:var(--soft);display:flex;flex-direction:column;min-width:0;height:100%}.pair img{flex:1;min-height:0;width:100%;object-fit:contain}.pair figcaption{font-size:11px;text-transform:uppercase;letter-spacing:.06em;color:var(--muted);text-align:center;padding:4px 0}.picture.big{height:auto;aspect-ratio:16/5;border:1px solid var(--line);border-radius:10px;overflow:hidden;margin:16px 0}.picture.big:not(.pair){aspect-ratio:16/10}.enlarge{display:block}.credit{font-size:12px;color:var(--muted);margin:8px 0;padding:0 20px 16px}main>.credit{padding:0}.shots{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:20px}.shot{min-width:0;background:var(--panel);border:1px solid var(--line);border-radius:12px;overflow:hidden}.shot>p{margin:10px 14px}.shot .credit{padding:0 14px 12px;margin:0}.thumbs{display:grid;grid-template-columns:1fr;gap:1px;background:var(--line)}.thumbs.two{grid-template-columns:1fr 1fr}.thumb{position:relative;display:block;background:var(--soft);aspect-ratio:8/5}.thumb img{width:100%;height:100%;object-fit:contain;display:block}.thumb span{position:absolute;left:6px;bottom:4px;font-size:11px;color:var(--muted);background:var(--panel);padding:0 6px;border-radius:6px}.lightbox{display:none}.lightbox:target{display:flex;position:fixed;inset:0;z-index:10;background:rgba(0,0,0,.86);flex-direction:column;align-items:center;justify-content:center;padding:48px 12px 12px}.lightbox img{max-width:100%;max-height:calc(100vh - 110px);object-fit:contain;background:#fff;border-radius:6px}.lightbox p{color:#eee;font-size:14px;margin:10px 0 0;text-align:center}.lightbox .close{position:absolute;top:8px;right:16px;color:#fff;font-size:36px;text-decoration:none;line-height:1}@media(max-width:850px){.shots{grid-template-columns:repeat(2,minmax(0,1fr))}}@media(max-width:560px){.shots{grid-template-columns:minmax(0,1fr)}.tabs{gap:12px}.top{flex-wrap:wrap}.picture.big{aspect-ratio:16/7}}
</style></head><body><main><header class="top"><a class="brand" href="/">Dutchman / Progress</a><nav class="tabs" aria-label="Pages"><a href="/"${page2 === "designs" ? ' aria-current="page"' : ""}>Designs</a><a href="/gallery"${page2 === "gallery" ? ' aria-current="page"' : ""}>Gallery</a><a href="/scoreboard/">Scoreboard \u2197</a></nav></header>${body2}</main></body></html>`;
}
__name(galleryDocument, "galleryDocument");

// src/pages.js
var esc2 = /* @__PURE__ */ __name((x) => String(x ?? "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" })[c]), "esc");
var easternDate = new Intl.DateTimeFormat("en-US", { timeZone: "America/New_York", day: "numeric", month: "short", hour: "numeric", minute: "2-digit", hour12: true });
function when(value) {
  const d = new Date(String(value ?? ""));
  if (!Number.isFinite(d.getTime())) return null;
  const p = Object.fromEntries(easternDate.formatToParts(d).map(({ type: type2, value: value2 }) => [type2, value2]));
  return `${p.day} ${p.month}, ${p.hour}:${p.minute} ${p.dayPeriod} ET`;
}
__name(when, "when");
var version = /* @__PURE__ */ __name((dm, fallbackCommit) => dm?.version ? `Dutchman ${dm.version}` : dm?.commit || fallbackCommit ? `Dutchman build ${String(dm?.commit || fallbackCommit).slice(0, 8)}` : null, "version");
function showcaseItems(cards, designs = {}, demo = []) {
  const demoRail = demo.find((d) => d.id === "railcore");
  const items = [], seenProjects = /* @__PURE__ */ new Set();
  for (const { reg, history: history2 } of cards) {
    if (reg.kind !== "project" || seenProjects.has(reg.key)) continue;
    seenProjects.add(reg.key);
    const s = history2.at(-1);
    for (const model of s?.models ?? []) {
      const pics = designPictures(designs, reg, model);
      const isRail300 = reg.key === "railcore" && model.name === "300ZL";
      let sc = pics.sc ?? renderPath(model.render) ?? (isRail300 ? demoRail?.thumb : null) ?? null;
      let pictureNote = null;
      if (!sc && reg.key === "railcore" && model.name !== "300ZL") {
        const base = s.models.find((m) => m.name === "300ZL");
        sc = base ? designPictures(designs, reg, base).sc ?? demoRail?.thumb ?? null : null;
        if (sc) pictureNote = "Picture: RailCore 300ZL";
      }
      items.push({
        kind: "project",
        key: reg.key,
        title: `${reg.title} ${model.name}`,
        program: s.schema === "dutchman.railcore-progress/1" ? "Fusion" : "Program not recorded",
        sc,
        original: pictureNote ? null : pics.original,
        pictureNote,
        known: pics.known,
        measures: modelMeasures(model).map(([k, v]) => `${k}: ${v}`),
        status: modelStatus(model),
        credit: projectCredit(reg.key, model.name),
        notice: null,
        browser: isRail300 ? demoRail?.browser ?? null : null,
        url: `/d/project/${encodeURIComponent(reg.key)}/${encodeURIComponent(model.name)}`,
        checked: [when(s.measured_at) && `Checked ${when(s.measured_at)}`, version(s.dutchman, s.variants?.main?.commit)].filter(Boolean).join(" \xB7 ")
      });
    }
  }
  const seenPairs = /* @__PURE__ */ new Set();
  for (const { reg, history: history2 } of cards) {
    if (reg.kind !== "pair" || reg.public !== 1 || !reg.public_title || seenPairs.has(reg.key)) continue;
    seenPairs.add(reg.key);
    const s = history2.at(-1), st = galleryStatus("pair", s);
    const pics = designPictures(designs, reg);
    const measures = [];
    if (s) {
      measures.push(`Opens in Dutchman: ${s.steps.opens.ok ? "yes" : "not yet"}`);
      const p = placements(s);
      if (p?.total) measures.push(`Parts in place: ${p.confirmed} of ${p.total}${p.assumed ? `, ${p.assumed} assumed` : ""}`);
      if (s.steps.history.total > 0) measures.push(`Editable history: ${s.steps.history.rebuilt} of ${s.steps.history.total} features`);
    }
    items.push({
      kind: "pair",
      key: reg.key,
      title: reg.public_title,
      program: pairProgram(reg.file_name),
      sc: pics.sc,
      original: pics.original,
      measures,
      status: st.status === "shape" ? "partial" : st.status,
      credit: null,
      notice: reg.show_name && reg.public_name ? `Shared by ${reg.public_name}` : null,
      browser: null,
      url: `/d/pair/${encodeURIComponent(reg.key)}`,
      checked: s ? [when(s.measured_at) && `Checked ${when(s.measured_at)}`, version(s.dutchman)].filter(Boolean).join(" \xB7 ") : "Waiting for the first measurement"
    });
  }
  for (const d of demo) {
    if (d.id === "railcore") continue;
    items.push({
      kind: "demo",
      key: d.id,
      title: d.title,
      program: d.program,
      sc: d.thumb,
      original: null,
      what: d.what,
      measures: d.stats.map((x) => x[0].toUpperCase() + x.slice(1)),
      status: demoStatus(d),
      credit: d.credit.author ? { text: [d.credit.author, d.credit.licence].filter(Boolean).join(", "), link: d.credit.link, linkText: d.credit.link?.replace(/^https:\/\//, "") } : null,
      notice: d.notice,
      browser: d.browser,
      download: d.download,
      url: null,
      checked: "From the public demo"
    });
  }
  return items;
}
__name(showcaseItems, "showcaseItems");
function pairProgram(name) {
  const ext = String(name ?? "").split(".").at(-1).toLowerCase();
  return { f3d: "Fusion", f3z: "Fusion", ipt: "Inventor", iam: "Inventor", sldprt: "SolidWorks", sldasm: "SolidWorks", par: "Solid Edge", psm: "Solid Edge", asm: "Solid Edge", fcstd: "FreeCAD", "onshape-bundle": "Onshape" }[ext] ?? "Program not recorded";
}
__name(pairProgram, "pairProgram");
var pill = /* @__PURE__ */ __name((status) => status === "none" ? `<span class="pill none">\u2013</span>` : `<span class="pill ${esc2(status)}">${esc2(STATUS_WORDS[status] ?? status)}</span>`, "pill");
function creditLine(c) {
  if (!c?.text) return "";
  return `<p class="credit">${esc2(c.text)}${c.link ? ` \xB7 <a rel="noreferrer" href="${esc2(c.link)}">${esc2(c.linkText || c.link)}</a>` : ""}</p>`;
}
__name(creditLine, "creditLine");
function extras(item) {
  return `${item.pictureNote ? `<p class="checked">${esc2(item.pictureNote)}</p>` : ""}${item.known ? `<p class="known">Known difference: <a rel="noreferrer" href="${esc2(item.known.url)}">${esc2(item.known.title)}</a></p>` : ""}`;
}
__name(extras, "extras");
function links(item) {
  const out = [];
  if (item.url) out.push(`<a href="${esc2(item.url)}">View progress \u2192</a>`);
  if (item.browser) out.push(`<a rel="noreferrer" href="${esc2(item.browser)}">Open in browser \u2197</a>`);
  if (item.download) out.push(`<a rel="noreferrer" href="${esc2(item.download)}">Download \u2197</a>`);
  return out.length ? `<p class="links">${out.join("")}</p>` : "";
}
__name(links, "links");
function title(item) {
  return `<h3>${item.url ? `<a href="${esc2(item.url)}">${esc2(item.title)}</a>` : esc2(item.title)}</h3>`;
}
__name(title, "title");
function picture(item, alt) {
  const src = item.sc || item.original || item.picture;
  return src ? `<div class="pic"><img src="${esc2(src)}" alt="${esc2(alt)}" loading="lazy"></div>` : `<div class="pic none"><span>Picture coming</span></div>`;
}
__name(picture, "picture");
function showcaseCard(item) {
  return `<article class="card">${picture(item, item.title)}<div class="body"><p class="program">${esc2(item.program)}</p>${title(item)}${pill(item.status)}${item.what ? `<p class="what">${esc2(item.what)}</p>` : ""}<ul class="measures">${item.measures.map((m) => `<li>${esc2(m)}</li>`).join("")}</ul>${item.checked ? `<p class="checked">${esc2(item.checked)}</p>` : ""}${extras(item)}${creditLine(item.credit)}${item.notice ? `<p class="credit">${esc2(item.notice)}</p>` : ""}${links(item)}</div></article>`;
}
__name(showcaseCard, "showcaseCard");
function recipeCard(r) {
  const checked2 = [when(r.checkedAt) && `Checked ${when(r.checkedAt)}`, version(r.dutchman)].filter(Boolean).join(" \xB7 ");
  return `<article class="card">${picture(r, `${r.title}: the design`)}<div class="body"><p class="program">Fixture recipe</p>${title(r)}${r.what ? `<p class="what">${esc2(r.what)}</p>` : ""}<ul class="results">${r.lines.map((l) => `<li>${pill(l.word)} ${esc2(l.text)}</li>`).join("")}</ul>${checked2 ? `<p class="checked">${esc2(checked2)}</p>` : ""}${links(r)}</div></article>`;
}
__name(recipeCard, "recipeCard");
function key(counts2, fixtures = false) {
  const st = (fixtures ? [...KEY_STATUS, ["none", "no result from this program yet."]] : KEY_STATUS).filter(([k]) => counts2[k] || k !== "placed" && !(fixtures && k === "placed")).map(([k, text]) => `<li>${pill(k)} ${esc2(text)}${counts2[k] != null ? ` <span class="count">${counts2[k]}</span>` : ""}</li>`).join("");
  const ms = KEY_MEASURES.map(([k, text]) => `<li><strong>${esc2(k)}</strong>: ${esc2(text)}</li>`).join("");
  return `<details class="key" open><summary>Key</summary><div class="keycols"><ul>${st}</ul><ul>${ms}</ul></div></details>`;
}
__name(key, "key");
var PROGRAMS = ["Fusion", "Inventor", "SolidWorks", "Solid Edge", "FreeCAD", "Onshape"];
function filters(base, items, program) {
  const has2 = /* @__PURE__ */ __name((it, p) => keep(p)(it), "has");
  const names = [...PROGRAMS, ...new Set(items.flatMap((i) => i.programs ?? [i.program]).filter((p) => !PROGRAMS.includes(p)))].filter((p) => items.some((i) => has2(i, p)));
  return `<nav class="filters" aria-label="Filter by source program">${["", ...names].map((p) => `<a href="${base}${p ? `?program=${encodeURIComponent(p)}` : ""}"${p === program ? ' aria-current="page"' : ""}>${esc2(p || "All")} <span>${p ? items.filter((i) => has2(i, p)).length : items.length}</span></a>`).join("")}</nav>`;
}
__name(filters, "filters");
var keep = /* @__PURE__ */ __name((program) => (i) => !program || i.program === program || (i.lines ? i.lines.some((l) => l.program === program && l.word !== "none") : i.programs?.includes(program)), "keep");
function renderHome(cards, program = "", score = {}, designs = {}, demo = []) {
  const show = showcaseItems(cards, designs, demo), recipes = recipeCards(score, designs);
  const counts2 = {};
  for (const i of show) counts2[i.status] = (counts2[i.status] ?? 0) + 1;
  const s = show.filter(keep(program));
  const results = recipes.flatMap((r) => r.lines).filter((l) => l.word !== "none");
  const tally = Object.entries(results.reduce((a, l) => ({ ...a, [l.word]: (a[l.word] ?? 0) + 1 }), {})).sort((a, b) => b[1] - a[1]);
  const body2 = `<h1>Designs in Dutchman</h1><p class="lead">Every public design Dutchman converts, with its numbers. Pictures: <a href="/gallery">Gallery</a>. Small test designs in every CAD program: <a href="/fixtures">Fixtures</a>.</p>${key(counts2)}${filters("/", show, program)}
<section><h2>Showcase models <small>${s.length}</small></h2>${s.length ? `<div class="grid">${s.map(showcaseCard).join("")}</div>` : `<p class="empty">None from ${esc2(program)} yet.</p>`}</section>
<section><h2>Fixture recipes <small>${recipes.length}</small></h2><p class="note">${recipes.length} small test designs, each built in several CAD programs: ${results.length} program results so far${tally.length ? ` (${tally.map(([w, n]) => `${n} ${STATUS_WORDS[w].toLowerCase()}`).join(", ")})` : ""}. <a href="/fixtures">See every recipe \u2192</a></p></section>
<footer><p>This page shows Dutchman's conversion progress on designs people chose to share, plus public showcase models. Every design is private unless its owner turns sharing on.</p><p>To share yours, open your private progress page using the link on Dutchy's card or from /progress in Discord, and turn on "Show on the public tracker".</p><p>Compact table: <a href="/scoreboard/">Scoreboard</a>.</p></footer>`;
  return page(body2, "designs");
}
__name(renderHome, "renderHome");
function renderFixtures(score = {}, designs = {}, program = "") {
  const recipes = recipeCards(score, designs);
  const counts2 = {};
  for (const r of recipes) for (const l of r.lines) if (l.word !== "none") counts2[l.word] = (counts2[l.word] ?? 0) + 1;
  const visible = recipes.filter(keep(program));
  const body2 = `<h1>Fixtures</h1><p class="lead">Every fixture recipe once: a small test design, built by volunteers in each CAD program, and how Dutchman converts each program's file. Private files count as results only; their files are never shown. Compact table: <a href="/scoreboard/">Scoreboard</a>.</p>${key(counts2, true)}${filters("/fixtures", recipes, program)}${score.unavailable ? `<p class="note">Fixture results are temporarily unavailable.</p>` : ""}${visible.length ? `<div class="grid small">${visible.map(recipeCard).join("")}</div>` : `<p class="empty">No recipes${program ? ` with a ${esc2(program)} result` : ""} yet.</p>`}`;
  return page(body2, "fixtures");
}
__name(renderFixtures, "renderFixtures");
function renderShowcase(cards, program = "", designs = {}, demo = []) {
  const all = showcaseItems(cards, designs, demo).filter((i) => i.sc || i.original);
  const visible = all.filter(keep(program));
  const counts2 = {};
  for (const i of all) counts2[i.status] = (counts2[i.status] ?? 0) + 1;
  let n = 0;
  const boxes = [];
  const shot = /* @__PURE__ */ __name((src, alt, caption) => {
    const id = `g${++n}`;
    boxes.push(`<div class="lightbox" id="${id}" role="dialog" aria-label="${esc2(alt)}"><a class="close" href="#top" aria-label="Close">\xD7</a><img src="${esc2(src)}" alt="${esc2(alt)}" loading="lazy"><p>${esc2(alt)}</p></div>`);
    return `<figure><a href="#${id}"><img src="${esc2(src)}" alt="${esc2(alt)}" loading="lazy"></a>${caption ? `<figcaption>${esc2(caption)}</figcaption>` : ""}</figure>`;
  }, "shot");
  const items = visible.map((i) => {
    const pics = i.sc && i.original ? `<div class="shots two">${shot(i.original, `${i.title}: the original`, `Original (${i.program}'s saved geometry)`)}${shot(i.sc, `${i.title}: Dutchman, rebuilt from history`, "Dutchman (rebuilt from history)")}</div>` : `<div class="shots">${shot(i.sc || i.original, `${i.title}${i.sc ? ": in SolidCraft after Dutchman" : ": the original"}`, i.pictureNote ?? (i.sc ? null : "Original \xB7 SolidCraft picture coming"))}</div>`;
    return `<article class="card wide${i.sc && i.original ? " pairwide" : ""}">${pics}<div class="body"><p class="program">${esc2(i.program)}</p>${title(i)}${pill(i.status)}${i.what ? `<p class="what">${esc2(i.what)}</p>` : ""}<ul class="measures">${i.measures.map((m) => `<li>${esc2(m)}</li>`).join("")}</ul>${i.checked ? `<p class="checked">${esc2(i.checked)}</p>` : ""}${extras(i)}${creditLine(i.credit)}${i.notice ? `<p class="credit">${esc2(i.notice)}</p>` : ""}${links(i)}</div></article>`;
  }).join("");
  const body2 = `<h1 id="top">Gallery</h1><p class="lead">What Dutchman can do, in pictures: real public designs converted to SolidCraft. Click a picture to enlarge it. The numbers for every design are on <a href="/">Designs</a>.</p>${key(counts2)}${filters("/gallery", all, program)}${visible.length ? `<div class="grid wide">${items}</div>` : `<p class="empty">No pictures${program ? ` from ${esc2(program)}` : ""} yet.</p>`}${boxes.join("")}`;
  return page(body2, "gallery");
}
__name(renderShowcase, "renderShowcase");
function page(body2, current) {
  const tab = /* @__PURE__ */ __name((href, name, id) => `<a href="${href}"${current === id ? ' aria-current="page"' : ""}>${name}</a>`, "tab");
  return `<!doctype html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><meta name="referrer" content="no-referrer"><title>${{ gallery: "Gallery", fixtures: "Fixtures" }[current] ?? "Designs"} \xB7 Dutchman progress</title><style>
:root{color-scheme:light dark;--bg:#f6f7f5;--panel:#fff;--fg:#1d2321;--muted:#56615d;--line:#d9dfdb;--accent:#1f6f5c;--soft:#eef2ef;--full:#1e7a3c;--partial:#1f5f9e;--geometry:#8a6100;--placed:#5b4b9a;--failing:#b3261e;--pending:#56615d}
@media(prefers-color-scheme:dark){:root{--bg:#141816;--panel:#1d2321;--fg:#e8ecea;--muted:#a3ada9;--line:#323a37;--accent:#5fbf9f;--soft:#252e29;--full:#6fd08f;--partial:#7db4ec;--geometry:#e0b44a;--placed:#b4a6f0;--failing:#ff8a80;--pending:#a3ada9}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--fg);font:16px/1.55 system-ui,sans-serif}main{max-width:1280px;margin:auto;padding:24px 24px 56px;overflow-wrap:anywhere}a{color:var(--accent);text-underline-offset:3px}
.top{display:flex;flex-wrap:wrap;justify-content:space-between;gap:12px;align-items:center;border-bottom:1px solid var(--line);padding-bottom:16px;margin-bottom:28px}.brand{font-weight:750;text-decoration:none;font-size:1.15rem}.tabs{display:flex;gap:18px;flex-wrap:wrap}.tabs a[aria-current]{font-weight:700;text-decoration:none;border-bottom:2px solid var(--accent)}
h1{font-size:clamp(28px,4vw,40px);line-height:1.15;margin:8px 0 8px}h2{font-size:22px;margin:36px 0 12px}h2 small{color:var(--muted);font-weight:500;font-size:16px}.lead{color:var(--muted);font-size:18px;margin:0 0 20px;max-width:80ch}.note{color:var(--muted);max-width:80ch}
.key{background:var(--panel);border:1px solid var(--line);border-radius:10px;padding:12px 16px;margin:16px 0}.key summary{font-weight:700;cursor:pointer}.keycols{display:grid;grid-template-columns:1fr 1fr;gap:8px 32px}.key ul{list-style:none;padding:0;margin:8px 0}.key li{padding:4px 0}.count{color:var(--muted);font-size:14px}
.pill{display:inline-block;align-self:flex-start;font-weight:650;font-size:14px;line-height:1.3;padding:2px 10px;border-radius:999px;border:1.5px solid currentColor;margin-right:6px}.pill.full{color:var(--full)}.pill.partial{color:var(--partial)}.pill.geometry{color:var(--geometry)}.pill.placed{color:var(--placed)}.pill.failing{color:var(--failing)}.pill.pending{color:var(--pending)}.pill.none{color:var(--muted);border-color:transparent}
.filters{display:flex;flex-wrap:wrap;gap:8px;margin:20px 0}.filters a{border:1px solid var(--line);border-radius:999px;padding:6px 14px;text-decoration:none;font-size:15px}.filters a[aria-current]{background:var(--accent);color:var(--bg);border-color:var(--accent)}.filters span{margin-left:6px}
.grid{display:grid;grid-template-columns:repeat(3,minmax(0,1fr));gap:20px}.grid.wide{grid-template-columns:repeat(2,minmax(0,1fr));gap:28px}.grid.wide .pairwide{grid-column:1/-1}.card{min-width:0;background:var(--panel);border:1px solid var(--line);border-radius:12px;overflow:hidden;display:flex;flex-direction:column}
.pic{aspect-ratio:16/10;background:var(--soft);border-bottom:1px solid var(--line);display:flex;align-items:center;justify-content:center}.pic img{width:100%;height:100%;object-fit:contain;display:block}.pic.none span{color:var(--muted)}
.body{padding:16px 18px 18px;display:flex;flex-direction:column;gap:6px;flex:1}.program{text-transform:uppercase;letter-spacing:.08em;font-size:12px;font-weight:700;color:var(--muted);margin:0}.card h3{font-size:20px;line-height:1.3;margin:0 0 4px}.card h3 a{color:inherit}.card h3 a:hover{color:var(--accent)}.what{margin:4px 0;color:var(--muted)}
.measures,.results{list-style:none;padding:0;margin:6px 0}.measures li,.results li{padding:3px 0}.results .pill{font-size:12px;padding:1px 8px}.known{margin:2px 0;font-size:14px}.checked,.credit{color:var(--muted);font-size:14px;margin:2px 0}.links{display:flex;flex-wrap:wrap;gap:16px;margin:auto 0 0;padding-top:8px;font-weight:600}
.shots{display:grid;grid-template-columns:1fr;gap:1px;background:var(--line)}.shots.two{grid-template-columns:1fr 1fr}.shots figure{margin:0;background:var(--soft)}.shots a{display:block}.shots img{width:100%;aspect-ratio:16/10;object-fit:contain;display:block}.shots figcaption{font-size:14px;color:var(--muted);text-align:center;padding:6px}
.lightbox{display:none}.lightbox:target{display:flex;position:fixed;inset:0;z-index:10;background:rgba(0,0,0,.88);flex-direction:column;align-items:center;justify-content:center;padding:48px 12px 12px}.lightbox img{max-width:100%;max-height:calc(100vh - 110px);object-fit:contain;background:#fff;border-radius:6px}.lightbox p{color:#eee;margin:10px 0 0;text-align:center}.lightbox .close{position:absolute;top:8px;right:18px;color:#fff;font-size:38px;text-decoration:none;line-height:1}
footer{border-top:1px solid var(--line);margin-top:40px;padding-top:16px;color:var(--muted);font-size:14px}
@media(max-width:1000px){.grid{grid-template-columns:repeat(2,minmax(0,1fr))}.grid.wide{grid-template-columns:minmax(0,1fr)}}
@media(max-width:600px){main{padding:16px 14px 40px}.grid{grid-template-columns:minmax(0,1fr)}.keycols{grid-template-columns:1fr}.shots.two{grid-template-columns:1fr}}
</style></head><body><main><header class="top"><a class="brand" href="/">Dutchman / Progress</a><nav class="tabs" aria-label="Pages">${tab("/", "Designs", "designs")}${tab("/gallery", "Gallery", "gallery")}${tab("/fixtures", "Fixtures", "fixtures")}<a href="/scoreboard/">Scoreboard \u2197</a></nav></header>${body2}</main></body></html>`;
}
__name(page, "page");

// src/worker.js
var PROGRESS_HOST = "progress.dutchmancad.xyz";
var PORTAL_HOST = "fixtures.dutchmancad.xyz";
var LEGACY_HOST = "portal.dutchmancad.xyz";
var BASE = `https://${PROGRESS_HOST}`;
function moved(u, method) {
  if (method !== "GET" && method !== "HEAD") return null;
  if (u.hostname === PROGRESS_HOST && (["/", "/tracker", "/gallery", "/fixtures", "/scoreboard"].includes(u.pathname) || u.pathname.startsWith("/scoreboard/") || u.pathname.startsWith("/d/"))) return null;
  const progress = u.pathname.startsWith("/s/") || u.pathname.startsWith("/d/");
  if (u.pathname.startsWith("/api/")) return null;
  const want = progress ? PROGRESS_HOST : PORTAL_HOST;
  if (u.hostname === want) return null;
  if (u.hostname !== LEGACY_HOST && u.hostname !== PROGRESS_HOST && u.hostname !== PORTAL_HOST)
    return null;
  return `https://${want}${u.pathname}${u.search}`;
}
__name(moved, "moved");
var privacy = {
  "X-Robots-Tag": "noindex, nofollow",
  "Cache-Control": "private, no-store",
  "Referrer-Policy": "no-referrer"
};
var json = /* @__PURE__ */ __name((v, status = 200) => Response.json(v, { status, headers: { "Cache-Control": "no-store" } }), "json");
var error = /* @__PURE__ */ __name((message, status = 400) => json({ error: message }, status), "error");
async function equal(a, b) {
  const digest = /* @__PURE__ */ __name(async (s) => new Uint8Array(
    await crypto.subtle.digest("SHA-256", new TextEncoder().encode(s))
  ), "digest");
  const [x, y] = await Promise.all([digest(a), digest(b)]);
  let diff = 0;
  for (let i = 0; i < x.length; i++) diff |= x[i] ^ y[i];
  return diff === 0;
}
__name(equal, "equal");
var token = /* @__PURE__ */ __name(() => btoa(String.fromCharCode(...crypto.getRandomValues(new Uint8Array(32)))).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, ""), "token");
function identity(v) {
  if (v.kind === "pair" && Number.isSafeInteger(v.pair) && v.pair > 0)
    return String(v.pair);
  if (v.kind === "project" && typeof v.slug === "string" && /^[a-z0-9-]{1,40}$/.test(v.slug))
    return v.slug;
  throw Error("kind/pair/slug: invalid card identity");
}
__name(identity, "identity");
async function body(req, max) {
  const reader = req.body?.getReader();
  if (!reader) throw Error("body: required");
  let size = 0;
  const chunks = [];
  for (; ; ) {
    const { done, value } = await reader.read();
    if (done) break;
    size += value.length;
    if (size > max) {
      await reader.cancel();
      throw Error("body: exceeds size limit");
    }
    chunks.push(value);
  }
  const bytes2 = new Uint8Array(size);
  let at = 0;
  for (const c of chunks) {
    bytes2.set(c, at);
    at += c.length;
  }
  try {
    return JSON.parse(new TextDecoder().decode(bytes2));
  } catch {
    throw Error("body: invalid JSON");
  }
}
__name(body, "body");
function canonical(v) {
  return JSON.stringify(
    v,
    (_, x) => x && typeof x === "object" && !Array.isArray(x) ? Object.fromEntries(
      Object.entries(x).sort(([a], [b]) => a.localeCompare(b))
    ) : x
  );
}
__name(canonical, "canonical");
var rows = /* @__PURE__ */ __name(async (stmt) => (await stmt.all()).results, "rows");
var history = /* @__PURE__ */ __name(async (db, c) => (await rows(
  db.prepare("SELECT json FROM snapshots WHERE card=? ORDER BY id").bind(c)
)).map((r) => JSON.parse(r.json)), "history");
var worker_default2 = {
  async fetch(req, env) {
    const u = new URL(req.url), path = u.pathname;
    const to = moved(u, req.method);
    if (to) return Response.redirect(to, 301);
    if (u.hostname === PROGRESS_HOST && (["/", "/tracker", "/gallery", "/fixtures"].includes(path) || path.startsWith("/d/")) && (req.method === "GET" || req.method === "HEAD")) {
      const regs = await rows(env.DB.prepare(
        "SELECT kind,key,title,public,public_title,show_name,public_name,has_step,file_name FROM registrations WHERE public=1 OR kind='project' ORDER BY kind,key,created,token"
      ));
      const recent = /* @__PURE__ */ new Map();
      for (const s of await rows(env.DB.prepare(
        "SELECT card,json FROM (SELECT card,json,id,ROW_NUMBER() OVER (PARTITION BY card ORDER BY id DESC) AS n FROM snapshots WHERE card IN (SELECT kind || ':' || key FROM registrations WHERE public=1 OR kind='project')) WHERE n<=2 ORDER BY card,id"
      ))) {
        if (!recent.has(s.card)) recent.set(s.card, []);
        recent.get(s.card).push(JSON.parse(s.json));
      }
      const seen = /* @__PURE__ */ new Set();
      const cards = regs.filter((r) => {
        const identity2 = `${r.kind}:${r.key}`;
        if (seen.has(identity2)) return false;
        seen.add(identity2);
        return true;
      }).map((reg) => ({ reg, history: recent.get(`${reg.kind}:${reg.key}`) ?? [] }));
      cards.sort((a, b) => (Date.parse(b.history.at(-1)?.measured_at) || 0) - (Date.parse(a.history.at(-1)?.measured_at) || 0));
      const [score, designs, demo] = await Promise.all([publicScoreboard(), publicDesigns(), publicDemo()]);
      let html;
      if (path.startsWith("/d/")) {
        const item = [...galleryCards(cards, designs), ...fixtureCards(score)].find((c) => c.url === path);
        if (!item) return new Response(req.method === "HEAD" ? null : "Design not found", {
          status: 404,
          headers: { "Cache-Control": "no-store" }
        });
        const links2 = Object.fromEntries((await rows(env.DB.prepare("SELECT * FROM loss_links"))).map((l) => [l.code, l]));
        html = renderDetail(item, links2);
      } else if (path === "/gallery") html = renderShowcase(cards, u.searchParams.get("program") ?? "", designs, demo);
      else if (path === "/fixtures") html = renderFixtures(score, designs, u.searchParams.get("program") ?? "");
      else html = renderHome(cards, u.searchParams.get("program") ?? "", score, designs, demo);
      return new Response(req.method === "HEAD" ? null : html, {
        headers: { "Cache-Control": "no-store", "Content-Type": "text/html; charset=utf-8" }
      });
    }
    if (path.startsWith("/s/")) {
      const missing = /* @__PURE__ */ __name(() => worker_default.fetch(req), "missing");
      const match = /^\/s\/([A-Za-z0-9_-]{43})(\/public)?$/.exec(path);
      const t = match?.[1];
      const settings = match?.[2] && req.method === "POST";
      if (!match || !settings && (req.method !== "GET" || match[2]))
        return missing();
      const r = await env.DB.prepare(
        "SELECT * FROM registrations WHERE token=?"
      ).bind(t).first();
      if (!r || !await equal(t, r.token)) return missing();
      if (settings) {
        const origin = req.headers.get("Origin");
        let sameOrigin = origin === BASE;
        if (origin === null) {
          try {
            sameOrigin = new URL(req.headers.get("Referer")).origin === BASE;
          } catch {
          }
        }
        const formError = /* @__PURE__ */ __name((message, status = 400) => Response.json({ error: message }, {
          status,
          headers: privacy
        }), "formError");
        if (u.origin !== BASE || !sameOrigin) return formError("cross-origin form refused", 403);
        if (r.kind !== "pair") return formError("pair settings only", 400);
        if (req.headers.get("Content-Type")?.split(";")[0] !== "application/x-www-form-urlencoded")
          return formError("expected form", 400);
        try {
          const v = publicSettings(await req.formData());
          await env.DB.prepare(
            "UPDATE registrations SET public=?,public_title=?,show_name=?,public_name=?,public_since=CASE WHEN ?=0 THEN NULL ELSE COALESCE(public_since,?) END WHERE token=?"
          ).bind(
            Number(v.public),
            v.title,
            Number(v.show_name),
            v.name,
            Number(v.public),
            (/* @__PURE__ */ new Date()).toISOString(),
            t
          ).run();
          return new Response(null, { status: 303, headers: { ...privacy, Location: `/s/${t}` } });
        } catch (e) {
          return formError(e.message);
        }
      }
      const links2 = Object.fromEntries(
        (await rows(env.DB.prepare("SELECT * FROM loss_links"))).map((l) => [
          l.code,
          l
        ])
      );
      return new Response(
        render(r, await history(env.DB, `${r.kind}:${r.key}`), links2),
        { headers: { ...privacy, "Content-Type": "text/html; charset=utf-8" } }
      );
    }
    const routes = {
      "/api/progress/register": ["POST", "READ_SECRET"],
      "/api/progress/snapshot": ["POST", "PUSH_SECRET"],
      "/api/progress/cards": ["GET", "READ_SECRET"],
      "/api/progress/ack": ["POST", "READ_SECRET"],
      "/api/progress/loss-links": ["PUT", "PUSH_SECRET"]
    };
    if (!routes[path]) return worker_default.fetch(req);
    const [method, secret] = routes[path];
    const auth = req.headers.get("Authorization") || "";
    if (!env[secret] || !await equal(auth, `Bearer ${env[secret]}`))
      return error("unauthorized", 401);
    if (req.method !== method) return error("method not allowed", 405);
    const db = env.DB;
    try {
      if (path.endsWith("/cards")) {
        const regs = await rows(
          db.prepare(
            "SELECT * FROM registrations ORDER BY kind,key,discord_user_id"
          )
        );
        const recent = /* @__PURE__ */ new Map();
        for (const s of await rows(
          db.prepare(
            "SELECT card,json FROM (SELECT card,json,id,ROW_NUMBER() OVER (PARTITION BY card ORDER BY id DESC) AS n FROM snapshots) WHERE n<=2 ORDER BY card,id"
          )
        )) {
          if (!recent.has(s.card)) recent.set(s.card, []);
          recent.get(s.card).push(JSON.parse(s.json));
        }
        const cards = [], projects = [];
        for (const r of regs)
          (r.kind === "pair" ? cards : projects).push(
            card(r, recent.get(`${r.kind}:${r.key}`) ?? [])
          );
        const events = (await rows(
          db.prepare(
            "SELECT * FROM events WHERE delivered_at IS NULL ORDER BY id"
          )
        )).map((e) => ({
          id: e.id,
          card: e.card,
          discord_user_id: e.discord_user_id,
          milestone: e.milestone,
          text_numbers: JSON.parse(e.numbers),
          at: e.at
        }));
        return json({ cards, projects, events });
      }
      const v = await body(req, 9 * 1024 * 1024);
      const now = (/* @__PURE__ */ new Date()).toISOString();
      if (path.endsWith("/register")) {
        bounded(v, "registration");
        const key2 = identity(v);
        if (typeof v.discord_user_id !== "string" || !v.discord_user_id)
          throw Error("discord_user_id: required string");
        if (v.kind === "pair") {
          for (const k of ["file_name", "received"])
            if (typeof v[k] !== "string" || !v[k])
              throw Error(`${k}: required string`);
          if (typeof v.has_step !== "boolean")
            throw Error("has_step: required boolean");
          if (v.step_name !== null && typeof v.step_name !== "string")
            throw Error("step_name: expected string or null");
          iso(v.received, "received");
          const existing = await rows(
            db.prepare(
              "SELECT has_step FROM registrations WHERE kind='pair' AND key=?"
            ).bind(key2)
          );
          if (existing.some((r2) => !!r2.has_step !== v.has_step))
            return error("has_step: disagrees with registration", 409);
          const latest = await history(db, `pair:${key2}`);
          if (latest.length && latest.at(-1).steps.step_match.has_step !== v.has_step)
            return error("has_step: disagrees with snapshot", 409);
        } else if (typeof v.title !== "string" || !v.title)
          throw Error("title: required string");
        await db.prepare(
          "INSERT OR IGNORE INTO registrations (kind,key,discord_user_id,token,file_name,step_name,title,received,has_step,created) VALUES (?,?,?,?,?,?,?,?,?,?)"
        ).bind(
          v.kind,
          key2,
          v.discord_user_id,
          token(),
          v.file_name ?? null,
          v.step_name ?? null,
          v.title ?? null,
          v.received ?? null,
          v.kind === "pair" ? Number(v.has_step) : null,
          now
        ).run();
        const r = await db.prepare(
          "SELECT token FROM registrations WHERE kind=? AND key=? AND discord_user_id=?"
        ).bind(v.kind, key2, v.discord_user_id).first();
        return json({ token: r.token, url: `${BASE}/s/${r.token}` });
      }
      if (path.endsWith("/snapshot")) {
        const key2 = identity(v), c = `${v.kind}:${key2}`, s = validateSnapshot(v.kind, v.snapshot);
        if (v.kind === "pair" && String(s.submission) !== key2)
          throw Error("submission: differs from pair");
        const regs = await rows(
          db.prepare("SELECT * FROM registrations WHERE kind=? AND key=?").bind(v.kind, key2)
        );
        if (v.kind === "pair" && regs.some((r) => !!r.has_step !== s.steps.step_match.has_step))
          return error("has_step: disagrees with registration", 409);
        const text = canonical(s);
        const hash = Array.from(
          new Uint8Array(
            await crypto.subtle.digest(
              "SHA-256",
              new TextEncoder().encode(text)
            )
          ),
          (b) => b.toString(16).padStart(2, "0")
        ).join("");
        for (let attempt = 0; attempt < 5; attempt++) {
          const previous = await db.prepare(
            "SELECT id,json,hash FROM snapshots WHERE card=? ORDER BY id DESC LIMIT 1"
          ).bind(c).first();
          if (previous?.hash === hash)
            return new Response(null, { status: 204 });
          const write = crypto.randomUUID();
          const stmts = [
            db.prepare(
              "INSERT INTO snapshots (card,stored_at,json,hash,write_id) SELECT ?,?,?,?,? WHERE COALESCE((SELECT id FROM snapshots WHERE card=? ORDER BY id DESC LIMIT 1),0)=?"
            ).bind(c, now, text, hash, write, c, previous?.id ?? 0)
          ];
          for (const e of crossings(
            v.kind,
            previous ? JSON.parse(previous.json) : null,
            s
          ))
            for (const r of regs)
              stmts.push(
                db.prepare(
                  "INSERT INTO events (card,discord_user_id,milestone,numbers,at) SELECT ?,?,?,?,? WHERE EXISTS (SELECT 1 FROM snapshots WHERE write_id=?)"
                ).bind(
                  c,
                  r.discord_user_id,
                  e.milestone,
                  JSON.stringify(e.text_numbers),
                  s.measured_at,
                  write
                )
              );
          const result = await db.batch(stmts);
          if (result[0].meta.changes)
            return new Response(null, { status: 204 });
        }
        return error("snapshot: concurrent update, retry", 409);
      }
      if (path.endsWith("/ack")) {
        if (!Array.isArray(v.events) || v.events.length > 5e3 || v.events.some((id) => !Number.isSafeInteger(id) || id <= 0))
          throw Error("events: expected list of positive ids");
        if (v.events.length)
          await db.batch(
            v.events.map(
              (id) => db.prepare(
                "UPDATE events SET delivered_at=COALESCE(delivered_at,?) WHERE id=?"
              ).bind(now, id)
            )
          );
        return new Response(null, { status: 204 });
      }
      const links2 = validateLinks(v);
      await db.batch([
        db.prepare("DELETE FROM loss_links"),
        ...Object.entries(links2).map(
          ([k, l]) => db.prepare("INSERT INTO loss_links (code,title,url) VALUES (?,?,?)").bind(k, l.title, l.url)
        )
      ]);
      return new Response(null, { status: 204 });
    } catch (e) {
      return error(e.message);
    }
  }
};

// ../../../../.npm/_npx/c943b712072b77c4/node_modules/wrangler/templates/middleware/middleware-ensure-req-body-drained.ts
var drainBody = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } finally {
    try {
      if (request.body !== null && !request.bodyUsed) {
        const reader = request.body.getReader();
        while (!(await reader.read()).done) {
        }
      }
    } catch (e) {
      console.error("Failed to drain the unused request body.", e);
    }
  }
}, "drainBody");
var middleware_ensure_req_body_drained_default = drainBody;

// ../../../../.npm/_npx/c943b712072b77c4/node_modules/wrangler/templates/middleware/middleware-miniflare3-json-error.ts
function reduceError(e) {
  return {
    name: e?.name,
    message: e?.message ?? String(e),
    stack: e?.stack,
    cause: e?.cause === void 0 ? void 0 : reduceError(e.cause)
  };
}
__name(reduceError, "reduceError");
var jsonError = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } catch (e) {
    const error2 = reduceError(e);
    const body2 = JSON.stringify(error2);
    const headers = {
      "Content-Type": "application/json",
      "MF-Experimental-Error-Stack": "true"
    };
    const encoded = encodeURIComponent(body2);
    if (encoded.length <= 8192) {
      headers["MF-Experimental-Error-Stack-Payload"] = encoded;
    }
    return new Response(body2, { status: 500, headers });
  }
}, "jsonError");
var middleware_miniflare3_json_error_default = jsonError;

// .wrangler/tmp/bundle-hbl9ML/middleware-insertion-facade.js
var __INTERNAL_WRANGLER_MIDDLEWARE__ = [
  middleware_ensure_req_body_drained_default,
  middleware_miniflare3_json_error_default
];
var middleware_insertion_facade_default = worker_default2;

// ../../../../.npm/_npx/c943b712072b77c4/node_modules/wrangler/templates/middleware/common.ts
var __facade_middleware__ = [];
function __facade_register__(...args) {
  __facade_middleware__.push(...args.flat());
}
__name(__facade_register__, "__facade_register__");
function __facade_invokeChain__(request, env, ctx, dispatch, middlewareChain) {
  const [head, ...tail] = middlewareChain;
  const middlewareCtx = {
    dispatch,
    next(newRequest, newEnv) {
      return __facade_invokeChain__(newRequest, newEnv, ctx, dispatch, tail);
    }
  };
  return head(request, env, ctx, middlewareCtx);
}
__name(__facade_invokeChain__, "__facade_invokeChain__");
function __facade_invoke__(request, env, ctx, dispatch, finalMiddleware) {
  return __facade_invokeChain__(request, env, ctx, dispatch, [
    ...__facade_middleware__,
    finalMiddleware
  ]);
}
__name(__facade_invoke__, "__facade_invoke__");

// .wrangler/tmp/bundle-hbl9ML/middleware-loader.entry.ts
var __Facade_ScheduledController__ = class ___Facade_ScheduledController__ {
  constructor(scheduledTime, cron, noRetry) {
    this.scheduledTime = scheduledTime;
    this.cron = cron;
    this.#noRetry = noRetry;
  }
  scheduledTime;
  cron;
  static {
    __name(this, "__Facade_ScheduledController__");
  }
  #noRetry;
  noRetry() {
    if (!(this instanceof ___Facade_ScheduledController__)) {
      throw new TypeError("Illegal invocation");
    }
    this.#noRetry();
  }
};
function wrapExportedHandler(worker) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return worker;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  const fetchDispatcher = /* @__PURE__ */ __name(function(request, env, ctx) {
    if (worker.fetch === void 0) {
      throw new Error("Handler does not export a fetch() function.");
    }
    return worker.fetch(request, env, ctx);
  }, "fetchDispatcher");
  return {
    ...worker,
    fetch(request, env, ctx) {
      const dispatcher = /* @__PURE__ */ __name(function(type2, init) {
        if (type2 === "scheduled" && worker.scheduled !== void 0) {
          const controller = new __Facade_ScheduledController__(
            Date.now(),
            init.cron ?? "",
            () => {
            }
          );
          return worker.scheduled(controller, env, ctx);
        }
      }, "dispatcher");
      return __facade_invoke__(request, env, ctx, dispatcher, fetchDispatcher);
    }
  };
}
__name(wrapExportedHandler, "wrapExportedHandler");
function wrapWorkerEntrypoint(klass) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return klass;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  return class extends klass {
    #fetchDispatcher = /* @__PURE__ */ __name((request, env, ctx) => {
      this.env = env;
      this.ctx = ctx;
      if (super.fetch === void 0) {
        throw new Error("Entrypoint class does not define a fetch() function.");
      }
      return super.fetch(request);
    }, "#fetchDispatcher");
    #dispatcher = /* @__PURE__ */ __name((type2, init) => {
      if (type2 === "scheduled" && super.scheduled !== void 0) {
        const controller = new __Facade_ScheduledController__(
          Date.now(),
          init.cron ?? "",
          () => {
          }
        );
        return super.scheduled(controller);
      }
    }, "#dispatcher");
    fetch(request) {
      return __facade_invoke__(
        request,
        this.env,
        this.ctx,
        this.#dispatcher,
        this.#fetchDispatcher
      );
    }
  };
}
__name(wrapWorkerEntrypoint, "wrapWorkerEntrypoint");
var WRAPPED_ENTRY;
if (typeof middleware_insertion_facade_default === "object") {
  WRAPPED_ENTRY = wrapExportedHandler(middleware_insertion_facade_default);
} else if (typeof middleware_insertion_facade_default === "function") {
  WRAPPED_ENTRY = wrapWorkerEntrypoint(middleware_insertion_facade_default);
}
var middleware_loader_entry_default = WRAPPED_ENTRY;
export {
  __INTERNAL_WRANGLER_MIDDLEWARE__,
  middleware_loader_entry_default as default,
  equal
};
//# sourceMappingURL=worker.js.map
