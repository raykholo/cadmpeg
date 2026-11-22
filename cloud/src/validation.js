// Pure validation: the same bounds and closed field sets as the home portal.
const bytes = (s) => new TextEncoder().encode(s).length;
export function bounded(v, p = "snapshot") {
  if (
    typeof v === "string" &&
    (bytes(v) > 2048 || /[\x00-\x1f\x7f-\x9f]/u.test(v))
  )
    throw Error(
      `${p}: string exceeds 2048 bytes or contains control characters`,
    );
  if (v && typeof v === "object") {
    if (Object.keys(v).length > 5000) throw Error(`${p}: exceeds 5000 entries`);
    for (const [k, x] of Object.entries(v)) {
      if (bytes(k) > 256) throw Error(`${p}: key exceeds 256 bytes`);
      bounded(x, `${p}.${k}`);
    }
  }
}
function obj(v, p, fields, optional = []) {
  if (!v || typeof v !== "object" || Array.isArray(v))
    throw Error(`${p}: expected object`);
  for (const k of Object.keys(v))
    if (!fields.includes(k)) throw Error(`${p}.${k}: unknown field`);
  for (const k of fields)
    if (!(k in v) && !optional.includes(k)) throw Error(`${p}.${k}: required`);
}
function type(v, p, t) {
  if (typeof v !== t) throw Error(`${p}: expected ${t}`);
}
function str(v, p, nonempty = false) {
  type(v, p, "string");
  if (nonempty && !v) throw Error(`${p}: empty`);
}
function num(v, p) {
  if (!Number.isInteger(v) || v < 0 || v > 4294967295)
    throw Error(`${p}: expected u32`);
}
function list(v, p) {
  if (!Array.isArray(v)) throw Error(`${p}: expected list`);
}
function choice(v, p, choices) {
  if (!choices.includes(v)) throw Error(`${p}: unsupported value`);
}
export function iso(v, p) {
  str(v, p);
  const m =
    /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d{1,9})?(?:Z|[+-](\d{2}):(\d{2}))$/.exec(
      v,
    );
  if (
    !m ||
    +m[1] < 1 ||
    +m[2] < 1 ||
    +m[2] > 12 ||
    +m[3] < 1 ||
    +m[3] > new Date(Date.UTC(+m[1], +m[2], 0)).getUTCDate() ||
    +m[4] > 23 ||
    +m[5] > 59 ||
    +m[6] > 59 ||
    +(m[7] || 0) > 23 ||
    +(m[8] || 0) > 59
  )
    throw Error(`${p}: invalid ISO time`);
}
function counts(v, p, fields, total = "total") {
  for (const k of fields) {
    num(v[k], `${p}.${k}`);
    if (k !== total && v[k] > v[total])
      throw Error(`${p}.${k}: exceeds ${total}`);
  }
}
function features(v, p, unique = true) {
  list(v, p);
  const seen = new Set();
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
export function validateSnapshot(kind, s) {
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
      "losses",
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
      ["placements"],
    );
    obj(s.steps.opens, "steps.opens", ["ok"]);
    type(s.steps.opens.ok, "steps.opens.ok", "boolean");
    obj(s.steps.converts, "steps.converts", ["ok", "mode"]);
    type(s.steps.converts.ok, "steps.converts.ok", "boolean");
    choice(s.steps.converts.mode, "steps.converts.mode", [
      "partial_history",
      "full_history",
      "geometry_only",
      "failed",
    ]);
    obj(s.steps.step_match, "steps.step_match", ["status", "has_step"]);
    type(s.steps.step_match.has_step, "steps.step_match.has_step", "boolean");
    choice(s.steps.step_match.status, "steps.step_match.status", [
      "verified",
      "partial",
      "mismatch",
      "not_checked",
    ]);
    if (s.steps.placements != null) {
      obj(s.steps.placements, "steps.placements", [
        "placed",
        "total",
        "assumed",
      ]);
      counts(s.steps.placements, "steps.placements", [
        "placed",
        "total",
        "assumed",
      ]);
    }
    if (
      s.steps.placements &&
      s.steps.placements.assumed > s.steps.placements.placed
    )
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
      "project",
    ], ["dutchman", "project"]);
    // The producer names its project (e.g. "railcore"); the card key stays authoritative.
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
        "dutchman_prs",
      ]);
      str(s.variants.stacked.description, "variants.stacked.description");
      str(s.variants.stacked.cadmpeg_branch, "variants.stacked.cadmpeg_branch");
      list(s.variants.stacked.dutchman_prs, "variants.stacked.dutchman_prs");
      s.variants.stacked.dutchman_prs.forEach((x) =>
        github(x, "variants.stacked.dutchman_prs"),
      );
    }
    list(s.models, "models");
    const names = new Set();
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
          extra,
        );
        counts(v, q, ["mapped", "total", "rebuilt"]);
        if ("failed_features" in v) num(v.failed_features, `${q}.failed_features`);
        // Parts that could not be placed (the producer's count; never more than the placements).
        if ("unplaced" in v) {
          num(v.unplaced, `${q}.unplaced`);
          if ("placements" in v && v.unplaced > v.placements) throw Error(`${q}.unplaced: more than placements`);
        }
        // Optional, from the convert lead's report: placements, parts that carry a timeline, which
        // number the card leads with, and a plain note. Each pair comes together or not at all.
        for (const [a, b] of [["placed", "placements"], ["parts_with_history", "parts_total"], ["bodies_visible_ok", "bodies_visible"]]) {
          if ((a in v) !== (b in v)) throw Error(`${q}.${a in v ? b : a}: required with ${a in v ? a : b}`);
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
function github(v, p) {
  str(v, p);
  if (!/^https:\/\/github\.com\/[^\s\\]+$/.test(v))
    throw Error(`${p}: expected https://github.com/...`);
}
export function validateLinks(v) {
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

// Form text is owner supplied; no identity or file metadata supplies a default.
export function publicSettings(form) {
  const text = (key, max) => {
    const value = form.get(key) ?? "";
    if (typeof value !== "string") throw Error(`${key}: expected text`);
    const clean = value.replace(/[\x00-\x1f\x7f-\x9f]/gu, "").trim();
    if ([...clean].length > max) throw Error(`${key}: at most ${max} characters`);
    return clean;
  };
  const flag = (key) => {
    const value = form.get(key);
    if (value !== null && value !== "on" && value !== "off")
      throw Error(`${key}: expected on or off`);
    return value === "on";
  };
  const result = {
    public: flag("public"),
    title: text("title", 60),
    show_name: flag("show_name"),
    name: text("name", 40),
  };
  if (result.public && !result.title) throw Error("title: required to show publicly");
  return result;
}
