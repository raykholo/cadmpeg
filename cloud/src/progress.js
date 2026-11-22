export const label = (k) => {
  const s = k.replace(/[_-]/g, " ");
  return s.charAt(0).toUpperCase() + s.slice(1);
};
function grouped(old, features, status) {
  const matches = (f) =>
    status === "mapped" ? f.status !== "blocked" : f.status === status;
  const before = new Map();
  for (const f of old || [])
    if (matches(f)) {
      const key = `${f.ordinal}:${f.kind}:${status === "mapped" ? f.name : ""}`;
      before.set(key, (before.get(key) || 0) + 1);
    }
  const kinds = new Map();
  for (const f of features)
    if (matches(f)) {
      const key = `${f.ordinal}:${f.kind}:${status === "mapped" ? f.name : ""}`;
      if (before.get(key)) before.set(key, before.get(key) - 1);
      else kinds.set(f.kind, (kinds.get(f.kind) || 0) + 1);
    }
  return [
    Array.from(kinds.values()).reduce((a, b) => a + b, 0),
    Array.from(kinds)
      .sort(([a], [b]) => a.localeCompare(b))
      .map(([k, n]) => label(k) + (n > 1 ? ` ×${n}` : ""))
      .join(", "),
  ];
}
// Producer's placed count includes assumed positions; only the remainder is confirmed.
export function placements(s) {
  const p = s?.steps.placements;
  return p
    ? { confirmed: p.placed - p.assumed, assumed: p.assumed, total: p.total }
    : null;
}
export function placementDone(s) {
  const p = placements(s);
  return (
    !!p &&
    p.confirmed === p.total &&
    (p.assumed === 0 || s.steps.step_match.status === "verified")
  );
}
export function changes(kind, old, s) {
  // "1 more feature maps", "3 more features map": the count decides the noun and the verb.
  const count = (n, verb) => `${n} ${n === 1 ? "feature" : "features"} ${n === 1 ? `${verb}s` : verb}`;
  if (kind === "project")
    return s.models.flatMap((m) => {
      const o = old?.models.find((x) => x.name === m.name)?.variants.main;
      const v = m.variants.main;
      const [n, k] = grouped(o?.features, v.features, "mapped");
      const delta = v.mapped - (o?.mapped || 0);
      return !old
        ? [`Now: ${m.name}: ${v.mapped} of ${count(v.total, "map")}`]
        : delta > 0
          ? [`${m.name}: ${delta} more ${count(delta, "map").replace(/^\d+ /, "")}${n ? ` (${k})` : ""}`]
          : [];
    });
  const [n, k] = grouped(old?.features, s.features, "rebuilt");
  const out = [];
  if (n) out.push(`${old ? `${n} more` : "Now:"} ${old ? count(n, "rebuild").replace(/^\d+ /, "") : count(n, "rebuild")}: ${k}`);
  // Nothing to count (a design that doesn't open yet) gets no "0 of 0" line.
  if (!old && !n && s.steps.history.total > 0)
    out.push(
      `Now: ${s.steps.history.rebuilt} of ${count(s.steps.history.total, "rebuild")}`,
    );
  if (s.steps.opens.ok && !old?.steps.opens.ok)
    out.push("Now opens in Dutchman");
  if (
    s.steps.step_match.status === "verified" &&
    old?.steps.step_match.status !== "verified"
  )
    out.push("Shape now matches your STEP");
  const p = placements(s),
    o = placements(old);
  if (
    p?.total > 0 &&
    placementDone(s) &&
    !(placementDone(old) && o.total === p.total)
  )
    out.push(`All ${p.total} parts confirmed in place`);
  if (
    s.dutchman.released &&
    !(old?.dutchman.released && old.dutchman.version === s.dutchman.version)
  )
    out.push(`Now in Dutchman ${s.dutchman.version}`);
  return out;
}
const thresholds = (n, total, ts) =>
  ts.filter((t) => total > 0 && n * 100 >= total * t).map((t) => `history${t}`);
export function milestones(kind, s) {
  if (!s) return kind === "pair" ? [] : {};
  if (kind === "project")
    return Object.fromEntries(
      s.models.map((m) => [
        m.name,
        thresholds(
          m.variants.main.mapped,
          m.variants.main.total,
          [50, 75, 90, 100],
        ),
      ]),
    );
  const out = [];
  if (s.steps.step_match.status === "verified") out.push("shape");
  if (placementDone(s)) out.push("placed");
  out.push(
    ...thresholds(
      s.steps.history.rebuilt,
      s.steps.history.total,
      [25, 50, 75, 100],
    ),
  );
  if (s.dutchman.released) out.push("released");
  return out;
}
export function crossings(kind, old, s) {
  const before = milestones(kind, old),
    after = milestones(kind, s);
  if (kind === "pair")
    return after
      .filter((x) => !before.includes(x))
      .map((milestone) => ({
        milestone,
        text_numbers: {
          rebuilt: s.steps.history.rebuilt,
          total: s.steps.history.total,
          model: null,
        },
      }));
  // A model that joins a card later starts where it is: arriving at 50% is not progress.
  // Only the very first snapshot announces what each model already reached.
  return s.models.flatMap((m) =>
    (old && !Object.hasOwn(before, m.name) ? [] : after[m.name] || [])
      .filter(
        (x) =>
          !(Object.hasOwn(before, m.name) ? before[m.name] : []).includes(x),
      )
      .map((milestone) => ({
        milestone,
        text_numbers: {
          mapped: m.variants.main.mapped,
          total: m.variants.main.total,
          model: m.name,
        },
      })),
  );
}
export function card(reg, history) {
  const s = history.at(-1),
    old = history.at(-2),
    kind = reg.kind;
  const common = {
    discord_user_id: reg.discord_user_id,
    url: `https://progress.dutchmancad.xyz/s/${reg.token}`,
    measured_at: s?.measured_at ?? null,
    milestones: milestones(kind, s),
    now: s ? (changes(kind, null, s)[0] ?? null) : null,
    latest_change: old ? (changes(kind, old, s)[0] ?? null) : null,
  };
  if (kind === "project")
    return {
      ...common,
      slug: reg.key,
      title: reg.title,
      models:
        s?.models.map((m) => {
          const v = m.variants.main;
          const b = [...v.blockers].sort((a, b) => b.count - a.count)[0];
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
            note: v.note ?? null,
          };
        }) || [],
    };
  return {
    ...common,
    pair: Number(reg.key),
    file: reg.file_name,
    has_step: !!reg.has_step,
    steps: s
      ? {
          received: true,
          opens: s.steps.opens.ok,
          step_match: s.steps.step_match.status,
          placements: placements(s),
          history: [s.steps.history.rebuilt, s.steps.history.total],
          released: s.dutchman.released ? s.dutchman.version : null,
        }
      : { received: true },
  };
}

// Shape checks use only visible-body measurements; legacy counts include hidden bodies.
// Failure takes precedence over history: no conversion result, zero converted bodies,
// failed_features > 0 (when reported), or a measured visible-body mismatch.
// Partial/missing history and bodies_ok < bodies_total never imply failure.
// Successful buckets, in order: Full history (nonzero rebuilt == total), Shape verified,
// history partial, Geometry only (zero rebuilt), then Shape not measured.
export function projectShape(model) {
  const v = model?.variants?.main;
  const measured = v?.bodies_visible_ok != null && v?.bodies_visible != null;
  const n = measured ? v.bodies_visible_ok : null;
  const total = measured ? v.bodies_visible : null;
  return { n, total, measured, verified: measured && total > 0 && n === total,
    // Never "not measured" when a number exists: fall back to all bodies (hidden ones included).
    text: measured ? `Shape: ${n} of ${total} visible bodies match the original within 0.1 mm`
      : v?.bodies_ok != null && v?.bodies_total > 0 ? `Shape: ${v.bodies_ok} of ${v.bodies_total} bodies match the original within 0.1 mm`
      : "Shape: not measured yet" };
}
export function galleryStatus(kind, s, model) {
  if (!s || (kind === "project" && !model)) return { status: "pending", statusText: "Not checked yet", n: 0, total: 0 };
  const v = model?.variants?.main;
  if (kind === "project") {
    const n = v?.rebuilt ?? 0, total = v?.total ?? 0;
    const shape = projectShape(model);
    const noResult = !v || (v.bodies_total == null && !shape.measured && !n && !v.placed && !v.features?.length);
    const failed = noResult || v.bodies_total === 0 || v.failed_features > 0 || (shape.measured && shape.n < shape.total);
    const status = failed ? "failing" : total > 0 && n === total ? "full" : shape.verified ? "shape" : n === 0 ? "geometry" : "unmeasured";
    return { status, statusText: { full: "Full history", shape: "Shape verified, history partial", geometry: "Geometry only", unmeasured: "Shape not measured", failing: "Failing" }[status], n, total };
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
