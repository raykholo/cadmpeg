import { test } from "node:test";
import assert from "node:assert/strict";
import { validateSnapshot, validateLinks } from "../src/validation.js";
import { changes, milestones, crossings } from "../src/progress.js";
import { render } from "../src/render.js";
import {
  pair,
  project,
  feature,
  registration,
} from "../test-support/fixtures.mjs";
test("pair first Now, grouped changes, and milestones from numeric ratios", () => {
  const s = pair();
  assert.equal(validateSnapshot("pair", s), s);
  assert.match(changes("pair", null, s)[0], /^Now: /);
  const next = structuredClone(s);
  next.features.push(feature(2), feature(3), feature(4, "remove_body"));
  assert.equal(
    changes("pair", s, next)[0],
    "3 more features rebuild: Remove body, Split body ×2",
  );
  assert.deepEqual(milestones("pair", s), ["history25"]);
  assert.deepEqual(
    crossings("pair", null, s).map((e) => e.milestone),
    ["history25"],
  );
  assert.deepEqual(crossings("pair", s, next), []);
});
test("project source shape, null bodies, repeated ordinal, unlinked blockers, and 74→75", () => {
  const s = project(),
    next = project(75);
  validateSnapshot("project", s);
  assert.deepEqual(crossings("project", s, next), [
    {
      milestone: "history75",
      text_numbers: { mapped: 75, total: 100, model: "Synthetic" },
    },
  ]);
  next.models[0].variants.main.features.push(
    feature(3, "split_body", "geometry"),
  );
  assert.match(
    changes("project", s, next)[0],
    /1 more features map \(Split body\)/,
  );
  const html = render({ kind: "project", title: "RailCore" }, [s, next], {});
  assert.equal((html.match(/<section>/g) || []).length, 1);
  assert.match(html, /awaiting measurement/);
  assert.match(html, /With open fixes: 80\/100/);
  assert.doesNotMatch(html, /href=""|null\/null/);
});
test("validation names types, bounds, features and unknown fields", () => {
  for (const [mutate, field] of [
    [(s) => (s.schema = "bad"), "schema"],
    [(s) => (s.steps.history.rebuilt = 198), "history.rebuilt"],
    [(s) => (s.steps.opens.ok = 1), "opens.ok"],
    [(s) => (s.dutchman.extra = true), "dutchman.extra"],
    [(s) => (s.measured_at = "2026-02-30T00:00:00Z"), "measured_at"],
    [(s) => (s.features[0].reason = "why"), "reason"],
    [(s) => (s.features[0].loss_codes = Array(65).fill("x")), "loss_codes"],
    [(s) => s.features.push(feature(1)), "ordinal"],
    [(s) => (s.solidcraft = "x".repeat(2049)), "solidcraft"],
    [(s) => (s.features = Array(5001).fill(feature(2))), "features"],
  ]) {
    const s = pair();
    mutate(s);
    assert.throws(() => validateSnapshot("pair", s), new RegExp(field));
  }
  const p = project();
  p.models[0].variants.main.bodies_ok = 1;
  assert.throws(() => validateSnapshot("project", p), /bodies_total/);
  assert.throws(
    () => validateLinks({ x: { title: "Issue", url: "javascript:alert(1)" } }),
    /url/,
  );
});
test("pair HTML escapes names and loss links; no external assets", () => {
  const s = pair();
  s.features[0].name = "<script>alert(1)</script>";
  s.features[0].loss_codes = ["family.detail"];
  const html = render(
    { ...registration, kind: "pair", file_name: "<x>" },
    [s],
    { family: { title: "Support", url: "https://github.com/a/b/issues/1" } },
  );
  assert.match(html, /&lt;script&gt;/);
  assert.match(html, /Support/);
  assert.match(html, /prefers-color-scheme:dark/);
  assert.doesNotMatch(html, /<script|fonts.googleapis|<img|<link/);
});

test("pair rename preserves identity; project special model names and exact thresholds", () => {
  const s = pair(),
    next = structuredClone(s);
  next.features[0].name = "Renamed";
  assert.deepEqual(changes("pair", s, next), []);
  const p = project(90);
  p.models[0].name = "constructor";
  assert.deepEqual(
    crossings("project", null, p).map((e) => e.milestone),
    ["history50", "history75", "history90"],
  );
  p.models[0].variants.main.mapped = 100;
  assert.deepEqual(milestones("project", p).constructor, [
    "history50",
    "history75",
    "history90",
    "history100",
  ]);
  p.models.push({ ...structuredClone(p.models[0]), name: "Second" });
  const html = render({ kind: "project", title: "Synthetic" }, [p], {});
  assert.equal((html.match(/<section>/g) || []).length, 2);
});

test("29 placed including 21 assumed gives 8 confirmed and no placed milestone", () => {
  const s = pair();
  s.steps.placements = { placed: 29, total: 29, assumed: 21 };
  validateSnapshot("pair", s);
  assert.ok(!milestones("pair", s).includes("placed"));
  assert.ok(!changes("pair", null, s).some((line) => /All 29/.test(line)));
  let html = render(registration, [s], {});
  assert.match(html, /🟡 8 of 29 parts confirmed in place, 21 assumed/);
  s.steps.step_match.status = "verified";
  assert.ok(!milestones("pair", s).includes("placed"));
  html = render(registration, [s], {});
  assert.match(html, /🟡 8 of 29 parts confirmed in place, 21 assumed/);
  const done = structuredClone(s);
  done.steps.placements.assumed = 0;
  assert.ok(milestones("pair", done).includes("placed"));
  assert.ok(
    changes("pair", s, done).includes("All 29 parts confirmed in place"),
  );
  assert.match(
    render(registration, [done], {}),
    /✅ 29 of 29 parts confirmed in place, 0 assumed/,
  );
  done.steps.placements.placed = 1;
  done.steps.placements.assumed = 2;
  assert.throws(() => validateSnapshot("pair", done), /placements.assumed/);
});
test("a model added to a project later announces no milestones until it moves", () => {
  const s = project(60),
    next = project(60);
  const added = structuredClone(next.models[0]);
  added.name = "Added later";
  next.models.push(added);
  assert.deepEqual(crossings("project", s, next), []);
  const later = structuredClone(next);
  later.models[1].variants.main.mapped = 75;
  assert.deepEqual(
    crossings("project", next, later).map((e) => [e.text_numbers.model, e.milestone]),
    [["Added later", "history75"]],
  );
});
