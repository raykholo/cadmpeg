export function feature(ordinal, kind = "split_body", status = "rebuilt") {
  return {
    ordinal,
    name: `Feature ${ordinal}`,
    kind,
    status,
    reason: status === "rebuilt" ? "" : "Pending support",
    loss_codes: [],
  };
}
export function pair() {
  return {
    schema: "dutchman.submission-progress/1",
    submission: 297,
    sha256: "a".repeat(64),
    measured_at: "2026-11-18T22:30:00Z",
    trigger: "nightly",
    dutchman: { version: "0.2.11", commit: "abc", released: false },
    solidcraft: "0.44.1",
    steps: {
      opens: { ok: true },
      converts: { ok: true, mode: "partial_history" },
      step_match: { status: "not_checked", has_step: true },
      placements: null,
      history: { mapped: 70, rebuilt: 70, total: 197 },
    },
    features: [feature(1)],
    losses: [],
  };
}
export function project(mapped = 74) {
  const v = {
    mapped,
    total: 100,
    rebuilt: 50,
    bodies_ok: null,
    bodies_total: null,
    features: [feature(1), feature(1, "sketch", "geometry")],
    blockers: [
      { family: "unassigned", count: 2, owner: "unassigned", url: "" },
    ],
  };
  return {
    schema: "dutchman.railcore-progress/1",
    measured_at: "2026-11-18T22:30:00Z",
    solidcraft: "0.44.1",
    variants: {
      main: { commit: "abc", cadmpeg: "def" },
      stacked: {
        description: "Open fixes",
        cadmpeg_branch: "fix",
        dutchman_prs: ["https://github.com/dutchman-cad/dutchman/pull/690"],
      },
    },
    models: [
      {
        name: "Synthetic",
        variants: { main: v, stacked: { ...structuredClone(v), mapped: 80 } },
      },
    ],
  };
}
export const registration = {
  kind: "pair",
  pair: 297,
  discord_user_id: "123",
  file_name: "Design.f3z",
  step_name: "Design.step",
  has_step: true,
  received: "2026-11-18T00:00:00Z",
};
