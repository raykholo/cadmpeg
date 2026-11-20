import worker from "../src/worker.js";
import { database } from "./d1.mjs";
import { pair, project, registration } from "./fixtures.mjs";
export async function tracker() {
  const DB = database();
  const env = { DB, READ_SECRET: "read", PUSH_SECRET: "push" };
  const base = "https://progress.dutchmancad.xyz";
  const fetch = (path, init = {}) => worker.fetch(new Request(base + path, init), env);
  const api = async (path, value, secret = "read") => {
    const response = await fetch(`/api/progress/${path}`, {
      method: "POST", headers: { Authorization: `Bearer ${secret}` }, body: JSON.stringify(value),
    });
    if (!response.ok) throw Error(await response.text());
    return response.status === 204 ? null : response.json();
  };
  const owner = await api("register", { ...registration,
    file_name: "synthetic-confidential-file", step_name: "synthetic-private-reference",
    discord_user_id: "synthetic-private-viewer",
  });
  const sample = pair();
  sample.measured_at = "2026-11-18T22:30:00Z";
  sample.steps.placements = { placed: 9, total: 12, assumed: 2 };
  sample.losses = [{ code: "split_body.detail", count: 3 }];
  sample.features[0].name = "synthetic-private-feature";
  await api("snapshot", { kind: "pair", pair: sample.submission, snapshot: sample }, "push");
  await api("register", { kind: "project", slug: "railcore", title: "RailCore", discord_user_id: "synthetic-project-viewer" });
  const sampleProject = project();
  sampleProject.measured_at = "2026-11-18T21:00:00Z";
  Object.assign(sampleProject.models[0].variants.main, { placed: 8, placements: 10, note: "Some parts still need editable history." });
  await api("snapshot", { kind: "project", slug: "railcore", snapshot: sampleProject }, "push");
  const settings = (values = {}, headers = { Origin: base }) => fetch(`/s/${owner.token}/public`, {
    method: "POST", headers,
    body: new URLSearchParams({ title: "Shared assembly", name: '<Sample & "owner">', ...values }),
  });
  return { DB, fetch, api, owner, settings, sample, sampleProject, env };
}
