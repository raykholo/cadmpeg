//! SolidWorks recipe checks. Missing exact measurements are never replaced by mesh estimates.
use super::*;

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
pub struct Sheet {
    pub thickness: Option<f64>,
    pub bend_radius: Option<f64>,
    pub k_factor: Option<f64>,
    /// Preserve differing active values so a visible wrong bend is still a mismatch.
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub bend_radii: Vec<f64>,
    #[serde(default, skip_serializing_if = "Vec::is_empty")]
    pub k_factors: Vec<f64>,
    #[serde(default)]
    pub bend_radius_incomplete: bool,
    #[serde(default)]
    pub k_factor_incomplete: bool,
}

#[derive(Clone, Debug, Default, Serialize, Deserialize)]
pub struct Readings {
    /// File and reader supplying the stored geometry. Absent on historical rows.
    #[serde(default, skip_serializing_if = "Option::is_none")]
    pub source: Option<String>,
    pub volume: Option<f64>,
    pub bbox: Option<[[f64; 3]; 2]>,
    pub bodies: usize,
    pub faces: usize,
    pub sheet: Sheet,
}
impl Readings {
    pub fn measured(&self) -> Option<Measured> {
        Some(Measured {
            volume: self.volume?,
            bbox: self.bbox?,
            bodies: self.bodies,
            faces: self.faces,
        })
    }
}

/// Historical complete native readings predate explicit provenance.
fn native(r: &Readings) -> bool {
    r.source.as_deref() == Some("native:cadmpeg")
        || (r.source.is_none() && r.measured().is_some() && r.faces > 0)
}

/// Preserve stable geometry, refresh sheet settings, and judge against today's content.
/// `None` means none of the persisted result fields changed (reader logs do not count).
pub fn refresh(
    old: Option<&Outcome>,
    mut new: Outcome,
    id: &str,
    expected: Option<&Expect>,
    made: u32,
    history: &crate::changes::History,
) -> Option<Outcome> {
    if let Some(old) = old {
        let keep = old.solidworks.as_ref().is_some_and(|r| native(r) && r.measured().is_some())
            && !new.solidworks.as_ref().is_some_and(native)
            || match (&old.measured, &new.measured) {
                (Some(a), Some(b)) => super::measurements_same(a, b),
                _ => false,
            };
        if keep {
            if let Some(stored) = &old.solidworks {
                let mut r = new.solidworks.take().unwrap_or_else(|| stored.clone());
                r.volume = stored.volume;
                r.bbox = stored.bbox;
                r.bodies = stored.bodies;
                r.faces = stored.faces;
                r.source = stored.source.clone();
                new.solidworks = Some(r);
                new.measured = old.measured.clone();
            }
        }
    }
    if let Some(r) = &new.solidworks {
        (new.verdict, new.summary, new.notes) = judge(id, r, expected, made, history);
        new.measured = r.measured();
    }
    let fields = |o: &Outcome| serde_json::json!({
        "verdict": o.verdict, "summary": o.summary, "notes": o.notes,
        "measured": o.measured, "solidworks": o.solidworks,
    });
    if old.is_some_and(|old| fields(old) == fields(&new)) {
        None
    } else {
        Some(new)
    }
}

/// A parameter belongs to a feature only by a real id. Two absent ids are not a match.
fn owns(feature: &Value, parameter: &Value) -> bool {
    let owner = &parameter["owner"];
    !feature["id"].is_null()
        && (owner == &feature["id"]
            || (owner["kind"] == "feature" && owner["value"] == feature["id"]))
}

fn design(dump: &Value) -> &Value {
    if dump["ir_version"] == "11"
        || dump["ir_version"] == 11
        || (dump.get("design").is_some()
            && dump["model"]["features"]
                .as_array()
                .is_none_or(Vec::is_empty))
    {
        &dump["design"]
    } else {
        &dump["model"]
    }
}
fn features(dump: &Value) -> &[Value] {
    design(dump)["features"]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default()
}
fn parameters(dump: &Value) -> &[Value] {
    design(dump)["parameters"]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default()
}
fn suppressed(f: &Value) -> bool {
    f["suppressed"] == true
        || (f["suppressed"]["kind"] == "literal" && f["suppressed"]["value"] == true)
}
fn uncertain(f: &Value) -> bool {
    // Parameter-bound suppression stays active for completeness, but cannot supply a setting.
    f["suppressed"]["kind"] == "parameter"
}
fn quantity(p: &Value, length: i64) -> bool {
    let k = &p["kind"];
    k["kind"] == "quantity"
        && k["value"]["length"] == length
        && ["mass", "angle", "time"]
            .iter()
            .all(|axis| k["value"][axis] == 0)
        && p["value"]["kind"] == "number"
}
fn typed_length(p: &Value) -> bool {
    if p.get("kind").is_some() {
        quantity(p, 1)
    } else {
        p["value"]["kind"] == "length"
    }
}
fn typed_unitless(p: &Value) -> bool {
    if p.get("kind").is_some() {
        quantity(p, 0) || (p["kind"]["kind"] == "integer" && p["value"]["kind"] == "integer")
    } else {
        matches!(p["value"]["kind"].as_str(), Some("real" | "integer"))
    }
}
fn dimension(d: &Value, parameters: &[Value], length: bool) -> Option<f64> {
    let v = match d["kind"].as_str()? {
        "literal" => d["value"].as_f64(),
        "parameter" => parameters.iter().find(|p| {
            p["id"] == d["value"]
                && !p["id"].is_null()
                && p.get("kind").is_some()
                && if length {
                    typed_length(p)
                } else {
                    typed_unitless(p)
                }
        })?["value"]["value"]
            .as_f64(),
        _ => None,
    }?;
    (v.is_finite() && (length || (0.0..=1.0).contains(&v))).then_some(v)
}

/// K-factors differ in the third decimal, which the two-place display would hide.
fn fmt_k(v: f64) -> String {
    let s = format!("{v:.4}");
    s.trim_end_matches('0').trim_end_matches('.').to_string()
}

fn feature_kind(feature: &Value) -> Option<&str> {
    let definition = &feature["definition"];
    if let Some(op) = definition.get("operation") {
        return (op["kind"] == "native")
            .then(|| op["value"]["kind"].as_str())?
            .map(|kind| kind.strip_prefix("sldprt:").unwrap_or(kind));
    }
    match definition["kind"].as_str() {
        Some("operation") => definition["value"]["value"]["kind"].as_str(),
        Some("native") => definition["value"]["kind"].as_str(),
        _ => definition["kind"].as_str(),
    }
}

/// Typed parameter values are already in document units. Raw native D1 strings can instead
/// be metres; never interpret those or infer a setting from a feature's display name.
pub fn read_sheet(dump: &Value) -> Sheet {
    let features = features(dump);
    let parameters = parameters(dump);
    let v11 = !design(dump).is_null() && std::ptr::eq(design(dump), &dump["design"]);
    let values = |kind: &str, name: &str, length: bool| -> Vec<f64> {
        features
            .iter()
            .filter(|f| !suppressed(f) && !uncertain(f) && feature_kind(f) == Some(kind))
            .flat_map(|f| parameters.iter().filter(move |p| owns(f, p)))
            .filter(|p| p["name"] == name && (!v11 || p.get("kind").is_some()))
            .filter(|p| {
                if length {
                    typed_length(p)
                } else {
                    typed_length(p) || typed_unitless(p)
                }
            })
            .filter_map(|p| p["value"]["value"].as_f64())
            .filter(|n| n.is_finite() && (length || (0.0..=1.0).contains(n)))
            .collect()
    };
    let unique = |v: Vec<f64>| -> Option<f64> {
        let first = *v.first()?;
        v.iter().all(|n| close(*n, first, 1e-8)).then_some(first)
    };
    // A flange with only an untyped allowance expression can be a historical
    // owner. When a typed bend is also exposed, use that bend and the sheet's
    // unitless allowance rather than combining settings from different owners.
    let use_bend = !values("EdgeBend", "D1", true).is_empty()
        && features.iter().any(|f| {
            !suppressed(f)
                && feature_kind(f) == Some("Edge-Flange")
                && !parameters.iter().any(|p| {
                    owns(f, p)
                        && p["name"] == "D2"
                        && typed_unitless(p)
                        && p["value"]["value"].as_f64().is_some()
                })
        });
    // The flange owns its radius; EdgeBend's anonymous D slots can instead be flange
    // offsets. Use its typed length only when no Edge-Flange radius is exposed.
    let flange = values("Edge-Flange", "D1", true);
    let bend = values("EdgeBend", "D1", true);
    let has_bends = features
        .iter()
        .any(|f| !suppressed(f) && matches!(feature_kind(f), Some("Edge-Flange" | "EdgeBend")));
    let mut radius = if use_bend {
        bend
    } else if !flange.is_empty() {
        flange
    } else if !bend.is_empty() {
        bend
    } else if has_bends {
        vec![]
    } else {
        values("Sheet-Metal", "D1", true)
    };
    // Sheet-Metal's D7 can override the historical "Thickness" dimension. Untyped
    // native scalars are not reliable lengths (some are stored in meters).
    let has_override = features
        .iter()
        .filter(|f| !suppressed(f) && feature_kind(f) == Some("Sheet-Metal"))
        .any(|f| parameters.iter().any(|p| owns(f, p) && p["name"] == "D7"));
    let flanges: Vec<_> = features
        .iter()
        .filter(|f| !use_bend && !suppressed(f) && feature_kind(f) == Some("Edge-Flange"))
        .collect();
    let flange_k: Vec<Option<f64>> = flanges
        .iter()
        .map(|f| {
            if uncertain(f) {
                return None;
            }
            let p = parameters
                .iter()
                .find(|p| owns(f, p) && p["name"] == "D2")?;
            // The flange's K-factor may retain only a plain, unitless expression. Do not
            // use EdgeBend D2 here: that slot can be a component of a flange offset.
            if v11 && !typed_unitless(p) && !p["value"].is_null() {
                return None;
            }
            p["value"]["value"]
                .as_f64()
                .or_else(|| p["expression"].as_str()?.parse::<f64>().ok())
                .filter(|v| v.is_finite() && (0.0..=1.0).contains(v))
        })
        .collect();
    let complete_k = flange_k.iter().all(Option::is_some);
    let mut k_values = if flanges.is_empty() {
        values("Sheet-Metal", "D2", false)
    } else {
        flange_k.into_iter().flatten().collect()
    };
    let radius_count = features
        .iter()
        .filter(|f| {
            !suppressed(f)
                && feature_kind(f)
                    == Some(if flanges.is_empty() {
                        "EdgeBend"
                    } else {
                        "Edge-Flange"
                    })
        })
        .count();
    let mut thickness = if has_override {
        values("Sheet-Metal", "D7", true)
    } else {
        values("Sheet-Metal", "Thickness", true)
    };
    let original_radius_count = radius.len();
    if let Some(rules) = design(dump)["sheet_metal_rules"].as_array() {
        for rule in rules {
            for (d, length, target) in [
                (&rule["thickness"], true, &mut thickness),
                (&rule["bend"]["radius"], true, &mut radius),
            ] {
                if let Some(v) = dimension(d, parameters, length) {
                    if target.is_empty() || !target.iter().all(|n| close(*n, v, 1e-8)) {
                        target.push(v);
                    } else {
                        target[0] = v;
                    }
                }
            }
            if rule["allowance"]["kind"] == "k_factor" {
                if let Some(v) = dimension(&rule["allowance"]["value"], parameters, false) {
                    if k_values.is_empty() || !k_values.iter().all(|n| close(*n, v, 1e-8)) {
                        k_values.push(v);
                    } else {
                        k_values[0] = v;
                    }
                }
            }
        }
    }
    let radius_incomplete = has_bends && original_radius_count != radius_count;
    let bend_radius = if radius_incomplete {
        None
    } else {
        unique(radius.clone())
    };
    let k_factor = if complete_k {
        unique(k_values.clone())
    } else {
        None
    };
    Sheet {
        bend_radius_incomplete: radius_incomplete,
        k_factor_incomplete: !complete_k,
        thickness: unique(thickness),
        bend_radius,
        k_factor,
        bend_radii: if (has_bends || v11) && bend_radius.is_none() {
            radius
        } else {
            vec![]
        },
        k_factors: if (!flanges.is_empty() || v11) && k_factor.is_none() {
            k_values
        } else {
            vec![]
        },
    }
}

/// Only native B-rep measurements with explicit units are accepted. Unavailable values
/// remain absent; neither saved mass properties nor tessellations stand in for them.
pub fn read_measure(report: &Value, readings: &mut Readings) {
    if report["status"] != "ok" {
        return;
    }
    let doc = &report["measure"]["document"];
    readings.bodies = doc["bodies"].as_u64().unwrap_or(0) as usize;
    readings.faces = doc["faces"].as_u64().unwrap_or(0) as usize;
    if readings.bodies == 0 {
        return;
    }
    let v = &doc["closed_volume"];
    let complete = report["measure"]["bodies"].as_array().is_none_or(|bodies| {
        bodies.len() == readings.bodies
            && bodies
                .iter()
                .all(|b| b["kind"] == "solid" && b["volume"]["status"] == "measured")
    });
    if complete && v["status"] == "measured" && matches!(v["unit"].as_str(), Some("mm3" | "mm³")) {
        readings.volume = v["value"].as_f64().filter(|n| n.is_finite() && *n > 0.0);
    }
    let b = &doc["bbox"];
    if b["status"] == "measured" && b["unit"] == "mm" {
        // A conservative carrier box can overshoot a trimmed face. When its boundary
        // box disagrees beyond our length tolerance, no tight box is available to judge.
        if b["kind"] == "conservative" {
            for key in ["min", "max"] {
                for axis in ["x", "y", "z"] {
                    let (Some(outer), Some(boundary)) =
                        (b[key][axis].as_f64(), b["boundary"][key][axis].as_f64())
                    else {
                        return;
                    };
                    if !close(outer, boundary, 0.02) {
                        return;
                    }
                }
            }
        }
        let mut bbox = [[0.; 3]; 2];
        for (k, key) in ["min", "max"].iter().enumerate() {
            for (i, axis) in ["x", "y", "z"].iter().enumerate() {
                let Some(v) = b[*key][*axis].as_f64().filter(|v| v.is_finite()) else {
                    return;
                };
                bbox[k][i] = v;
            }
        }
        if (0..3).all(|i| bbox[0][i] <= bbox[1][i]) {
            readings.bbox = Some(bbox);
            // A six-face rectangular plate exposes thickness geometrically even when its
            // native thickness override has no typed length. Check it is a full box first.
            if readings.sheet.thickness.is_none()
                && (readings.sheet.k_factor.is_some() || readings.sheet.bend_radius.is_some())
                && readings.bodies == 1
                && readings.faces == 6
            {
                let sizes = [0, 1, 2].map(|i| bbox[1][i] - bbox[0][i]);
                let box_volume: f64 = sizes.iter().product();
                if readings.volume.is_some_and(|v| vol_close(v, box_volume)) {
                    readings.sheet.thickness = sizes.into_iter().reduce(f64::min);
                }
            }
        }
    }
}

pub fn decode(tools: &Tools, file: &Path, work: &Path) -> Result<(Readings, String), String> {
    std::fs::create_dir_all(work).map_err(|e| e.to_string())?;
    std::fs::copy(file, work.join("input.sldprt")).map_err(|e| e.to_string())?;
    let (ok, mut log) = run_sandboxed(
        work,
        tools.timeout_secs,
        &tools.cadmpeg_inventor,
        &[
            "dump",
            "input.sldprt",
            "-o",
            "dump.json",
            "--limits",
            "service",
        ],
    );
    if !ok {
        return Err(log);
    }
    let dump: Value = serde_json::from_slice(
        &std::fs::read(work.join("dump.json")).map_err(|e| format!("{log}\n{e}"))?,
    )
    .map_err(|e| format!("{log}\n{e}"))?;
    if dump["units"]["length"] != "millimeter" {
        return Err(format!(
            "{log}\nSolidWorks document units are not millimeters"
        ));
    }
    let mut readings = Readings {
        sheet: read_sheet(&dump),
        ..Default::default()
    };
    let output = sandboxed_output(
        work,
        tools.timeout_secs,
        &tools.cadmpeg_inventor,
        &["measure", "--json", "input.sldprt", "--limits", "service"],
    );
    match output {
        Ok(output) => {
            log.push_str(&format!(
                "\n== cadmpeg measure\n{}",
                String::from_utf8_lossy(&output.stderr)
            ));
            if output.status.success() {
                if let Ok(report) = serde_json::from_slice::<Value>(&output.stdout) {
                    read_measure(&report, &mut readings);
                }
            }
        }
        Err(e) => log.push_str(&format!("\nmeasure: {e}")),
    }
    if readings.measured().is_some() && readings.faces > 0 {
        readings.source = Some("native:cadmpeg".into());
    } else {
        // Keep sheet settings from the native dump, but never mix geometry sources.
        match super::decode(tools, file, "sldprt", &work.join("step-fallback")) {
            Ok((m, fallback_log)) => {
                readings.volume = Some(m.volume);
                readings.bbox = Some(m.bbox);
                readings.bodies = m.bodies;
                readings.faces = m.faces;
                readings.source = Some("step:solidcraft".into());
                log.push_str(&format!("\n== STEP fallback\n{fallback_log}"));
            }
            Err(e) => log.push_str(&format!("\n== STEP fallback failed\n{e}")),
        }
    }
    Ok((readings, shorten_log(log)))
}

pub fn judge(
    id: &str,
    r: &Readings,
    expected: Option<&Expect>,
    made: u32,
    history: &crate::changes::History,
) -> (Verdict, String, Vec<String>) {
    let Some(expected) = expected else {
        return (
            Verdict::Unchecked,
            "Got it, and it opens fine. We check this one by hand.".into(),
            vec![],
        );
    };
    let mut e = expected.clone();
    let mut missing = Vec::new();
    if e.volume.is_some() && r.volume.is_none() {
        e.volume = None;
        missing.push("volume");
    }
    if (e.bbox.is_some() || e.size.is_some()) && r.bbox.is_none() {
        e.bbox = None;
        e.size = None;
        missing.push("bounding box");
    }
    let m = Measured {
        volume: r.volume.unwrap_or(0.0),
        bbox: r.bbox.unwrap_or_default(),
        bodies: r.bodies,
        faces: r.faces,
    };
    let recipe = id.get(..3).unwrap_or(id);
    let (mut verdict, mut summary, mut notes) =
        crate::changes::judge_at(id, &m, Some(&e), &[], None, recipe, made, history);
    if let Some(want) = &e.solidworks_sheet {
        // Compare every exposed active value with the normal tolerance. A known wrong
        // value wins even if another value is missing; complete close values may match.
        let representative = |value: Option<f64>,
                              samples: &[f64],
                              target: Option<f64>,
                              tol: f64,
                              incomplete: bool| {
            value
                .or_else(|| {
                    samples
                        .iter()
                        .copied()
                        .find(|v| target.is_some_and(|w| !close(*v, w, tol)))
                })
                .or_else(|| {
                    if incomplete {
                        None
                    } else {
                        samples.first().copied()
                    }
                })
        };
        let radius = representative(
            r.sheet.bend_radius,
            &r.sheet.bend_radii,
            want.bend_radius,
            0.02,
            r.sheet.bend_radius_incomplete,
        );
        let k = representative(
            r.sheet.k_factor,
            &r.sheet.k_factors,
            want.k_factor,
            0.0001,
            r.sheet.k_factor_incomplete,
        );
        for (name, got, target, tol, unit) in [
            ("thickness", r.sheet.thickness, want.thickness, 0.02, " mm"),
            ("bend radius", radius, want.bend_radius, 0.02, " mm"),
            ("K-factor", k, want.k_factor, 0.0001, ""),
        ] {
            if let Some(target) = target {
                match got {
                    Some(got) if !close(got, target, tol) => {
                        verdict = Verdict::Mismatch;
                        let show = |v: f64| {
                            if unit.is_empty() {
                                fmt_k(v)
                            } else {
                                fmt_num(v)
                            }
                        };
                        notes.push(format!(
                            "The {name} is {}{unit}; the recipe gives {}{unit}.",
                            show(got),
                            show(target)
                        ));
                    }
                    None => missing.push(name),
                    _ => (),
                }
            }
        }
    }
    for name in missing {
        notes.push(format!(
            "Our reader can't tell the {name} from this file yet."
        ));
        if verdict != Verdict::Mismatch {
            verdict = Verdict::Unchecked;
        }
    }
    if verdict == Verdict::Mismatch {
        summary = format!("{id} opens fine, but it doesn't match the recipe yet.");
    } else if verdict == Verdict::Unchecked && !notes.is_empty() {
        summary = format!("Got it, and it opens fine. {}", notes.join(" "));
    }
    (verdict, summary, notes)
}

#[cfg(test)]
pub(crate) fn v11_dump(mut dump: Value) -> Value {
    use serde_json::json;
    let Some(model) = dump.get_mut("model").and_then(Value::as_object_mut) else {
        return dump;
    };
    if let Some(fs) = model.get_mut("features").and_then(Value::as_array_mut) {
        for f in fs {
            if let Some(kind) = feature_kind(f).map(str::to_owned) {
                f["definition"] = json!({"operation":{"kind":"native","value":{"kind":format!("sldprt:{kind}")}}});
            }
            if let Some(b) = f["suppressed"].as_bool() {
                f["suppressed"] = json!({"kind":"literal","value":b});
            }
        }
    }
    if let Some(ps) = model.get_mut("parameters").and_then(Value::as_array_mut) {
        for p in ps {
            if let Some(owner) = p.get("owner").cloned() {
                p["owner"] = json!({"kind":"feature","value":owner});
            }
            let kind = p["value"]["kind"].as_str().unwrap_or("");
            let (k, v) = match kind {
                "length" | "real" => (
                    json!({"kind":"quantity","value":{"length":if kind == "length" {1} else {0},"mass":0,"angle":0,"time":0}}),
                    "number",
                ),
                "integer" => (json!({"kind":"integer"}), "integer"),
                _ => (
                    json!({"kind":"native","value":"sldprt:dimension"}),
                    "number",
                ),
            };
            if p["value"].is_object() {
                p["kind"] = k;
                p["value"]["kind"] = json!(v);
            }
        }
    }
    let design = dump.as_object_mut().unwrap().remove("model").unwrap();
    dump["design"] = design;
    dump["ir_version"] = json!("11");
    dump
}

#[cfg(test)]
mod tests {
    use super::*;
    use serde_json::json;

    fn feat(id: u32, kind: &str) -> Value {
        json!({"id": id, "definition": {"kind": kind}})
    }
    fn param(owner: u32, name: &str, kind: &str, value: f64) -> Value {
        json!({"owner": owner, "name": name, "value": {"kind": kind, "value": value}})
    }
    fn dump(features: Vec<Value>, parameters: Vec<Value>) -> Value {
        json!({"model": {"features": features, "parameters": parameters}})
    }
    fn plate() -> (Vec<Value>, Vec<Value>) {
        (
            vec![feat(1, "Sheet-Metal")],
            vec![
                param(1, "Thickness", "length", 2.0),
                param(1, "D1", "length", 3.0),
                param(1, "D2", "real", 0.5),
            ],
        )
    }
    fn report() -> Value {
        json!({"status": "ok", "measure": {"document": {
            "bodies": 1, "faces": 6,
            "closed_volume": {"status": "measured", "unit": "mm3", "value": 6000.0},
            "bbox": {"status": "measured", "unit": "mm", "kind": "exact",
                "min": {"x": 0.0, "y": 0.0, "z": 0.0},
                "max": {"x": 30.0, "y": 100.0, "z": 2.0}}
        }}})
    }
    fn measured(r: &mut Readings, report: &Value) {
        *r = Readings::default();
        read_measure(report, r);
    }
    fn expect(sheet: Sheet) -> Expect {
        Expect {
            volume: Some(6000.0),
            bbox: Some([
                [Some(0.), Some(0.), Some(0.)],
                [Some(30.), Some(100.), Some(2.)],
            ]),
            solidworks_sheet: Some(sheet),
            ..Default::default()
        }
    }
    fn full_readings() -> Readings {
        let mut r = Readings::default();
        read_measure(&report(), &mut r);
        r
    }
    fn judge_it(r: &Readings, e: Option<&Expect>) -> (Verdict, String, Vec<String>) {
        judge("W01a", r, e, 1, &Default::default())
    }

    #[test]
    fn refresh_rejudges_equal_geometry_and_then_writes_nothing() {
        let outcome = |r: Readings| Outcome {
            verdict: Verdict::Mismatch,
            summary: "old".into(), notes: vec![], measured: r.measured(),
            solidworks: Some(r), internal: "log".into(),
        };
        let mut r = full_readings();
        r.source = Some("native:cadmpeg".into());
        r.sheet.thickness = Some(1.0);
        let old = outcome(r.clone());
        let e = expect(Sheet { thickness: Some(2.0), ..Default::default() });
        r.sheet.thickness = Some(2.0);
        r.volume = Some(6000.0023);
        let candidate = outcome(r.clone());
        let run = |old: &Outcome, new: Outcome, e: &Expect| {
            refresh(Some(old), new, "W01a", Some(e), 1, &Default::default())
        };
        let updated = run(&old, candidate.clone(), &e).unwrap();
        assert_eq!(updated.verdict, Verdict::Match);
        assert_eq!(updated.measured.as_ref().unwrap().volume, 6000.0);
        assert_eq!(updated.solidworks.as_ref().unwrap().sheet.thickness, Some(2.0));
        // Recheck followed by remeasure (and back) reaches the same fixed point.
        assert!(run(&updated, candidate.clone(), &e).is_none());
        assert!(run(&updated, candidate.clone(), &e).is_none());
        let changed = expect(Sheet { thickness: Some(3.0), ..Default::default() });
        let mismatch = run(&updated, candidate.clone(), &changed).unwrap();
        assert_eq!(mismatch.verdict, Verdict::Mismatch);
        assert!(run(&mismatch, candidate, &changed).is_none());

        r.source = Some("step:solidcraft".into());
        r.volume = Some(9000.0);
        r.faces = 21;
        let fallback = outcome(r.clone());
        assert!(run(&updated, fallback, &e).is_none());
        // A successful dump with missing settings clears old settings, even on fallback.
        r.sheet = Sheet::default();
        let missing_setting = run(&updated, outcome(r), &e).unwrap();
        assert_eq!(missing_setting.solidworks.unwrap().sheet.thickness, None);
        let failed = Outcome { solidworks: None, measured: None, ..old.clone() };
        assert!(run(&updated, failed, &e).is_none());
    }

    // ---- read_sheet ----

    #[test]
    fn sheet_of_garbage_is_empty() {
        for v in [json!(null), json!({}), json!({"model": 3}), json!([1, 2])] {
            let s = read_sheet(&v);
            assert_eq!(s.thickness, None);
            assert_eq!(s.bend_radius, None);
            assert_eq!(s.k_factor, None);
            assert!(!s.bend_radius_incomplete);
            assert!(s.bend_radii.is_empty() && s.k_factors.is_empty());
        }
        // Features that aren't objects, and a wrong-typed array, are skipped without a panic.
        let s = read_sheet(&json!({"model": {"features": [1, null, "x"], "parameters": {}}}));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn plain_sheet_metal_reads_thickness_radius_and_k() {
        let (f, p) = plate();
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.thickness, Some(2.0));
        assert_eq!(s.bend_radius, Some(3.0));
        assert_eq!(s.k_factor, Some(0.5));
        assert!(!s.bend_radius_incomplete && !s.k_factor_incomplete);
        assert!(s.bend_radii.is_empty() && s.k_factors.is_empty());
    }

    #[test]
    fn display_unit_thickness_is_unknown_and_untyped_override_blocks_fallback() {
        let f = vec![feat(1, "Sheet-Metal")];
        assert_eq!(
            read_sheet(&dump(f.clone(), vec![param(1, "Thickness", "real", 0.08)])).thickness,
            None
        );
        let typed = param(1, "Thickness", "length", 2.0);
        assert_eq!(
            read_sheet(&dump(f.clone(), vec![typed.clone()])).thickness,
            Some(2.0)
        );
        assert_eq!(
            read_sheet(&dump(f, vec![typed, param(1, "D7", "real", 0.2)])).thickness,
            None
        );
    }

    #[test]
    fn feature_kind_unwraps_operation_and_native_definitions() {
        let op = json!({"id": 1, "definition": {"kind": "operation",
            "value": {"value": {"kind": "Sheet-Metal"}}}});
        let native =
            json!({"id": 1, "definition": {"kind": "native", "value": {"kind": "Sheet-Metal"}}});
        let plain = feat(1, "Sheet-Metal");
        for f in [op, native, plain] {
            assert_eq!(feature_kind(&f), Some("Sheet-Metal"));
            let s = read_sheet(&dump(vec![f], vec![param(1, "Thickness", "length", 1.5)]));
            assert_eq!(s.thickness, Some(1.5));
        }
        assert_eq!(feature_kind(&json!({})), None);
        let odd = json!({"definition": {"kind": "operation", "value": 7}});
        assert_eq!(feature_kind(&odd), None);
    }

    #[test]
    fn suppressed_features_are_ignored() {
        let mut f = feat(1, "Sheet-Metal");
        f["suppressed"] = json!(true);
        let s = read_sheet(&dump(vec![f], vec![param(1, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, None);
        // Only a literal `true` suppresses.
        let mut f = feat(1, "Sheet-Metal");
        f["suppressed"] = json!("true");
        let s = read_sheet(&dump(vec![f], vec![param(1, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, Some(2.0));
    }

    #[test]
    fn parameter_kinds_and_values_are_filtered() {
        let f = vec![feat(1, "Sheet-Metal")];
        // Thickness requires explicit length units, including for numeric scalars.
        for (kind, ok) in [
            ("length", true),
            ("real", false),
            ("integer", false),
            ("angle", false),
            ("string", false),
        ] {
            let s = read_sheet(&dump(f.clone(), vec![param(1, "Thickness", kind, 2.0)]));
            assert_eq!(s.thickness.is_some(), ok, "{kind}");
        }
        // Other length-typed slots (radius) need a real length; a bare real is not metres or mm.
        let s = read_sheet(&dump(f.clone(), vec![param(1, "D1", "real", 3.0)]));
        assert_eq!(s.bend_radius, None);
        // A value that isn't a number is dropped.
        let bad =
            json!({"owner": 1, "name": "Thickness", "value": {"kind": "length", "value": "2"}});
        assert_eq!(read_sheet(&dump(f.clone(), vec![bad])).thickness, None);
        let none = json!({"owner": 1, "name": "Thickness"});
        assert_eq!(read_sheet(&dump(f.clone(), vec![none])).thickness, None);
        // Parameters owned by another feature don't count.
        let s = read_sheet(&dump(f, vec![param(9, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn a_parameter_with_no_owner_does_not_belong_to_a_feature_with_no_id() {
        // Both are `null`, and null == null: it must not be read as ownership.
        let f = json!({"definition": {"kind": "Sheet-Metal"}});
        let p = json!({"name": "Thickness", "value": {"kind": "length", "value": 2.0}});
        let s = read_sheet(&json!({"model": {"features": [f], "parameters": [p]}}));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn differing_thicknesses_give_no_thickness() {
        let f = vec![feat(1, "Sheet-Metal"), feat(2, "Sheet-Metal")];
        let same = vec![
            param(1, "Thickness", "length", 2.0),
            param(2, "Thickness", "length", 2.0 + 1e-10),
        ];
        assert_eq!(read_sheet(&dump(f.clone(), same)).thickness, Some(2.0));
        let apart = vec![
            param(1, "Thickness", "length", 2.0),
            param(2, "Thickness", "length", 2.5),
        ];
        assert_eq!(read_sheet(&dump(f, apart)).thickness, None);
    }

    #[test]
    fn a_d7_override_replaces_the_thickness_dimension() {
        let f = vec![feat(1, "Sheet-Metal")];
        let both = vec![
            param(1, "Thickness", "length", 2.0),
            param(1, "D7", "length", 1.0),
        ];
        assert_eq!(read_sheet(&dump(f.clone(), both)).thickness, Some(1.0));
        // An untyped D7 (maybe metres) is present, so Thickness is not trusted either.
        let untyped = vec![
            param(1, "Thickness", "length", 2.0),
            json!({"owner": 1, "name": "D7", "value": {"kind": "string", "value": 1.0}}),
        ];
        assert_eq!(read_sheet(&dump(f, untyped)).thickness, None);
    }

    #[test]
    fn typed_bend_wins_over_a_flange_without_typed_allowance() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D1", "length", 9.0),
            param(2, "D1", "length", 3.0),
            param(3, "D1", "length", 4.0),
        ];
        let s = read_sheet(&dump(f, p));
        // Without a typed flange allowance, the typed bend is the reliable owner.
        assert_eq!(s.bend_radius, Some(4.0));

        let f = vec![feat(1, "Sheet-Metal"), feat(3, "EdgeBend")];
        let p = vec![param(1, "D1", "length", 9.0), param(3, "D1", "length", 4.0)];
        assert_eq!(read_sheet(&dump(f, p)).bend_radius, Some(4.0));
    }

    #[test]
    fn historical_flange_does_not_override_typed_bend_and_sheet_allowance() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D2", "real", 0.35),
            param(2, "D1", "length", 8.0),
            json!({"owner": 2, "name": "D2", "expression": "0.65"}),
            param(3, "D1", "length", 2.5),
            param(3, "D2", "real", 0.6),
        ];
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.bend_radius, Some(2.5));
        assert_eq!(s.k_factor, Some(0.35));
        assert!(!s.bend_radius_incomplete && !s.k_factor_incomplete);
    }

    #[test]
    fn bends_without_a_typed_radius_are_incomplete_not_the_sheet_metal_radius() {
        let f = vec![feat(1, "Sheet-Metal"), feat(2, "Edge-Flange")];
        let p = vec![param(1, "D1", "length", 9.0), param(2, "D1", "real", 3.0)];
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(s.bend_radius_incomplete);
        assert!(s.bend_radii.is_empty());
    }

    #[test]
    fn a_suppressed_bend_does_not_hide_the_sheet_metal_radius() {
        let mut bend = feat(2, "EdgeBend");
        bend["suppressed"] = json!(true);
        let f = vec![feat(1, "Sheet-Metal"), bend];
        let p = vec![param(1, "D1", "length", 9.0), param(2, "D1", "length", 4.0)];
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.bend_radius, Some(9.0));
        assert!(!s.bend_radius_incomplete);
    }

    #[test]
    fn differing_flange_radii_are_kept_for_comparison() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D1", "length", 3.0), param(3, "D1", "length", 5.0)];
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(!s.bend_radius_incomplete);
        assert_eq!(s.bend_radii, vec![3.0, 5.0]);
    }

    #[test]
    fn one_flange_missing_its_radius_is_incomplete_but_keeps_the_known_one() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D1", "length", 3.0)];
        let s = read_sheet(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(s.bend_radius_incomplete);
        assert_eq!(s.bend_radii, vec![3.0]);
    }

    #[test]
    fn flange_k_factor_reads_value_or_plain_expression_within_zero_to_one() {
        let f = vec![feat(2, "Edge-Flange")];
        let s = read_sheet(&dump(f.clone(), vec![param(2, "D2", "real", 0.44)]));
        assert_eq!(s.k_factor, Some(0.44));
        assert!(!s.k_factor_incomplete);
        let expr = json!({"owner": 2, "name": "D2", "expression": "0.3"});
        assert_eq!(read_sheet(&dump(f.clone(), vec![expr])).k_factor, Some(0.3));
        // The value wins over the expression text.
        let both = json!({"owner": 2, "name": "D2", "value": {"kind":"real","value":0.4}, "expression": "0.3"});
        assert_eq!(read_sheet(&dump(f.clone(), vec![both])).k_factor, Some(0.4));
        // Out of range, units in the expression, or garbage: not a K-factor.
        for bad in [
            param(2, "D2", "real", 1.5),
            param(2, "D2", "real", -0.1),
            json!({"owner": 2, "name": "D2", "expression": "0.3mm"}),
            json!({"owner": 2, "name": "D2", "expression": 0.3}),
            json!({"owner": 2, "name": "D2", "expression": "NaN"}),
            json!({"owner": 2, "name": "D2", "expression": "inf"}),
            json!({"owner": 2, "name": "D2"}),
        ] {
            let s = read_sheet(&dump(f.clone(), vec![bad.clone()]));
            assert_eq!(s.k_factor, None, "{bad}");
            assert!(s.k_factor_incomplete, "{bad}");
        }
        // The bounds are inclusive.
        for edge in [0.0, 1.0] {
            let s = read_sheet(&dump(f.clone(), vec![param(2, "D2", "real", edge)]));
            assert_eq!(s.k_factor, Some(edge));
        }
    }

    #[test]
    fn flange_k_factor_ignores_edge_bend_and_sheet_metal_d2() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D2", "real", 0.9),
            param(2, "D2", "real", 0.4),
            param(3, "D2", "real", 0.1),
        ];
        assert_eq!(read_sheet(&dump(f, p)).k_factor, Some(0.4));
        // With no flange, EdgeBend's D2 is never a K-factor either.
        let f = vec![feat(3, "EdgeBend")];
        let s = read_sheet(&dump(f, vec![param(3, "D2", "real", 0.1)]));
        assert_eq!(s.k_factor, None);
        assert!(s.k_factors.is_empty());
    }

    #[test]
    fn sheet_metal_k_factor_needs_no_flange_and_accepts_any_numeric_kind() {
        let f = vec![feat(1, "Sheet-Metal")];
        let s = read_sheet(&dump(f.clone(), vec![param(1, "D2", "integer", 1.0)]));
        assert_eq!(s.k_factor, Some(1.0));
        // This path doesn't range-limit; a length-typed D2 is still numeric here.
        let s = read_sheet(&dump(f, vec![param(1, "D2", "length", 0.5)]));
        assert_eq!(s.k_factor, Some(0.5));
        // No D2 at all: nothing to read, and with no flange it's not "incomplete".
        let s = read_sheet(&dump(vec![feat(1, "Sheet-Metal")], vec![]));
        assert_eq!(s.k_factor, None);
        assert!(!s.k_factor_incomplete);
    }

    #[test]
    fn differing_flange_k_factors_are_kept_for_comparison() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D2", "real", 0.3), param(3, "D2", "real", 0.5)];
        let s = read_sheet(&dump(f.clone(), p));
        assert_eq!(s.k_factor, None);
        assert!(!s.k_factor_incomplete);
        assert_eq!(s.k_factors, vec![0.3, 0.5]);
        // One flange without a K makes the whole reading incomplete.
        let s = read_sheet(&dump(f, vec![param(2, "D2", "real", 0.3)]));
        assert_eq!(s.k_factor, None);
        assert!(s.k_factor_incomplete);
        assert_eq!(s.k_factors, vec![0.3]);
    }

    fn read_sheet_v11(dump: &Value) -> Sheet {
        super::read_sheet(&v11_dump(dump.clone()))
    }
    // ---- read_sheet ----

    #[test]
    fn sheet_of_garbage_is_empty_v11() {
        for v in [json!(null), json!({}), json!({"model": 3}), json!([1, 2])] {
            let s = read_sheet_v11(&v);
            assert_eq!(s.thickness, None);
            assert_eq!(s.bend_radius, None);
            assert_eq!(s.k_factor, None);
            assert!(!s.bend_radius_incomplete);
            assert!(s.bend_radii.is_empty() && s.k_factors.is_empty());
        }
        // Features that aren't objects, and a wrong-typed array, are skipped without a panic.
        let s = read_sheet_v11(&json!({"model": {"features": [1, null, "x"], "parameters": {}}}));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn plain_sheet_metal_reads_thickness_radius_and_k_v11() {
        let (f, p) = plate();
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.thickness, Some(2.0));
        assert_eq!(s.bend_radius, Some(3.0));
        assert_eq!(s.k_factor, Some(0.5));
        assert!(!s.bend_radius_incomplete && !s.k_factor_incomplete);
        assert!(s.bend_radii.is_empty() && s.k_factors.is_empty());
    }

    #[test]
    fn display_unit_thickness_is_unknown_and_untyped_override_blocks_fallback_v11() {
        let f = vec![feat(1, "Sheet-Metal")];
        assert_eq!(
            read_sheet_v11(&dump(f.clone(), vec![param(1, "Thickness", "real", 0.08)])).thickness,
            None
        );
        let typed = param(1, "Thickness", "length", 2.0);
        assert_eq!(
            read_sheet_v11(&dump(f.clone(), vec![typed.clone()])).thickness,
            Some(2.0)
        );
        assert_eq!(
            read_sheet_v11(&dump(f, vec![typed, param(1, "D7", "real", 0.2)])).thickness,
            None
        );
    }

    #[test]
    fn feature_kind_unwraps_operation_and_native_definitions_v11() {
        let op = json!({"id": 1, "definition": {"kind": "operation",
            "value": {"value": {"kind": "Sheet-Metal"}}}});
        let native =
            json!({"id": 1, "definition": {"kind": "native", "value": {"kind": "Sheet-Metal"}}});
        let plain = feat(1, "Sheet-Metal");
        for f in [op, native, plain] {
            assert_eq!(feature_kind(&f), Some("Sheet-Metal"));
            let s = read_sheet_v11(&dump(vec![f], vec![param(1, "Thickness", "length", 1.5)]));
            assert_eq!(s.thickness, Some(1.5));
        }
        assert_eq!(feature_kind(&json!({})), None);
        let odd = json!({"definition": {"kind": "operation", "value": 7}});
        assert_eq!(feature_kind(&odd), None);
    }

    #[test]
    fn suppressed_features_are_ignored_v11() {
        let mut f = feat(1, "Sheet-Metal");
        f["suppressed"] = json!(true);
        let s = read_sheet_v11(&dump(vec![f], vec![param(1, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, None);
        // Only a literal `true` suppresses.
        let mut f = feat(1, "Sheet-Metal");
        f["suppressed"] = json!("true");
        let s = read_sheet_v11(&dump(vec![f], vec![param(1, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, Some(2.0));
    }

    #[test]
    fn parameter_kinds_and_values_are_filtered_v11() {
        let f = vec![feat(1, "Sheet-Metal")];
        // Thickness requires explicit length units, including for numeric scalars.
        for (kind, ok) in [
            ("length", true),
            ("real", false),
            ("integer", false),
            ("angle", false),
            ("string", false),
        ] {
            let s = read_sheet_v11(&dump(f.clone(), vec![param(1, "Thickness", kind, 2.0)]));
            assert_eq!(s.thickness.is_some(), ok, "{kind}");
        }
        // Other length-typed slots (radius) need a real length; a bare real is not metres or mm.
        let s = read_sheet_v11(&dump(f.clone(), vec![param(1, "D1", "real", 3.0)]));
        assert_eq!(s.bend_radius, None);
        // A value that isn't a number is dropped.
        let bad =
            json!({"owner": 1, "name": "Thickness", "value": {"kind": "length", "value": "2"}});
        assert_eq!(read_sheet_v11(&dump(f.clone(), vec![bad])).thickness, None);
        let none = json!({"owner": 1, "name": "Thickness"});
        assert_eq!(read_sheet_v11(&dump(f.clone(), vec![none])).thickness, None);
        // Parameters owned by another feature don't count.
        let s = read_sheet_v11(&dump(f, vec![param(9, "Thickness", "length", 2.0)]));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn a_parameter_with_no_owner_does_not_belong_to_a_feature_with_no_id_v11() {
        // Both are `null`, and null == null: it must not be read as ownership.
        let f = json!({"definition": {"kind": "Sheet-Metal"}});
        let p = json!({"name": "Thickness", "value": {"kind": "length", "value": 2.0}});
        let s = read_sheet_v11(&json!({"model": {"features": [f], "parameters": [p]}}));
        assert_eq!(s.thickness, None);
    }

    #[test]
    fn differing_thicknesses_give_no_thickness_v11() {
        let f = vec![feat(1, "Sheet-Metal"), feat(2, "Sheet-Metal")];
        let same = vec![
            param(1, "Thickness", "length", 2.0),
            param(2, "Thickness", "length", 2.0 + 1e-10),
        ];
        assert_eq!(read_sheet_v11(&dump(f.clone(), same)).thickness, Some(2.0));
        let apart = vec![
            param(1, "Thickness", "length", 2.0),
            param(2, "Thickness", "length", 2.5),
        ];
        assert_eq!(read_sheet_v11(&dump(f, apart)).thickness, None);
    }

    #[test]
    fn a_d7_override_replaces_the_thickness_dimension_v11() {
        let f = vec![feat(1, "Sheet-Metal")];
        let both = vec![
            param(1, "Thickness", "length", 2.0),
            param(1, "D7", "length", 1.0),
        ];
        assert_eq!(read_sheet_v11(&dump(f.clone(), both)).thickness, Some(1.0));
        // An untyped D7 (maybe metres) is present, so Thickness is not trusted either.
        let untyped = vec![
            param(1, "Thickness", "length", 2.0),
            json!({"owner": 1, "name": "D7", "value": {"kind": "string", "value": 1.0}}),
        ];
        assert_eq!(read_sheet_v11(&dump(f, untyped)).thickness, None);
    }

    #[test]
    fn typed_bend_wins_over_a_flange_without_typed_allowance_v11() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D1", "length", 9.0),
            param(2, "D1", "length", 3.0),
            param(3, "D1", "length", 4.0),
        ];
        let s = read_sheet_v11(&dump(f, p));
        // Without a typed flange allowance, the typed bend is the reliable owner.
        assert_eq!(s.bend_radius, Some(4.0));

        let f = vec![feat(1, "Sheet-Metal"), feat(3, "EdgeBend")];
        let p = vec![param(1, "D1", "length", 9.0), param(3, "D1", "length", 4.0)];
        assert_eq!(read_sheet_v11(&dump(f, p)).bend_radius, Some(4.0));
    }

    #[test]
    fn historical_flange_does_not_override_typed_bend_and_sheet_allowance_v11() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D2", "real", 0.35),
            param(2, "D1", "length", 8.0),
            json!({"owner": 2, "name": "D2", "expression": "0.65"}),
            param(3, "D1", "length", 2.5),
            param(3, "D2", "real", 0.6),
        ];
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.bend_radius, Some(2.5));
        assert_eq!(s.k_factor, Some(0.35));
        assert!(!s.bend_radius_incomplete && !s.k_factor_incomplete);
    }

    #[test]
    fn bends_without_a_typed_radius_are_incomplete_not_the_sheet_metal_radius_v11() {
        let f = vec![feat(1, "Sheet-Metal"), feat(2, "Edge-Flange")];
        let p = vec![param(1, "D1", "length", 9.0), param(2, "D1", "real", 3.0)];
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(s.bend_radius_incomplete);
        assert!(s.bend_radii.is_empty());
    }

    #[test]
    fn a_suppressed_bend_does_not_hide_the_sheet_metal_radius_v11() {
        let mut bend = feat(2, "EdgeBend");
        bend["suppressed"] = json!(true);
        let f = vec![feat(1, "Sheet-Metal"), bend];
        let p = vec![param(1, "D1", "length", 9.0), param(2, "D1", "length", 4.0)];
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.bend_radius, Some(9.0));
        assert!(!s.bend_radius_incomplete);
    }

    #[test]
    fn differing_flange_radii_are_kept_for_comparison_v11() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D1", "length", 3.0), param(3, "D1", "length", 5.0)];
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(!s.bend_radius_incomplete);
        assert_eq!(s.bend_radii, vec![3.0, 5.0]);
    }

    #[test]
    fn one_flange_missing_its_radius_is_incomplete_but_keeps_the_known_one_v11() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D1", "length", 3.0)];
        let s = read_sheet_v11(&dump(f, p));
        assert_eq!(s.bend_radius, None);
        assert!(s.bend_radius_incomplete);
        assert_eq!(s.bend_radii, vec![3.0]);
    }

    #[test]
    fn flange_k_factor_reads_value_or_plain_expression_within_zero_to_one_v11() {
        let f = vec![feat(2, "Edge-Flange")];
        let s = read_sheet_v11(&dump(f.clone(), vec![param(2, "D2", "real", 0.44)]));
        assert_eq!(s.k_factor, Some(0.44));
        assert!(!s.k_factor_incomplete);
        let expr = json!({"owner": 2, "name": "D2", "expression": "0.3"});
        assert_eq!(
            read_sheet_v11(&dump(f.clone(), vec![expr])).k_factor,
            Some(0.3)
        );
        // The value wins over the expression text.
        let both = json!({"owner": 2, "name": "D2", "value": {"kind":"real","value":0.4}, "expression": "0.3"});
        assert_eq!(
            read_sheet_v11(&dump(f.clone(), vec![both])).k_factor,
            Some(0.4)
        );
        // Out of range, units in the expression, or garbage: not a K-factor.
        for bad in [
            param(2, "D2", "real", 1.5),
            param(2, "D2", "real", -0.1),
            json!({"owner": 2, "name": "D2", "expression": "0.3mm"}),
            json!({"owner": 2, "name": "D2", "expression": 0.3}),
            json!({"owner": 2, "name": "D2", "expression": "NaN"}),
            json!({"owner": 2, "name": "D2", "expression": "inf"}),
            json!({"owner": 2, "name": "D2"}),
        ] {
            let s = read_sheet_v11(&dump(f.clone(), vec![bad.clone()]));
            assert_eq!(s.k_factor, None, "{bad}");
            assert!(s.k_factor_incomplete, "{bad}");
        }
        // The bounds are inclusive.
        for edge in [0.0, 1.0] {
            let s = read_sheet_v11(&dump(f.clone(), vec![param(2, "D2", "real", edge)]));
            assert_eq!(s.k_factor, Some(edge));
        }
    }

    #[test]
    fn flange_k_factor_ignores_edge_bend_and_sheet_metal_d2_v11() {
        let f = vec![
            feat(1, "Sheet-Metal"),
            feat(2, "Edge-Flange"),
            feat(3, "EdgeBend"),
        ];
        let p = vec![
            param(1, "D2", "real", 0.9),
            param(2, "D2", "real", 0.4),
            param(3, "D2", "real", 0.1),
        ];
        assert_eq!(read_sheet_v11(&dump(f, p)).k_factor, Some(0.4));
        // With no flange, EdgeBend's D2 is never a K-factor either.
        let f = vec![feat(3, "EdgeBend")];
        let s = read_sheet_v11(&dump(f, vec![param(3, "D2", "real", 0.1)]));
        assert_eq!(s.k_factor, None);
        assert!(s.k_factors.is_empty());
    }

    #[test]
    fn sheet_metal_k_factor_needs_no_flange_and_accepts_any_numeric_kind_v11() {
        let f = vec![feat(1, "Sheet-Metal")];
        let s = read_sheet_v11(&dump(f.clone(), vec![param(1, "D2", "integer", 1.0)]));
        assert_eq!(s.k_factor, Some(1.0));
        // This path doesn't range-limit; a length-typed D2 is still numeric here.
        let s = read_sheet_v11(&dump(f, vec![param(1, "D2", "length", 0.5)]));
        assert_eq!(s.k_factor, Some(0.5));
        // No D2 at all: nothing to read, and with no flange it's not "incomplete".
        let s = read_sheet_v11(&dump(vec![feat(1, "Sheet-Metal")], vec![]));
        assert_eq!(s.k_factor, None);
        assert!(!s.k_factor_incomplete);
    }

    #[test]
    fn differing_flange_k_factors_are_kept_for_comparison_v11() {
        let f = vec![feat(2, "Edge-Flange"), feat(3, "Edge-Flange")];
        let p = vec![param(2, "D2", "real", 0.3), param(3, "D2", "real", 0.5)];
        let s = read_sheet_v11(&dump(f.clone(), p));
        assert_eq!(s.k_factor, None);
        assert!(!s.k_factor_incomplete);
        assert_eq!(s.k_factors, vec![0.3, 0.5]);
        // One flange without a K makes the whole reading incomplete.
        let s = read_sheet_v11(&dump(f, vec![param(2, "D2", "real", 0.3)]));
        assert_eq!(s.k_factor, None);
        assert!(s.k_factor_incomplete);
        assert_eq!(s.k_factors, vec![0.3]);
    }

    #[test]
    fn v11_suppression_and_non_native_operations() {
        let mut d = v11_dump(dump(
            vec![feat(1, "Sheet-Metal"), feat(2, "Edge-Flange")],
            vec![param(1, "D1", "length", 3.0), param(2, "D1", "length", 8.0)],
        ));
        d["design"]["features"][1]["suppressed"] = json!({"kind":"literal","value":true});
        assert_eq!(read_sheet(&d).bend_radius, Some(3.0));
        d["design"]["features"][0]["definition"]["operation"]["kind"] = json!("sheet_metal");
        assert_eq!(read_sheet(&d).bend_radius, None);
        d["design"]["features"][0]["definition"]["operation"]["kind"] = json!("native");
        d["design"]["parameters"][0]["kind"] = json!({"kind":"native","value":"sldprt:dimension"});
        assert_eq!(read_sheet(&d).bend_radius, None);
        d["design"]["parameters"][0]
            .as_object_mut()
            .unwrap()
            .remove("kind");
        assert_eq!(read_sheet(&d).bend_radius, None);
        d.as_object_mut().unwrap().remove("ir_version");
        d["model"] = json!({"features":[]});
        assert_eq!(features(&d).len(), 2);
    }

    #[test]
    fn v11_rules_and_typed_owners() {
        let (f, p) = plate();
        let mut d = v11_dump(dump(f, p));
        d["design"]["sheet_metal_rules"] = json!([{"thickness":{"kind":"literal","value":2.0},
            "bend":{"radius":{"kind":"literal","value":3.0}},
            "allowance":{"kind":"k_factor","value":{"kind":"literal","value":0.5}}}]);
        let s = read_sheet(&d);
        assert_eq!(
            (s.thickness, s.bend_radius, s.k_factor),
            (Some(2.0), Some(3.0), Some(0.5))
        );
        d["design"]["sheet_metal_rules"][0] = json!({"thickness":{"kind":"literal","value":4.0},
            "bend":{"radius":{"kind":"literal","value":6.0}},
            "allowance":{"kind":"k_factor","value":{"kind":"literal","value":0.7}}});
        let s = read_sheet(&d);
        assert_eq!(s.thickness, None);
        assert_eq!(s.bend_radii, vec![3.0, 6.0]);
        assert_eq!(s.k_factors, vec![0.5, 0.7]);
        d["design"]["parameters"] = json!([]);
        assert_eq!(read_sheet(&d).thickness, Some(4.0));
        d["design"]["parameters"] = json!([{"id":"p","kind":{"kind":"quantity","value":{"length":1,"mass":0,"angle":0,"time":0}},"value":{"kind":"number","value":4.0}}]);
        d["design"]["sheet_metal_rules"][0]["thickness"] = json!({"kind":"parameter","value":"p"});
        assert_eq!(read_sheet(&d).thickness, Some(4.0));
        d["design"]["parameters"][0]["kind"] = json!({"kind":"native","value":"sldprt:dimension"});
        assert_eq!(read_sheet(&d).thickness, None);
        d["design"]["sheet_metal_rules"] = json!([]);
        d["design"]["parameters"][0]["owner"] = json!({"kind":"container","value":1});
        d["design"]["parameters"][0]["name"] = json!("D1");
        assert_eq!(read_sheet(&d).bend_radius, None);
        d["design"]["parameters"][0]["kind"] =
            json!({"kind":"quantity","value":{"length":1,"mass":0,"angle":0,"time":0}});
        assert_eq!(read_sheet(&d).bend_radius, None);
        d["design"]["parameters"][0]["owner"]["kind"] = json!("feature");
        assert_eq!(read_sheet(&d).bend_radius, Some(4.0));
        d["design"]["features"][0]["suppressed"] = json!({"kind":"parameter","value":"unknown"});
        assert_eq!(read_sheet(&d).bend_radius, None);
    }

    // ---- read_measure ----

    #[test]
    fn measure_reads_volume_bbox_and_counts() {
        let mut r = Readings::default();
        read_measure(&report(), &mut r);
        assert_eq!((r.bodies, r.faces), (1, 6));
        assert_eq!(r.volume, Some(6000.0));
        assert_eq!(r.bbox, Some([[0., 0., 0.], [30., 100., 2.]]));
        let m = r.measured().unwrap();
        assert_eq!(m.volume, 6000.0);
        assert_eq!(m.bodies, 1);
    }

    #[test]
    fn measured_needs_both_volume_and_bbox() {
        let mut r = full_readings();
        assert!(r.measured().is_some());
        r.volume = None;
        assert!(r.measured().is_none());
        let mut r = full_readings();
        r.bbox = None;
        assert!(r.measured().is_none());
    }

    #[test]
    fn measure_ignores_a_report_that_is_not_ok() {
        for status in [json!("error"), json!(null), json!(1)] {
            let mut rep = report();
            rep["status"] = status;
            let mut r = Readings::default();
            read_measure(&rep, &mut r);
            assert_eq!((r.bodies, r.faces, r.volume, r.bbox), (0, 0, None, None));
        }
        let mut r = Readings::default();
        read_measure(&json!(null), &mut r);
        assert_eq!(r.bodies, 0);
    }

    #[test]
    fn zero_or_malformed_body_counts_stop_before_any_measurement() {
        for bodies in [json!(0), json!(-1), json!(1.5), json!("1"), json!(null)] {
            let mut rep = report();
            rep["measure"]["document"]["bodies"] = bodies;
            let mut r = Readings::default();
            read_measure(&rep, &mut r);
            assert_eq!(r.bodies, 0);
            assert_eq!(r.faces, 6, "the face count is still kept");
            assert!(r.volume.is_none() && r.bbox.is_none());
        }
    }

    #[test]
    fn volume_needs_status_unit_and_a_positive_finite_number() {
        let units = [("mm3", true), ("mm³", true), ("m3", false), ("cm3", false)];
        for (unit, ok) in units {
            let mut rep = report();
            rep["measure"]["document"]["closed_volume"]["unit"] = json!(unit);
            let mut r = Readings::default();
            read_measure(&rep, &mut r);
            assert_eq!(r.volume.is_some(), ok, "{unit}");
        }
        for (key, value) in [
            ("status", json!("estimated")),
            ("value", json!(0.0)),
            ("value", json!(-5.0)),
            ("value", json!("6000")),
            ("value", json!(null)),
        ] {
            let mut rep = report();
            rep["measure"]["document"]["closed_volume"][key] = value.clone();
            let mut r = Readings::default();
            read_measure(&rep, &mut r);
            assert_eq!(r.volume, None, "{key}={value}");
            assert!(r.bbox.is_some(), "the box is independent of the volume");
        }
        let mut rep = report();
        rep["measure"]["document"]["closed_volume"] = json!(null);
        let mut r = Readings::default();
        read_measure(&rep, &mut r);
        assert_eq!(r.volume, None);
    }

    #[test]
    fn volume_requires_every_listed_body_to_be_a_measured_solid() {
        let solid = json!({"kind": "solid", "volume": {"status": "measured"}});
        let mut rep = report();
        rep["measure"]["bodies"] = json!([solid.clone()]);
        let mut r = Readings::default();
        read_measure(&rep, &mut r);
        assert_eq!(r.volume, Some(6000.0));
        // No list at all is accepted (older reports); a list that doesn't add up is not.
        let sheet = json!({"kind": "sheet", "volume": {"status": "measured"}});
        let unmeasured = json!({"kind": "solid", "volume": {"status": "unavailable"}});
        for bodies in [
            json!([]),
            json!([solid.clone(), solid.clone()]),
            json!([sheet]),
            json!([unmeasured]),
            json!([{}]),
        ] {
            let mut rep = report();
            rep["measure"]["bodies"] = bodies.clone();
            let mut r = Readings::default();
            read_measure(&rep, &mut r);
            assert_eq!(r.volume, None, "{bodies}");
            assert_eq!(r.bodies, 1);
        }
        // A non-array `bodies` counts as absent.
        let mut rep = report();
        rep["measure"]["bodies"] = json!("many");
        let mut r = Readings::default();
        read_measure(&rep, &mut r);
        assert_eq!(r.volume, Some(6000.0));
    }

    #[test]
    fn bbox_needs_status_unit_all_six_finite_numbers_and_ordered_corners() {
        let mut r = Readings::default();
        for (key, value) in [
            ("status", json!("estimated")),
            ("unit", json!("in")),
            ("unit", json!(null)),
        ] {
            let mut rep = report();
            rep["measure"]["document"]["bbox"][key] = value;
            measured(&mut r, &rep);
            assert_eq!(r.bbox, None);
            assert!(r.volume.is_some());
        }
        for key in ["min", "max"] {
            for axis in ["x", "y", "z"] {
                let mut rep = report();
                rep["measure"]["document"]["bbox"][key][axis] = json!("1");
                measured(&mut r, &rep);
                assert_eq!(r.bbox, None, "{key}.{axis} text");
                let mut rep = report();
                rep["measure"]["document"]["bbox"][key]
                    .as_object_mut()
                    .unwrap()
                    .remove(axis);
                measured(&mut r, &rep);
                assert_eq!(r.bbox, None, "{key}.{axis} missing");
            }
        }
        let mut rep = report();
        rep["measure"]["document"]["bbox"]["min"]["y"] = json!(101.0);
        measured(&mut r, &rep);
        assert_eq!(r.bbox, None, "min above max");
        // A flat box (min == max on an axis) is allowed.
        let mut rep = report();
        rep["measure"]["document"]["bbox"]["max"]["z"] = json!(0.0);
        measured(&mut r, &rep);
        assert!(r.bbox.is_some());
        // A report with no box at all.
        let mut rep = report();
        rep["measure"]["document"]
            .as_object_mut()
            .unwrap()
            .remove("bbox");
        measured(&mut r, &rep);
        assert_eq!(r.bbox, None);
    }

    fn conservative(boundary: Value) -> Value {
        let mut rep = report();
        let b = &mut rep["measure"]["document"]["bbox"];
        b["kind"] = json!("conservative");
        b["boundary"] = boundary;
        rep
    }

    #[test]
    fn a_conservative_box_is_used_only_when_its_boundary_agrees() {
        let mut r = Readings::default();
        let agree = json!({"min": {"x": 0.01, "y": 0.0, "z": -0.01}, "max": {"x": 30.0, "y": 99.99, "z": 2.01}});
        measured(&mut r, &conservative(agree));
        assert_eq!(r.bbox, Some([[0., 0., 0.], [30., 100., 2.]]));
        // Off by more than 0.02 on one axis.
        let off = json!({"min": {"x": 0.0, "y": 0.0, "z": 0.0}, "max": {"x": 30.0, "y": 100.0, "z": 2.5}});
        measured(&mut r, &conservative(off));
        assert_eq!(r.bbox, None);
        assert_eq!(
            r.volume,
            Some(6000.0),
            "the volume is read before the box is judged"
        );
        // No boundary, or a partial one: no tight box.
        measured(&mut r, &conservative(json!(null)));
        assert_eq!(r.bbox, None);
        let partial =
            json!({"min": {"x": 0.0, "y": 0.0}, "max": {"x": 30.0, "y": 100.0, "z": 2.0}});
        measured(&mut r, &conservative(partial));
        assert_eq!(r.bbox, None);
        // Any other kind ignores a boundary entirely.
        let mut rep = conservative(json!({"min": {"x": 5.0}}));
        rep["measure"]["document"]["bbox"]["kind"] = json!("exact");
        measured(&mut r, &rep);
        assert!(r.bbox.is_some());
    }

    #[test]
    fn a_plate_reveals_its_thickness_only_when_it_is_a_full_six_face_box() {
        let sheet = |k: Option<f64>, rad: Option<f64>, t: Option<f64>| Readings {
            sheet: Sheet {
                k_factor: k,
                bend_radius: rad,
                thickness: t,
                ..Default::default()
            },
            ..Default::default()
        };
        let run = |mut r: Readings, rep: &Value| {
            read_measure(rep, &mut r);
            r
        };
        // Either a K-factor or a radius is enough to say this is a sheet.
        for (k, rad) in [(Some(0.5), None), (None, Some(2.0)), (Some(0.5), Some(2.0))] {
            let r = run(sheet(k, rad, None), &report());
            assert_eq!(r.sheet.thickness, Some(2.0));
        }
        // Not a sheet reading, or a thickness already known: left alone.
        assert_eq!(
            run(sheet(None, None, None), &report()).sheet.thickness,
            None
        );
        assert_eq!(
            run(sheet(Some(0.5), None, Some(1.0)), &report())
                .sheet
                .thickness,
            Some(1.0)
        );
        // Wrong faces, wrong bodies, or a volume that isn't the box's: not a plain plate.
        let mut rep = report();
        rep["measure"]["document"]["faces"] = json!(7);
        assert_eq!(
            run(sheet(Some(0.5), None, None), &rep).sheet.thickness,
            None
        );
        let mut rep = report();
        rep["measure"]["document"]["bodies"] = json!(2);
        rep["measure"].as_object_mut().unwrap().remove("bodies");
        assert_eq!(
            run(sheet(Some(0.5), None, None), &rep).sheet.thickness,
            None
        );
        let mut rep = report();
        rep["measure"]["document"]["closed_volume"]["value"] = json!(5000.0);
        assert_eq!(
            run(sheet(Some(0.5), None, None), &rep).sheet.thickness,
            None
        );
        let mut rep = report();
        rep["measure"]["document"]["closed_volume"]["status"] = json!("unavailable");
        assert_eq!(
            run(sheet(Some(0.5), None, None), &rep).sheet.thickness,
            None
        );
    }

    // ---- judge ----

    #[test]
    fn without_an_expectation_the_file_is_checked_by_hand() {
        let (v, s, n) = judge_it(&Readings::default(), None);
        assert_eq!(v, Verdict::Unchecked);
        assert!(s.contains("by hand"));
        assert!(n.is_empty());
    }

    #[test]
    fn a_matching_part_matches() {
        let r = full_readings();
        let e = expect(Sheet::default());
        let (v, s, n) = judge_it(&r, Some(&e));
        assert_eq!(v, Verdict::Match, "{s} {n:?}");
        assert!(s.contains("W01a matches"));
        assert!(n.is_empty());
    }

    #[test]
    fn a_wrong_volume_or_box_is_a_mismatch_with_the_recipe_summary() {
        let mut r = full_readings();
        r.volume = Some(5000.0);
        let (v, s, n) = judge_it(&r, Some(&expect(Sheet::default())));
        assert_eq!(v, Verdict::Mismatch);
        assert_eq!(s, "W01a opens fine, but it doesn't match the recipe yet.");
        assert!(n.iter().any(|x| x.contains("volume")), "{n:?}");
    }

    #[test]
    fn unmeasured_volume_and_box_are_unchecked_not_mismatches() {
        let e = expect(Sheet::default());
        let (v, s, n) = judge_it(&Readings::default(), Some(&e));
        assert_eq!(v, Verdict::Unchecked);
        assert_eq!(n.len(), 2);
        assert!(n[0].contains("volume") && n[1].contains("bounding box"));
        assert!(s.starts_with("Got it, and it opens fine."));
        assert!(s.contains("can't tell the volume"));
        // A size-only expectation also needs the box.
        let e = Expect {
            size: Some([1., 2., 3.]),
            ..Default::default()
        };
        let (v, _, n) = judge_it(&Readings::default(), Some(&e));
        assert_eq!(v, Verdict::Unchecked);
        assert_eq!(n.len(), 1);
        // Nothing expected, nothing missing: nothing to ask of the reader.
        let (v, _, n) = judge_it(&Readings::default(), Some(&Expect::default()));
        assert_eq!(v, Verdict::Match);
        assert!(n.is_empty());
    }

    #[test]
    fn a_known_wrong_value_beats_a_missing_one() {
        let mut r = full_readings();
        r.volume = None;
        r.bbox = Some([[0., 0., 0.], [31., 100., 2.]]);
        let (v, s, n) = judge_it(&r, Some(&expect(Sheet::default())));
        assert_eq!(v, Verdict::Mismatch);
        assert!(s.contains("doesn't match"));
        assert!(n.iter().any(|x| x.contains("can't tell the volume")));
    }

    #[test]
    fn manual_recipes_stay_unchecked_even_when_the_numbers_agree() {
        let mut e = expect(Sheet::default());
        e.manual = Some("Check the hole by eye.".into());
        let (v, s, _) = judge_it(&full_readings(), Some(&e));
        assert_eq!(v, Verdict::Unchecked);
        assert!(s.contains("Check the hole by eye."));
    }

    fn want() -> Sheet {
        Sheet {
            thickness: Some(2.0),
            bend_radius: Some(3.0),
            k_factor: Some(0.5),
            ..Default::default()
        }
    }
    fn got() -> Readings {
        let mut r = full_readings();
        r.sheet = Sheet {
            thickness: Some(2.0),
            bend_radius: Some(3.0),
            k_factor: Some(0.5),
            ..Default::default()
        };
        r
    }

    #[test]
    fn sheet_settings_that_agree_match() {
        let (v, s, n) = judge_it(&got(), Some(&expect(want())));
        assert_eq!(v, Verdict::Match, "{s} {n:?}");
        // Inside the tolerances (0.02 mm, 0.0001 K).
        let mut r = got();
        r.sheet.thickness = Some(2.01);
        r.sheet.bend_radius = Some(2.99);
        r.sheet.k_factor = Some(0.5001);
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Match);
    }

    #[test]
    fn each_wrong_sheet_setting_is_a_mismatch_naming_both_numbers() {
        type SheetCase = (fn(&mut Sheet), &'static str);
        let cases: [SheetCase; 3] = [
            (
                |s| s.thickness = Some(2.5),
                "The thickness is 2.5 mm; the recipe gives 2 mm.",
            ),
            (
                |s| s.bend_radius = Some(4.0),
                "The bend radius is 4 mm; the recipe gives 3 mm.",
            ),
            (
                |s| s.k_factor = Some(0.44),
                "The K-factor is 0.44; the recipe gives 0.5.",
            ),
        ];
        for (change, note) in cases {
            let mut r = got();
            change(&mut r.sheet);
            let (v, s, n) = judge_it(&r, Some(&expect(want())));
            assert_eq!(v, Verdict::Mismatch);
            assert!(s.contains("doesn't match"));
            assert_eq!(n, vec![note.to_string()]);
        }
        // Just past each tolerance.
        let mut r = got();
        r.sheet.thickness = Some(2.03);
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Mismatch);
        let mut r = got();
        r.sheet.k_factor = Some(0.5002);
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Mismatch);
    }

    #[test]
    fn a_missing_sheet_setting_is_unchecked_and_only_expected_ones_are_asked_for() {
        let mut r = got();
        r.sheet = Sheet::default();
        let (v, s, n) = judge_it(&r, Some(&expect(want())));
        assert_eq!(v, Verdict::Unchecked);
        assert_eq!(n.len(), 3);
        assert!(s.contains("thickness") && s.contains("bend radius") && s.contains("K-factor"));
        // The recipe only gives a thickness, so the rest isn't asked for.
        let only = Sheet {
            thickness: Some(2.0),
            ..Default::default()
        };
        let (v, _, n) = judge_it(&r, Some(&expect(only)));
        assert_eq!(v, Verdict::Unchecked);
        assert_eq!(n.len(), 1);
        // An expectation with an empty sheet block asks for nothing.
        assert_eq!(
            judge_it(&r, Some(&expect(Sheet::default()))).0,
            Verdict::Match
        );
    }

    #[test]
    fn a_wrong_sheet_setting_wins_over_a_missing_one() {
        let mut r = got();
        r.sheet.thickness = Some(1.0);
        r.sheet.k_factor = None;
        let (v, s, n) = judge_it(&r, Some(&expect(want())));
        assert_eq!(v, Verdict::Mismatch);
        assert!(s.contains("doesn't match"));
        assert_eq!(n.len(), 2);
        assert!(n[1].contains("can't tell the K-factor"));
    }

    #[test]
    fn differing_bend_radii_are_judged_against_the_recipe() {
        let mut r = got();
        r.sheet.bend_radius = None;
        // One of the radii is wrong: mismatch, naming it, even though the other is right.
        r.sheet.bend_radii = vec![3.0, 5.0];
        let (v, _, n) = judge_it(&r, Some(&expect(want())));
        assert_eq!(v, Verdict::Mismatch);
        assert_eq!(
            n,
            vec!["The bend radius is 5 mm; the recipe gives 3 mm.".to_string()]
        );
        // All close to the target and complete: they match.
        r.sheet.bend_radii = vec![3.0, 3.01];
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Match);
        // All close but a flange is unread: can't say.
        r.sheet.bend_radius_incomplete = true;
        let (v, _, n) = judge_it(&r, Some(&expect(want())));
        assert_eq!(v, Verdict::Unchecked);
        assert!(n[0].contains("bend radius"));
        // Incomplete with a wrong known one is still a mismatch.
        r.sheet.bend_radii = vec![9.0];
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Mismatch);
        // Incomplete and nothing known.
        r.sheet.bend_radii = vec![];
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Unchecked);
    }

    #[test]
    fn differing_k_factors_are_judged_with_the_tight_tolerance() {
        let mut r = got();
        r.sheet.k_factor = None;
        r.sheet.k_factors = vec![0.5, 0.5003];
        let (v, _, n) = judge_it(&r, Some(&expect(want())));
        assert_eq!(v, Verdict::Mismatch);
        assert_eq!(
            n,
            vec!["The K-factor is 0.5003; the recipe gives 0.5.".to_string()]
        );
        r.sheet.k_factors = vec![0.5, 0.50005];
        assert_eq!(judge_it(&r, Some(&expect(want()))).0, Verdict::Match);
        // With no target for K there is nothing to disagree with.
        let mut w = want();
        w.k_factor = None;
        assert_eq!(judge_it(&r, Some(&expect(w))).0, Verdict::Match);
    }

    #[test]
    fn a_revision_that_left_the_part_open_stays_unchecked() {
        let h: crate::changes::History = serde_json::from_str(
            r#"{"W01": [{"rev": 2, "booklet": "1.1", "kind": "remake", "what": "x",
                "files": {"W01a": {"unchecked_before": true, "redo": "again"}}}]}"#,
        )
        .unwrap();
        let (v, s, _) = judge("W01a", &got(), Some(&expect(want())), 1, &h);
        assert_eq!(v, Verdict::Unchecked);
        assert!(s.contains("r1 of W01"));
        // A short id doesn't panic when the recipe is cut out of it.
        let (v, _, _) = judge("W", &got(), Some(&expect(want())), 1, &h);
        assert_eq!(v, Verdict::Match);
        let (v, _, _) = judge("€€", &got(), Some(&expect(want())), 1, &h);
        assert_eq!(v, Verdict::Match);
    }

    // ---- decode ----

    fn scratch(name: &str) -> PathBuf {
        let d = PathBuf::from("/var/tmp").join(format!("sw-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&d);
        std::fs::create_dir_all(&d).unwrap();
        d
    }
    fn tools(prog: &Path) -> Tools {
        Tools {
            cadmpeg_inventor: prog.to_path_buf(),
            cadmpeg_f3d: PathBuf::new(),
            solidcraft_cli: PathBuf::new(),
            timeout_secs: 30,
        }
    }

    #[test]
    fn decode_of_a_missing_input_is_an_error_not_a_panic() {
        let d = scratch("missing");
        let err = decode(
            &tools(Path::new("/nonexistent")),
            &d.join("nope.sldprt"),
            &d.join("w"),
        )
        .unwrap_err();
        assert!(!err.is_empty());
    }

    fn can_sandbox() -> bool {
        let probe = Command::new("bwrap")
            .args(["--ro-bind", "/", "/", "--unshare-all", "true"])
            .stderr(std::process::Stdio::null())
            .status()
            .is_ok_and(|s| s.success());
        if !probe {
            assert!(
                std::env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref() != Ok("1"),
                "bubblewrap can't create namespaces here, and FIXTURE_CHECK_REQUIRE_BWRAP=1"
            );
            eprintln!("SKIP sandbox: bwrap cannot create namespaces here");
        }
        probe
    }

    /// A stand-in decoder: `dump` writes `dump.json` from `$DUMP`, `measure` prints `$MEASURE`.
    fn fake_decoder(dir: &Path, dump: &str, measure: &str, measure_exit: i32) -> PathBuf {
        use std::os::unix::fs::PermissionsExt;
        let prog = dir.join("fake-cadmpeg");
        let script = format!(
            "#!/bin/sh\ncase \"$1\" in\n dump) cat > dump.json <<'EOF2'\n{dump}\nEOF2\n ;;\n measure) cat <<'EOF2'\n{measure}\nEOF2\n echo measure-log >&2; exit {measure_exit} ;;\nesac\n"
        );
        std::fs::write(&prog, script).unwrap();
        std::fs::set_permissions(&prog, std::fs::Permissions::from_mode(0o755)).unwrap();
        prog
    }

    #[test]
    fn decode_reads_the_dump_and_the_measurement() {
        if !can_sandbox() {
            return;
        }
        let d = scratch("ok");
        let (f, p) = plate();
        let mut dp = dump(f, p);
        dp["units"] = json!({"length": "millimeter"});
        let prog = fake_decoder(&d, &dp.to_string(), &report().to_string(), 0);
        let input = d.join("a.sldprt");
        std::fs::write(&input, b"not really a part").unwrap();
        let (r, log) = decode(&tools(&prog), &input, &d.join("work")).unwrap();
        assert_eq!(r.sheet.thickness, Some(2.0));
        assert_eq!(r.volume, Some(6000.0));
        assert_eq!(r.faces, 6);
        assert_eq!(r.source.as_deref(), Some("native:cadmpeg"));
        // The command and worker use this same entry point for the same upload.
        let (again, _) = decode(&tools(&prog), &input, &d.join("work-again")).unwrap();
        assert_eq!(serde_json::to_value(&r).unwrap(), serde_json::to_value(&again).unwrap());
        assert!(log.contains("== cadmpeg measure") && log.contains("measure-log"));
        assert!(d.join("work/input.sldprt").exists());
    }

    #[test]
    fn decode_refuses_non_millimeter_documents_and_survives_bad_measure_output() {
        if !can_sandbox() {
            return;
        }
        let d = scratch("units");
        let input = d.join("a.sldprt");
        std::fs::write(&input, b"x").unwrap();
        let inch = json!({"units": {"length": "inch"}}).to_string();
        let prog = fake_decoder(&d, &inch, "{}", 0);
        let err = decode(&tools(&prog), &input, &d.join("w1")).unwrap_err();
        assert!(err.contains("not millimeters"));
        // No units at all is just as unsafe.
        let prog = fake_decoder(&d, "{}", "{}", 0);
        assert!(decode(&tools(&prog), &input, &d.join("w2"))
            .unwrap_err()
            .contains("not millimeters"));
        // A dump that isn't JSON.
        let prog = fake_decoder(&d, "not json", "{}", 0);
        assert!(decode(&tools(&prog), &input, &d.join("w3")).is_err());
        // Good dump; the measurement is junk, or the tool fails: readings stay empty, no error.
        let mm = json!({"units": {"length": "millimeter"}}).to_string();
        for (out, code) in [("not json", 0), (&report().to_string(), 3)] {
            let prog = fake_decoder(&d, &mm, out, code);
            let (r, _) = decode(&tools(&prog), &input, &d.join(format!("w4-{code}"))).unwrap();
            assert!(r.volume.is_none() && r.bbox.is_none() && r.bodies == 0);
        }
    }
}
