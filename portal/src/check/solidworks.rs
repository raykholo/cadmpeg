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

fn feature_kind(feature: &Value) -> Option<&str> {
    let definition = &feature["definition"];
    match definition["kind"].as_str() {
        Some("operation") => definition["value"]["value"]["kind"].as_str(),
        Some("native") => definition["value"]["kind"].as_str(),
        _ => definition["kind"].as_str(),
    }
}

/// Typed parameter values are already in document units. Raw native D1 strings can instead
/// be metres; never interpret those or infer a setting from a feature's display name.
pub fn read_sheet(dump: &Value) -> Sheet {
    let model = &dump["model"];
    let features = model["features"]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default();
    let parameters = model["parameters"]
        .as_array()
        .map(Vec::as_slice)
        .unwrap_or_default();
    let values = |kind: &str, name: &str, length: bool| -> Vec<f64> {
        features
            .iter()
            .filter(|f| f["suppressed"] != true && feature_kind(f) == Some(kind))
            .flat_map(|f| parameters.iter().filter(move |p| p["owner"] == f["id"]))
            .filter(|p| p["name"] == name)
            .filter(|p| {
                if length && name != "Thickness" {
                    p["value"]["kind"] == "length"
                } else {
                    matches!(
                        p["value"]["kind"].as_str(),
                        Some("length" | "real" | "integer")
                    )
                }
            })
            .filter_map(|p| p["value"]["value"].as_f64())
            .filter(|n| n.is_finite())
            .collect()
    };
    let unique = |v: Vec<f64>| -> Option<f64> {
        let first = *v.first()?;
        v.iter().all(|n| close(*n, first, 1e-8)).then_some(first)
    };
    // The flange owns its radius; EdgeBend's anonymous D slots can instead be flange
    // offsets. Use its typed length only when no Edge-Flange radius is exposed.
    let flange = values("Edge-Flange", "D1", true);
    let bend = values("EdgeBend", "D1", true);
    let has_bends = features.iter().any(|f| {
        f["suppressed"] != true && matches!(feature_kind(f), Some("Edge-Flange" | "EdgeBend"))
    });
    let radius = if !flange.is_empty() {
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
        .filter(|f| f["suppressed"] != true && feature_kind(f) == Some("Sheet-Metal"))
        .any(|f| {
            parameters
                .iter()
                .any(|p| p["owner"] == f["id"] && p["name"] == "D7")
        });
    let flanges: Vec<_> = features
        .iter()
        .filter(|f| f["suppressed"] != true && feature_kind(f) == Some("Edge-Flange"))
        .collect();
    let flange_k: Vec<Option<f64>> = flanges
        .iter()
        .map(|f| {
            let p = parameters
                .iter()
                .find(|p| p["owner"] == f["id"] && p["name"] == "D2")?;
            // The flange's K-factor may retain only a plain, unitless expression. Do not
            // use EdgeBend D2 here: that slot can be a component of a flange offset.
            p["value"]["value"]
                .as_f64()
                .or_else(|| p["expression"].as_str()?.parse::<f64>().ok())
                .filter(|v| v.is_finite() && (0.0..=1.0).contains(v))
        })
        .collect();
    let complete_k = flange_k.iter().all(Option::is_some);
    let k_values = if flanges.is_empty() {
        values("Sheet-Metal", "D2", false)
    } else {
        flange_k.into_iter().flatten().collect()
    };
    let radius_count = features
        .iter()
        .filter(|f| {
            f["suppressed"] != true
                && feature_kind(f)
                    == Some(if flanges.is_empty() {
                        "EdgeBend"
                    } else {
                        "Edge-Flange"
                    })
        })
        .count();
    let radius_incomplete = has_bends && radius.len() != radius_count;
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
        thickness: if has_override {
            unique(values("Sheet-Metal", "D7", true))
        } else {
            unique(values("Sheet-Metal", "Thickness", true))
        },
        bend_radius,
        k_factor,
        bend_radii: if has_bends && bend_radius.is_none() {
            radius
        } else {
            vec![]
        },
        k_factors: if !flanges.is_empty() && k_factor.is_none() {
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
                        notes.push(format!(
                            "The {name} is {}{unit}; the recipe gives {}{unit}.",
                            fmt_num(got),
                            fmt_num(target)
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
