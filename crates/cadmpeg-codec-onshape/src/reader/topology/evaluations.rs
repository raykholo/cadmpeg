// SPDX-License-Identifier: Apache-2.0

use cadmpeg_core::serde_erase::json;
use cadmpeg_core::{decode::DecodeContext, json, CodecError};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::{ids::ProductDefinitionId, CadIr};
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

use super::{cross, optional_rows, point as xyz, rows, text, unit, vector, Inputs};
use crate::loss::OnshapeLossCode;
use crate::reader::id;

mod boundaries;
mod input_picks;

impl Inputs<'_> {
    pub(in crate::reader) fn evaluations(
        &self,
        ctx: &DecodeContext<'_>,
        ir: &mut CadIr,
        scope: &ProductDefinitionId,
    ) -> Result<(), CodecError> {
        let current: Vec<Value> = ir
            .design
            .scopes
            .iter()
            .filter(|s| s.definition == *scope)
            .flat_map(|s| &s.current)
            .filter_map(|state| json::to_value(&state.at).ok())
            .collect();
        let mut emitted: Vec<Value> = Vec::new();
        let earlier_notes = self.sampling_report.borrow().notes.len();
        let mut assumed = BTreeSet::new();
        let mut base: Option<(String, Resolved, Names)> = None;
        let mut decoded_state: Option<Value> = None;
        let mut previous = json!({"kind":"start","value":id("container", "Part Studio")});
        let steps = self.steps(ir);
        let held = current_inputs(&steps, &current, &previous);
        for Step {
            ordinal,
            native,
            feature_id,
            changes_state,
        } in steps
        {
            if self.indices.contains(&ordinal)
                && !current.contains(&previous)
                && !emitted.contains(&previous)
            {
                emitted.push(previous.clone());
                let result = self
                    .bundle
                    .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
                    .map_err(|e| e.to_string())
                    .and_then(|response| {
                        crate::reader::microversion(response, "microversionId", self.mid)?;
                        records(
                            response,
                            scope,
                            &mut self.sampling_report.borrow_mut(),
                            &mut assumed,
                        )
                    });
                match result {
                    Ok((records, owners, names)) => {
                        let count = records.as_object().map_or(0, |arenas| {
                            arenas
                                .values()
                                .filter_map(Value::as_array)
                                .map(Vec::len)
                                .sum::<usize>()
                        });
                        ctx.charge_entities(
                            cadmpeg_core::decode::u64_from_index(count) + 1,
                            "Onshape rollback evaluation",
                        )?;
                        let evaluation_id = id("evaluation", &format!("{}:{ordinal}", self.prefix));
                        let resolved = resolve(&records);
                        let (state_base, delta, removed, owners) =
                            chain(base.as_ref(), &resolved, &records, &owners);
                        let name_delta = name_delta(base.as_ref().map(|(_, _, n)| n), &names);
                        let evaluation = json!({
                            "id":evaluation_id,
                            "scope":scope,"of":{"kind":"state","value":previous},
                            "status":"current","content":{"base":state_base,
                            "delta":{"records":delta,"removed":removed,"names":name_delta,"owners":owners,
                            "members":{},"instance_bodies":[],"poses":[]}}
                        });
                        decoded_state = Some(previous.clone());
                        base = Some((evaluation_id, resolved, names));
                        ir.design.evaluations.push(
                            json::from_value(evaluation)
                                .map_err(|e| CodecError::malformed(e.to_string()))?,
                        );
                    }
                    Err(reason) => self.sampling_report.borrow_mut().push_coded(
                        native,
                        OnshapeLossCode::EvaluationUnresolved,
                        reason,
                    ),
                }
            }
            if let Some((_, _, names)) = base
                .as_ref()
                .filter(|_| decoded_state.as_ref() == Some(&previous) && !held.contains(&previous))
            {
                input_picks::resolve(ir, &feature_id, names)?;
            }
            if changes_state {
                previous = after(&feature_id);
            }
        }
        for code in assumed {
            let detail = match code {
                OnshapeLossCode::EvaluationFaceSenseAssumed => "a rollback face takes the reversed sense where its orientation is false and the forward sense otherwise; the relation of orientation to the surface normal is assumed",
                OnshapeLossCode::EvaluationReferenceDirectionAssumed => "a rollback plane, cylinder, cone, torus, or circle stores no in-plane or reference direction; the reader takes the axis crossed with the x axis, or with the y axis where the absolute x component of the axis is 0.9 or more",
                OnshapeLossCode::EvaluationCoedgeSenseAssumed => "rollback coedges keep stored order and take orientation false as reversed and true as forward relative to the edge carrier; that orientation relation and radial order by stored occurrence are assumed",
                OnshapeLossCode::EvaluationConeAxisAssumed => "a rollback cone takes its stored axis as the cone axis, its radius at the origin, and its halfAngle as the angle at which the section radius grows along that axis",
                OnshapeLossCode::EvaluationTorusAxisAssumed => "a rollback torus takes its stored axis as the axis of revolution and its origin as the center",
                _ => "a rollback cylinder takes its stored axis as the cylinder axis",
            };
            self.sampling_report.borrow_mut().push_coded(
                "Part Studio rollback states",
                code,
                detail,
            );
        }
        let mut stated = BTreeSet::new();
        let mut position = 0;
        self.sampling_report.borrow_mut().notes.retain(|note| {
            position += 1;
            position <= earlier_notes
                || stated.insert((note.code.to_string(), note.message.clone()))
        });
        Ok(())
    }

    /// The Part Studio features that the design states, in timeline order.
    fn steps(&self, ir: &CadIr) -> Vec<Step<'_>> {
        self.features
            .iter()
            .enumerate()
            .filter_map(|(ordinal, feature)| {
                let native = feature.get("featureId").and_then(Value::as_str)?;
                let feature_id = id("feature", native);
                let decoded = ir
                    .design
                    .features
                    .iter()
                    .find(|f| f.id.as_str() == feature_id)?;
                let changes_state = !decoded.definition.operation.cannot_change_state()
                    && !matches!(decoded.suppressed, Some(Dimension::Literal(true)));
                Some(Step {
                    ordinal,
                    native,
                    feature_id,
                    changes_state,
                })
            })
            .collect()
    }
}

/// A Part Studio feature that the design states.
struct Step<'a> {
    ordinal: usize,
    native: &'a str,
    feature_id: String,
    /// Whether the state after the feature differs from the state before it.
    changes_state: bool,
}

/// The position after the feature `feature`.
fn after(feature: &str) -> Value {
    json!({"kind":"after","value":{"kind":"feature","value":feature}})
}

/// The input states that are also the state at one of the `current` positions.
/// The model geometry holds such a state under its own ids, so no pick of it
/// resolves to a rollback entity.
fn current_inputs(steps: &[Step<'_>], current: &[Value], start: &Value) -> Vec<Value> {
    let mut previous = start.clone();
    let mut held = Vec::new();
    if current.contains(&previous) {
        held.push(previous.clone());
    }
    for step in steps {
        let position = after(&step.feature_id);
        if step.changes_state {
            previous = position.clone();
        }
        if current.contains(&position) {
            held.push(previous.clone());
        }
    }
    held
}

fn records(
    response: &Value,
    scope: &ProductDefinitionId,
    report: &mut crate::reader::Report,
    assumed: &mut BTreeSet<OnshapeLossCode>,
) -> Result<(Value, Value, Names), String> {
    let mut topology = cadmpeg_ir::document::Topology::default();
    let mut owners = serde_json::Map::new();
    let mut names = Names::new();
    let mut name = |kind: &str, entity: &str, native: &str| {
        let entity = json!({"kind":kind,"value":entity});
        names.insert(
            (
                name_rank(kind),
                entity["value"].as_str().unwrap_or_default().to_owned(),
            ),
            (
                entity,
                json!({"native":{"codec":crate::dialect::registry_ids::FORMAT,
                "value":{"kind":"text","value":native}}}),
            ),
        );
    };
    let mut edges = BTreeSet::new();
    for body in rows(response, "bodies")? {
        let native = text(body, "id")?;
        let body_id = id("body", native);
        let region = id("region", native);
        let shell = id("shell", native);
        owners.insert(body_id.clone(), json!(scope));
        name("body", &body_id, native);
        add(&mut topology.bodies, json!({"id":body_id,"kind":"general"}))?;
        add(
            &mut topology.regions,
            json!({"id":region,"body":body_id,"shells":[shell]}),
        )?;
        report.push_coded(native, OnshapeLossCode::EvaluationBoundaryPartial,
            "rollback body uses one general region and shell; exporter must store region and shell membership to prove that grouping; this loss does not mark retained face loops or edge endpoints incomplete");
        let mut vertices = std::collections::BTreeSet::new();
        for vertex in optional_rows(body, "vertices")? {
            let native = text(vertex, "id")?;
            vertices.insert(native);
        }
        let mut members = Vec::new();
        let first_edge = topology.edges.len();
        let mut open_arcs = 0_usize;
        for edge in optional_rows(body, "edges")? {
            let edge_native = text(edge, "id")?;
            let edge_id = id("edge", edge_native);
            let curve_id = id("curve", text(edge, "id")?);
            let curve = edge.get("curve").unwrap_or(&Value::Null);
            let geometry = retained_carrier(curve, edge_native, false, report, assumed);
            let ends = match optional_rows(edge, "vertices")?
                .iter()
                .map(Value::as_str)
                .collect::<Option<Vec<_>>>()
                .as_deref()
            {
                Some([start, end]) if vertices.contains(start) && vertices.contains(end) => {
                    json!({"start":id("vertex", start),"end":id("vertex", end)})
                }
                Some([closed]) if vertices.contains(closed) => {
                    json!({"start":id("vertex", closed),"end":id("vertex", closed)})
                }
                _ => Value::Null,
            };
            let circle = geometry.pointer("/value/kind").and_then(Value::as_str) == Some("circle");
            let ends = if ends.is_null() {
                match stated_ends(edge)? {
                    Some((start, end)) if !(circle && start == end) => {
                        let mut minted = Vec::new();
                        for (role, position) in [("start", start), ("end", end)] {
                            let native = format!("{edge_native}/{role}");
                            add(
                                &mut topology.points,
                                json!({"id":id("point", &native),"position":xyz(position)}),
                            )?;
                            add(
                                &mut topology.vertices,
                                json!({"id":id("vertex", &native),"point":id("point", &native)}),
                            )?;
                            minted.push(id("vertex", &native));
                        }
                        json!({"start":minted[0],"end":minted[1]})
                    }
                    _ => Value::Null,
                }
            } else {
                ends
            };
            if ends.is_null() && !circle {
                report.push_coded(edge_native, OnshapeLossCode::EvaluationBoundaryPartial,
                    "rollback open edge has no end vertices or end points and is omitted; exporter must store its end vertex ids and points or geometry.startPoint and geometry.endPoint");
                continue;
            }
            add(
                &mut topology.curves,
                json!({"id":curve_id,"geometry":&geometry}),
            )?;
            let mut record = json!({"id":edge_id,"carrier":{"curve":curve_id}});
            if !ends.is_null() {
                let ellipse =
                    geometry.pointer("/value/kind").and_then(Value::as_str) == Some("ellipse");
                open_arcs += usize::from((circle || ellipse) && ends["start"] != ends["end"]);
                record["ends"] = ends;
            }
            name("edge", &edge_id, edge_native);
            add(&mut topology.edges, record)?;
            members.push(json!({"kind":"wire_edge","id":edge_id}));
        }
        if open_arcs > 0 {
            report.push_coded(
                native,
                OnshapeLossCode::EvaluationArcRangeUnstated,
                format!("{open_arcs} circle or ellipse edges of the rollback body state two end vertices and no parameter range; which of the two arcs between the vertices is the edge is not stated"),
            );
        }
        let used: BTreeSet<_> = topology.edges[first_edge..]
            .iter()
            .filter_map(|edge| edge.ends.as_ref())
            .flat_map(|ends| [ends.start.as_str(), ends.end.as_str()])
            .map(str::to_owned)
            .collect();
        for vertex in optional_rows(body, "vertices")? {
            let native = text(vertex, "id")?;
            let vertex_id = id("vertex", native);
            if !used.contains(&vertex_id) {
                members.push(json!({"kind":"free_vertex","id":vertex_id}));
                if body.get("type").and_then(Value::as_str) != Some("POINT") {
                    report.push_coded(
                        native,
                        OnshapeLossCode::EvaluationVertexUnowned,
                        "rollback vertex has no retained edge and is not in a point body; it is kept as a free vertex",
                    );
                }
            }
            let position = vector(
                vertex
                    .get("point")
                    .ok_or("rollback vertex point is missing")?,
                1000.0,
            )?;
            add(
                &mut topology.points,
                json!({"id":id("point", native),"position":xyz(position)}),
            )?;
            add(
                &mut topology.vertices,
                json!({"id":vertex_id,"point":id("point", native)}),
            )?;
            name("vertex", &vertex_id, native);
        }
        add(
            &mut topology.shells,
            json!({"id":shell,"region":region,"members":members,"unstated":"members"}),
        )?;
        edges.extend(
            topology.edges[first_edge..]
                .iter()
                .map(|edge| edge.id.to_string()),
        );
        for face in optional_rows(body, "faces")? {
            let face_native = text(face, "id")?;
            let face_id = id("face", face_native);
            name("face", &face_id, face_native);
            let surface_id = id("surface", text(face, "id")?);
            let surface = face.get("surface").unwrap_or(&Value::Null);
            add(
                &mut topology.surfaces,
                json!({"id":surface_id,"geometry":retained_carrier(surface, face_native, true, report, assumed)}),
            )?;
            let loops = boundaries::face_loops(face, &mut topology, &edges, report, assumed)?;
            add(
                &mut topology.faces,
                json!({"id":face_id,"shell":shell,"surface":surface_id,
                "sense":sense(face, assumed),
                "loops":loops}),
            )?;
        }
    }
    boundaries::radial_rings(&mut topology);
    Ok((
        json::to_value(topology).map_err(|e| e.to_string())?,
        Value::Object(owners),
        names,
    ))
}

type Ends = ([f64; 3], [f64; 3]);

/// The start and end points in millimetres that an edge's geometry states.
fn stated_ends(edge: &Value) -> Result<Option<Ends>, String> {
    let Some(geometry) = edge.get("geometry") else {
        return Ok(None);
    };
    match (geometry.get("startPoint"), geometry.get("endPoint")) {
        (Some(start), Some(end)) => Ok(Some((vector(start, 1000.0)?, vector(end, 1000.0)?))),
        _ => Ok(None),
    }
}

fn add<T: serde::de::DeserializeOwned>(arena: &mut Vec<T>, value: Value) -> Result<(), String> {
    arena.push(json::from_value(value).map_err(|e| e.to_string())?);
    Ok(())
}

fn carrier(
    row: &Value,
    surface: bool,
    assumed: &mut BTreeSet<OnshapeLossCode>,
) -> Result<Value, String> {
    let point = |key| {
        vector(
            row.get(key).ok_or_else(|| {
                format!("rollback carrier point {key} is missing; the exporter must store {key}")
            })?,
            1000.0,
        )
    };
    let direction = |key| {
        unit(vector(
            row.get(key).ok_or_else(|| {
                format!(
                    "rollback carrier direction {key} is missing; the exporter must store {key}"
                )
            })?,
            1.0,
        )?)
    };
    let reference = |axis: [f64; 3]| {
        unit(cross(
            axis,
            if axis[0].abs() < 0.9 {
                [1.0, 0.0, 0.0]
            } else {
                [0.0, 1.0, 0.0]
            },
        ))
    };
    let kind = text(row, "type")?;
    match (surface, kind) {
        (true, "PLANE" | "CYLINDER" | "CONE" | "TORUS") | (false, "CIRCLE") => {
            assumed.insert(OnshapeLossCode::EvaluationReferenceDirectionAssumed);
        }
        _ => {}
    }
    match (surface, kind) {
        (true, "CYLINDER") => {
            assumed.insert(OnshapeLossCode::EvaluationCylinderAxisAssumed);
        }
        (true, "CONE") => {
            assumed.insert(OnshapeLossCode::EvaluationConeAxisAssumed);
        }
        (true, "TORUS") => {
            assumed.insert(OnshapeLossCode::EvaluationTorusAxisAssumed);
        }
        _ => {}
    }
    let geometry = match (surface, kind) {
        (true, "PLANE") => {
            let normal = direction("normal")?;
            json!({"kind":"plane","origin":xyz(point("origin")?),"normal":xyz(normal),"u_axis":xyz(reference(normal)?)})
        }
        (true, "CYLINDER") => {
            let axis = direction("axis")?;
            json!({"kind":"cylinder","origin":xyz(point("origin")?),"axis":xyz(axis),"ref_direction":xyz(reference(axis)?),"radius":crate::reader::number(row,"radius")?*1000.0})
        }
        (true, "CONE") => {
            let axis = direction("axis")?;
            let half_angle = crate::reader::number(row, "halfAngle")?;
            if half_angle <= 0.0 || half_angle >= std::f64::consts::FRAC_PI_2 {
                return Err(
                    "rollback cone halfAngle is not between zero and a right angle in radians; the exporter must store that angle"
                        .to_owned(),
                );
            }
            validated_surface(
                &json!({"kind":"cone","origin":xyz(point("origin")?),"axis":xyz(axis),
                "ref_direction":xyz(reference(axis)?),
                "radius":crate::reader::number(row,"radius")?*1000.0,"ratio":1.0,
                "half_angle":half_angle}),
            )?
        }
        (true, "TORUS") => {
            let axis = direction("axis")?;
            validated_surface(
                &json!({"kind":"torus","center":xyz(point("origin")?),"axis":xyz(axis),
                "ref_direction":xyz(reference(axis)?),
                "major_radius":crate::reader::number(row,"majorRadius")?*1000.0,
                "minor_radius":crate::reader::number(row,"minorRadius")?*1000.0}),
            )?
        }
        (false, "LINE") => {
            json!({"kind":"line","origin":xyz(point("origin")?),"direction":xyz(direction("direction")?)})
        }
        (false, "CIRCLE") => {
            let axis = if row.get("normal").is_some() {
                direction("normal")?
            } else {
                direction("direction")?
            };
            json!({"kind":"circle","center":xyz(point("origin")?),"axis":xyz(axis),"ref_direction":xyz(reference(axis)?),"radius":crate::reader::number(row,"radius")?*1000.0})
        }
        (false, "ELLIPSE") => {
            let ellipse = json!({"kind":"ellipse","center":xyz(point("origin")?),
                "axis":xyz(direction("normal")?),
                "major_direction":xyz(direction("majorAxis")?),
                "major_radius":crate::reader::number(row,"majorRadius")?*1000.0,
                "minor_radius":crate::reader::number(row,"minorRadius")?*1000.0});
            let validated: cadmpeg_ir::geometry::CurveGeometry =
                json::from_value(json!({"kind":"solved","value":ellipse}))
                    .map_err(|e| e.to_string())?;
            json::to_value(validated)
                .map_err(|e| e.to_string())?
                .get("value")
                .cloned()
                .ok_or("validated ellipse has no solved carrier")?
        }
        _ => {
            return Err(format!(
                "rollback carrier type {kind} is not supported; the exporter must store a supported analytic carrier or a complete spline definition"
            ));
        }
    };
    Ok(json!({"kind":"solved","value":geometry}))
}

/// The solved form of `surface`, where its parameters state a surface.
fn validated_surface(surface: &Value) -> Result<Value, String> {
    let validated: cadmpeg_ir::geometry::SurfaceGeometry =
        json::from_value(json!({"kind":"solved","value":surface})).map_err(|e| e.to_string())?;
    json::to_value(validated)
        .map_err(|e| e.to_string())?
        .get("value")
        .cloned()
        .ok_or_else(|| "validated surface has no solved carrier".to_owned())
}

fn retained_carrier(
    row: &Value,
    native: &str,
    surface: bool,
    report: &mut crate::reader::Report,
    assumed: &mut BTreeSet<OnshapeLossCode>,
) -> Value {
    let mut found = BTreeSet::new();
    let result = carrier(row, surface, &mut found);
    if result.is_ok() {
        assumed.append(&mut found);
    }
    result.unwrap_or_else(|reason| {
        report.push_coded(native, OnshapeLossCode::EvaluationUnresolved, reason);
        json!({"kind":"solved","value":{"kind":"unknown"}})
    })
}

fn sense(face: &Value, assumed: &mut BTreeSet<OnshapeLossCode>) -> &'static str {
    assumed.insert(OnshapeLossCode::EvaluationFaceSenseAssumed);
    if face.get("orientation").and_then(Value::as_bool) == Some(false) {
        "reversed"
    } else {
        "forward"
    }
}

/// Each arena's records of one state by id.
type Resolved = BTreeMap<String, BTreeMap<String, Value>>;

/// The name entries of one state: the entity and its entry, in `EntityRef` order.
type Names = BTreeMap<(u8, String), (Value, Value)>;

/// The rank of a record kind in `EntityRef` variant order.
fn name_rank(kind: &str) -> u8 {
    match kind {
        "body" => 0,
        "face" => 1,
        "edge" => 2,
        _ => 3,
    }
}

/// The name table entries of a state against its base's: each new or changed
/// entry, and `null` for each entry only the base holds.
fn name_delta(base: Option<&Names>, names: &Names) -> Value {
    let empty = Names::new();
    let before = base.unwrap_or(&empty);
    let mut delta: BTreeMap<&(u8, String), Value> = names
        .iter()
        .filter(|(key, entry)| before.get(*key) != Some(*entry))
        .map(|(key, (entity, entry))| (key, json!([entity, entry])))
        .collect();
    delta.extend(
        before
            .iter()
            .filter(|(key, _)| !names.contains_key(*key))
            .map(|(key, (entity, _))| (key, json!([entity, null]))),
    );
    Value::Array(delta.into_values().collect())
}

fn resolve(records: &Value) -> Resolved {
    records
        .as_object()
        .into_iter()
        .flatten()
        .map(|(arena, rows)| {
            let rows = rows
                .as_array()
                .into_iter()
                .flatten()
                .filter_map(|row| Some((row.get("id")?.as_str()?.to_owned(), row.clone())))
                .collect();
            (arena.clone(), rows)
        })
        .collect()
}

/// The base, records, removed list, and owners of a state stored in full,
/// based on the nearest earlier stored state and sharing each record whose
/// id and content that state holds.
fn chain(
    base: Option<&(String, Resolved, Names)>,
    resolved: &Resolved,
    records: &Value,
    owners: &Value,
) -> (Value, Value, Vec<Value>, Value) {
    let Some((base_id, earlier, _)) = base else {
        return (
            json!({"kind":"empty"}),
            records.clone(),
            Vec::new(),
            owners.clone(),
        );
    };
    let empty = BTreeMap::new();
    let mut delta = serde_json::Map::new();
    for (arena, rows) in resolved {
        let before = earlier.get(arena).unwrap_or(&empty);
        let changed: Vec<Value> = rows
            .iter()
            .filter(|(id, row)| before.get(id.as_str()) != Some(*row))
            .map(|(_, row)| row.clone())
            .collect();
        delta.insert(arena.clone(), Value::Array(changed));
    }
    let mut removed = Vec::new();
    let mut owner_delta = serde_json::Map::new();
    for (arena, rows) in earlier {
        let now = resolved.get(arena).unwrap_or(&empty);
        for id in rows.keys().filter(|id| !now.contains_key(*id)) {
            removed.push(json!({"kind":record_kind(arena),"value":id}));
            if arena == "bodies" {
                owner_delta.insert(id.clone(), Value::Null);
            }
        }
    }
    let before = earlier.get("bodies").unwrap_or(&empty);
    for (body, owner) in owners.as_object().into_iter().flatten() {
        if !before.contains_key(body) {
            owner_delta.insert(body.clone(), owner.clone());
        }
    }
    (
        json!({"kind":"evaluation","value":base_id}),
        Value::Object(delta),
        removed,
        Value::Object(owner_delta),
    )
}

fn record_kind(arena: &str) -> &str {
    match arena {
        "bodies" => "body",
        "vertices" => "vertex",
        other => other.strip_suffix('s').unwrap_or(other),
    }
}

pub(super) fn require_surface_carrier(surface: &Value) -> Result<(), String> {
    carrier(surface, true, &mut BTreeSet::new()).map(|_| ())
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn cone_carrier_keeps_the_stored_tip_axis_and_half_angle() {
        let row = json!({"type":"CONE","origin":{"x":0.0,"y":0.0,"z":-0.003},
            "axis":{"x":0.0,"y":0.0,"z":-1.0},"radius":0.0,"halfAngle":0.5});
        let mut assumed = BTreeSet::new();
        let result = carrier(&row, true, &mut assumed).unwrap();
        assert_eq!(result["value"]["kind"], "cone");
        assert_eq!(result["value"]["origin"]["z"], -3.0);
        assert_eq!(result["value"]["axis"]["z"], -1.0);
        assert_eq!(result["value"]["radius"], 0.0);
        assert_eq!(result["value"]["ratio"], 1.0);
        assert_eq!(result["value"]["half_angle"], 0.5);
        assert_eq!(
            assumed.into_iter().collect::<Vec<_>>(),
            [
                OnshapeLossCode::EvaluationReferenceDirectionAssumed,
                OnshapeLossCode::EvaluationConeAxisAssumed
            ]
        );
        let mut invalid = row;
        invalid["radius"] = json!(-0.001);
        assert!(carrier(&invalid, true, &mut BTreeSet::new()).is_err());
    }

    #[test]
    fn cone_half_angle_outside_an_acute_angle_leaves_the_carrier_unknown() {
        for half_angle in [-0.5, 0.0, std::f64::consts::FRAC_PI_2, 30.0] {
            let row = json!({"type":"CONE","origin":{"x":0.0,"y":0.0,"z":0.0},
                "axis":{"x":0.0,"y":0.0,"z":1.0},"radius":0.001,"halfAngle":half_angle});
            let mut report = crate::reader::Report::default();
            let mut assumed = BTreeSet::new();
            let result = retained_carrier(&row, "taper", true, &mut report, &mut assumed);
            assert_eq!(result["value"]["kind"], "unknown", "{half_angle}");
            assert!(assumed.is_empty());
            assert_eq!(report.notes.len(), 1);
            assert!(OnshapeLossCode::EvaluationUnresolved.matches(&report.notes[0]));
        }
    }

    #[test]
    fn torus_carrier_keeps_the_stored_frame_and_radii() {
        let row = json!({"type":"TORUS","origin":{"x":0.0,"y":0.001,"z":0.0},
            "axis":{"x":0.0,"y":0.0,"z":1.0},"majorRadius":0.004,"minorRadius":0.0005});
        let result = carrier(&row, true, &mut BTreeSet::new()).unwrap();
        assert_eq!(result["value"]["kind"], "torus");
        assert_eq!(result["value"]["center"]["y"], 1.0);
        assert_eq!(result["value"]["axis"]["z"], 1.0);
        assert_eq!(result["value"]["major_radius"], 4.0);
        assert_eq!(result["value"]["minor_radius"], 0.5);
        let mut invalid = row;
        invalid["minorRadius"] = json!("wide");
        assert!(carrier(&invalid, true, &mut BTreeSet::new()).is_err());
    }

    #[test]
    fn ellipse_carrier_keeps_the_stored_frame_and_radii() {
        let row = json!({"type":"ELLIPSE",
            "origin":{"x":0.003,"y":0.0,"z":0.0},
            "normal":{"x":0.0,"y":0.0,"z":1.0},
            "majorAxis":{"x":1.0,"y":0.0,"z":0.0},
            "majorRadius":0.004,"minorRadius":0.002});
        let mut assumed = BTreeSet::new();
        let result = carrier(&row, false, &mut assumed).unwrap();
        let validated: cadmpeg_ir::geometry::CurveGeometry =
            json::from_value(result.clone()).unwrap();
        assert_eq!(json::to_value(validated).unwrap(), result);
        assert_eq!(result["value"]["center"]["x"], 3.0);
        assert_eq!(result["value"]["major_radius"], 4.0);
        assert_eq!(result["value"]["minor_radius"], 2.0);
        assert_eq!(result["value"]["major_direction"]["x"], 1.0);
        assert!(assumed.is_empty());
        let mut invalid = row;
        invalid["minorRadius"] = json!(-0.002);
        assert!(carrier(&invalid, false, &mut assumed).is_err());
    }
}
