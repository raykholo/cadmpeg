// SPDX-License-Identifier: Apache-2.0
#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use crate::reader::MM_PER_METRE;
use cadmpeg_core::serde_erase::json;
use cadmpeg_core::text::NonBlankString;
use cadmpeg_core::{decode::DecodeContext, json, CodecError};
use cadmpeg_ir::declared_measures::{
    DeclaredMeasure, DeclaredQuantity, DeclaredTarget, MeasureBasis,
};
use cadmpeg_ir::design::evaluation::{
    BaseChain, Evaluation, EvaluationStatus, HeldChain, HeldState, StateBase, StateDelta,
};
use cadmpeg_ir::design::ids::{ContainerId, EvaluationId};
use cadmpeg_ir::design::names::{NameEntry, NativeName};
use cadmpeg_ir::design::refs::{EntityRef, Evaluated, Member, Position, StateRef};
use cadmpeg_ir::ids::{BodyId, DeclaredMeasureId, EdgeId, FaceId, ProductDefinitionId, VertexId};
use cadmpeg_ir::math::Vector3;
use cadmpeg_ir::scalar::reference::ReferenceRule;
use cadmpeg_ir::scalar::{FiniteReal, UnitVector3};
use cadmpeg_ir::CadIr;
use serde_json::Value;
use std::collections::{BTreeMap, BTreeSet};

use super::{optional_rows, point as xyz, rows, text, vector, Inputs};
use crate::loss::OnshapeLossCode;
use crate::reader::id;

mod arcs;
mod boundaries;
mod input_picks;

impl Inputs<'_> {
    pub(in crate::reader) fn evaluations(
        &self,
        ctx: &DecodeContext<'_>,
        ir: &mut CadIr,
        scope: &ProductDefinitionId,
    ) -> Result<(), CodecError> {
        let current: Vec<Position> = ir
            .design
            .scopes
            .iter()
            .filter(|s| s.definition == *scope)
            .flat_map(|s| &s.current)
            .map(|state| state.at.clone())
            .collect();
        let start = Position::Start(
            ContainerId::mint(id("container", "Part Studio")).map_err(CodecError::malformed)?,
        );
        let feature_positions: std::collections::HashMap<String, usize> = ir
            .design
            .features
            .iter()
            .enumerate()
            .map(|(i, f)| (f.id.as_str().to_owned(), i))
            .collect();
        let effective_current: Vec<Position> = current
            .iter()
            .map(|at| {
                let mut pos = at.clone();
                while let Position::After(Member::Feature(ref fid)) = pos {
                    let Some(&index) = feature_positions.get(fid.as_str()) else {
                        break;
                    };
                    if !ir.design.features[index].is_stateless() {
                        break;
                    }
                    pos = match index.checked_sub(1) {
                        None => start.clone(),
                        Some(prev) => {
                            Position::After(Member::Feature(ir.design.features[prev].id.clone()))
                        }
                    };
                }
                pos
            })
            .collect();
        let mut emitted: BTreeSet<Option<String>> = BTreeSet::new();
        let earlier_notes = self.sampling_report.borrow().notes.len();
        let mut assumed = BTreeSet::new();
        let mut chain = HeldChain::new(
            BaseChain::new(StateBase::Empty, 0, &ctx.policy().limits),
            HeldState::default(),
        );
        let mut owners = Owners::new();
        let mut decoded_state: Option<Position> = None;
        let mut previous = start;
        for (ordinal, feature) in self.features.iter().enumerate() {
            let Some(native) = feature.get("featureId").and_then(Value::as_str) else {
                continue;
            };
            let feature_id = id("feature", native);
            let Some(&feature_index) = feature_positions.get(&feature_id) else {
                continue;
            };
            let decoded = &ir.design.features[feature_index];
            let feature_id = decoded.id.clone();
            let changes_state = !decoded.is_stateless();
            let position_key = match &previous {
                Position::Start(_) => None,
                Position::After(Member::Feature(id)) => Some(id.as_str().to_owned()),
                Position::After(_) => Some(format!("{previous:?}")),
            };
            if self.indices.contains(&ordinal)
                && !current.contains(&previous)
                && !emitted.contains(&position_key)
            {
                emitted.insert(position_key);
                let result = self
                    .bundle
                    .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
                    .map_err(|e| e.to_string())
                    .and_then(|response| {
                        crate::archive::microversion(response, "microversionId", self.mid)?;
                        records(
                            response,
                            scope,
                            &mut self.sampling_report.borrow_mut(),
                            &mut assumed,
                        )
                        .map(|(state, owners)| (state, owners, stated_areas(response)))
                    });
                match result {
                    Ok((state, state_owners, areas)) => {
                        let charge =
                            cadmpeg_core::decode::u64_from_index(state.records.entity_count())
                                .checked_add(1)
                                .ok_or_else(|| {
                                    CodecError::malformed("rollback evaluation entity overflow")
                                })?;
                        ctx.charge_entities(charge, "Onshape rollback evaluation")?;
                        let evaluation_id = EvaluationId::mint(id(
                            "evaluation",
                            &format!("{}:{ordinal}", self.prefix),
                        ))
                        .map_err(CodecError::malformed)?;
                        let mut content = chain.push(evaluation_id.clone(), state)?;
                        content.delta.owners = StateDelta::entries_between(&state_owners, &owners);
                        owners = state_owners;
                        ir.design.evaluations.push(Evaluation {
                            content: Some(content),
                            ..Evaluation::new(
                                evaluation_id,
                                scope.clone(),
                                Evaluated::State(previous.clone()),
                                EvaluationStatus::Current,
                            )
                        });
                        for (role, quantity) in areas {
                            ctx.charge_entities(1, "Onshape rollback area")?;
                            let measure = DeclaredMeasureId::mint(id(
                                "declared_measure",
                                &format!("{}:{ordinal}/{role}", self.prefix),
                            ))
                            .map_err(CodecError::malformed)?;
                            ir.model.declared_measures.push(
                                DeclaredMeasure::new(
                                    measure,
                                    DeclaredTarget::State(StateRef::new(Evaluated::State(
                                        previous.clone(),
                                    ))),
                                    quantity,
                                )
                                .with_basis(MeasureBasis::Cache),
                            );
                        }
                        decoded_state = Some(previous.clone());
                    }
                    Err(reason) => self.sampling_report.borrow_mut().push_coded(
                        native,
                        OnshapeLossCode::EvaluationUnresolved,
                        reason,
                    ),
                }
            }
            if decoded_state.as_ref() == Some(&previous) && !effective_current.contains(&previous) {
                input_picks::resolve(ir, &feature_id, &chain.state().names)?;
            }
            if changes_state {
                previous = Position::After(Member::Feature(feature_id));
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
        let mut position = 0_usize;
        self.sampling_report.borrow_mut().notes.retain(|note| {
            if let Some(next) = position.checked_add(1) {
                position = next;
            }
            position <= earlier_notes
                // message-text: a note that repeats word for word tells the reader nothing new
                || stated.insert((note.code.to_string(), note.message.clone()))
        });
        Ok(())
    }
}

type Owners = BTreeMap<BodyId, ProductDefinitionId>;

/// The area of the faces of the solids of a stored state, and of its sheets, in square
/// millimetres. A kind that the state does not hold, or a face of which states no area, has none.
fn stated_areas(response: &Value) -> Vec<(&'static str, DeclaredQuantity)> {
    let solid = stated_area(response, "SOLID")
        .map(|value| ("solid-area", DeclaredQuantity::SolidArea { value }));
    let sheet = stated_area(response, "SHEET")
        .map(|value| ("sheet-area", DeclaredQuantity::SheetArea { value }));
    solid.into_iter().chain(sheet).collect()
}

fn stated_area(response: &Value, kind: &str) -> Option<FiniteReal> {
    let mut faces = 0_usize;
    let mut total = 0.0;
    for body in rows(response, "bodies").ok()? {
        if text(body, "type").ok()? != kind {
            continue;
        }
        for face in rows(body, "faces").ok()? {
            let area = face.get("area")?.as_f64()?;
            if area < 0.0 {
                return None;
            }
            total += area * 1e6;
            faces = usize::checked_add(faces, 1)?;
        }
    }
    FiniteReal::new(total).filter(|_| faces > 0)
}

fn records(
    response: &Value,
    scope: &ProductDefinitionId,
    report: &mut crate::reader::Report,
    assumed: &mut BTreeSet<OnshapeLossCode>,
) -> Result<(HeldState, Owners), String> {
    let mut topology = cadmpeg_ir::brep::Topology::default();
    let mut owners = Owners::new();
    let mut names = BTreeMap::new();
    let codec = cadmpeg_ir::codec_id!(crate::dialect::registry_ids::FORMAT);
    let mut name = |entity: EntityRef, native: &str| -> Result<(), String> {
        let native = NonBlankString::new(native).ok_or("a rollback entity id is blank")?;
        let entry = NameEntry {
            native: Some(NativeName::text(codec.clone(), native)),
            ..NameEntry::new()
        };
        names.insert(entity, entry);
        Ok(())
    };
    let mut edges = BTreeSet::new();
    for body in rows(response, "bodies")? {
        let native = text(body, "id")?;
        let body_id = id("body", native);
        let region = id("region", native);
        let shell = id("shell", native);
        let owned = BodyId::mint(body_id.as_str()).map_err(|e| e.to_string())?;
        owners.insert(owned.clone(), scope.clone());
        name(EntityRef::Body(owned), native)?;
        add(&mut topology.bodies, json!({"id":body_id,"kind":"general"}))?;
        add(
            &mut topology.regions,
            json!({"id":region,"body":body_id,"shells":[shell]}),
        )?;
        report.push_coded(native, OnshapeLossCode::EvaluationBoundaryPartial,
            "rollback body uses one general region and shell; exporter must store region and shell membership to prove that grouping; this loss does not mark retained face loops or edge endpoints incomplete");
        let mut vertices = BTreeMap::new();
        for vertex in optional_rows(body, "vertices")? {
            let place = vertex.get("point").map(|at| vector(at, 1000.0));
            vertices.insert(text(vertex, "id")?, place.and_then(Result::ok));
        }
        let mut members = Vec::new();
        let first_edge = topology.edges.len();
        let mut open_arcs = 0_usize;
        for edge in optional_rows(body, "edges")? {
            let edge_native = text(edge, "id")?;
            let edge_id = id("edge", edge_native);
            let curve_id = id("curve", text(edge, "id")?);
            let curve = edge.get("curve").unwrap_or(&Value::Null);
            let mut geometry = retained_carrier(curve, edge_native, false, report, assumed);
            let mut places = None;
            let ends = match optional_rows(edge, "vertices")?
                .iter()
                .map(Value::as_str)
                .collect::<Option<Vec<_>>>()
                .as_deref()
            {
                Some([start, end])
                    if vertices.contains_key(start) && vertices.contains_key(end) =>
                {
                    places = vertices[start].zip(vertices[end]);
                    json!({"start":id("vertex", start),"end":id("vertex", end)})
                }
                Some([closed]) if vertices.contains_key(closed) => {
                    places = vertices[closed].map(|at| (at, at));
                    json!({"start":id("vertex", closed),"end":id("vertex", closed)})
                }
                _ => Value::Null,
            };
            let circle = geometry.pointer("/value/kind").and_then(Value::as_str) == Some("circle");
            let ends = if ends.is_null() {
                match stated_ends(edge)? {
                    Some((start, end)) if !(circle && start == end) => {
                        places = Some((start, end));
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
            let mut record = json!({"id":edge_id,"carrier":{"curve":curve_id}});
            let conic = matches!(
                geometry.pointer("/value/kind").and_then(Value::as_str),
                Some("circle" | "ellipse")
            );
            if conic && !ends.is_null() && ends["start"] != ends["end"] {
                let interval = places
                    .zip(geometry.get_mut("value"))
                    .and_then(|((start, end), curve)| arcs::interval(edge, curve, [start, end]));
                match interval {
                    Some(interval) => record["carrier"]["param_range"] = json!(interval),
                    None => {
                        open_arcs = usize::checked_add(open_arcs, 1)
                            .ok_or("the rollback edge count overflows")?;
                    }
                }
            }
            if circle && (ends.is_null() || ends["start"] == ends["end"]) {
                let vertex = places.map(|(at, _)| at);
                let turned = geometry
                    .get_mut("value")
                    .and_then(|curve| arcs::turn_to_start(edge, curve, vertex));
                if turned.is_some() && !ends.is_null() {
                    record["carrier"]["param_range"] = json!([0.0, std::f64::consts::TAU]);
                }
            }
            if !ends.is_null() {
                record["ends"] = ends;
            }
            add(
                &mut topology.curves,
                json!({"id":curve_id,"geometry":geometry}),
            )?;
            name(
                EntityRef::Edge(EdgeId::mint(edge_id.as_str()).map_err(|e| e.to_string())?),
                edge_native,
            )?;
            add(&mut topology.edges, record)?;
            edges.insert(edge_id.clone());
            members.push(json!({"kind":"wire_edge","id":edge_id}));
        }
        if open_arcs > 0 {
            report.push_coded(
                native,
                OnshapeLossCode::EvaluationArcRangeUnstated,
                format!("{open_arcs} circle or ellipse edges of the rollback body state two end vertices and no start, middle and end points on their carrier; which of the two arcs between the vertices is the edge is not stated"),
            );
        }
        let used: BTreeSet<_> = topology.edges[first_edge..]
            .iter()
            .filter_map(|edge| edge.ends.as_ref())
            .flat_map(|ends| [ends.start.as_str(), ends.end.as_str()])
            .map(str::to_owned)
            .collect();
        let loose: Vec<(&str, [f64; 3])> = vertices
            .iter()
            .filter(|(native, _)| !used.contains(&id("vertex", native)))
            .filter_map(|(native, place)| Some((*native, (*place)?)))
            .collect();
        let faces = optional_rows(body, "faces")?;
        let (lone, left) = boundaries::lone_vertices(faces, &loose);
        if let Some(face) = left {
            report.push_coded(
                face,
                OnshapeLossCode::EvaluationBoundaryVertexAssumed,
                "a loop of the rollback face has no coedges, and its surface states no equation; the one vertex of the body that no edge ends on is read as the loop",
            );
        }
        let bounding: BTreeSet<&str> = lone.values().copied().collect();
        for vertex in optional_rows(body, "vertices")? {
            let native = text(vertex, "id")?;
            let vertex_id = id("vertex", native);
            if !used.contains(&vertex_id) && !bounding.contains(native) {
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
                MM_PER_METRE,
            )?;
            add(
                &mut topology.points,
                json!({"id":id("point", native),"position":xyz(position)}),
            )?;
            add(
                &mut topology.vertices,
                json!({"id":vertex_id,"point":id("point", native)}),
            )?;
            name(
                EntityRef::Vertex(VertexId::mint(vertex_id.as_str()).map_err(|e| e.to_string())?),
                native,
            )?;
        }
        add(
            &mut topology.shells,
            json!({"id":shell,"region":region,"members":members,"unstated":"members"}),
        )?;
        for face in faces {
            let face_native = text(face, "id")?;
            let face_id = id("face", face_native);
            name(
                EntityRef::Face(FaceId::mint(face_id.as_str()).map_err(|e| e.to_string())?),
                face_native,
            )?;
            let surface_id = id("surface", text(face, "id")?);
            let surface = face.get("surface").unwrap_or(&Value::Null);
            add(
                &mut topology.surfaces,
                json!({"id":surface_id,"geometry":retained_carrier(surface, face_native, true, report, assumed)}),
            )?;
            let loops = boundaries::face_loops(
                face,
                &mut topology,
                &edges,
                lone.get(face_native).copied(),
                report,
                assumed,
            )?;
            add(
                &mut topology.faces,
                json!({"id":face_id,"shell":shell,"surface":surface_id,
                "sense":sense(face, assumed),
                "loops":loops}),
            )?;
        }
    }
    boundaries::radial_rings(&mut topology);
    topology.finalize();
    Ok((
        HeldState {
            names,
            ..HeldState::new(topology)
        },
        owners,
    ))
}

type Ends = ([f64; 3], [f64; 3]);

fn stated_ends(edge: &Value) -> Result<Option<Ends>, String> {
    let Some(geometry) = edge.get("geometry") else {
        return Ok(None);
    };
    match (geometry.get("startPoint"), geometry.get("endPoint")) {
        (Some(start), Some(end)) => Ok(Some((
            vector(start, MM_PER_METRE)?,
            vector(end, MM_PER_METRE)?,
        ))),
        _ => Ok(None),
    }
}

fn add<T: serde::de::DeserializeOwned>(arena: &mut Vec<T>, value: Value) -> Result<(), String> {
    arena.push(json::from_value(value).map_err(|e| e.to_string())?);
    Ok(())
}

fn validated_carrier<T: serde::de::DeserializeOwned + serde::Serialize>(
    value: &Value,
    missing: &str,
) -> Result<Value, String> {
    let validated: T =
        json::from_value(json!({"kind":"solved","value":value})).map_err(|e| e.to_string())?;
    json::to_value(validated)
        .map_err(|e| e.to_string())?
        .get("value")
        .cloned()
        .ok_or_else(|| missing.to_owned())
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
            MM_PER_METRE,
        )
    };
    let direction = |key| {
        let [x, y, z] = vector(
            row.get(key).ok_or_else(|| {
                format!(
                    "rollback carrier direction {key} is missing; the exporter must store {key}"
                )
            })?,
            1.0,
        )?;
        UnitVector3::normalized(Vector3::new(x, y, z))
            .ok_or_else(|| "geometry has no finite direction".to_owned())
    };
    let along = |direction: UnitVector3| xyz((*direction.as_raw()).into());
    let reference = |axis: UnitVector3| along(ReferenceRule::ONSHAPE_EVALUATION.direction(axis));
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
            json!({"kind":"plane","origin":xyz(point("origin")?),"normal":along(normal),"u_axis":reference(normal)})
        }
        (true, "CYLINDER") => {
            let (origin, axis) = super::cylinder_axis_frame(row)?;
            let axis = UnitVector3::normalized(Vector3::from(axis))
                .ok_or_else(|| "geometry has no finite direction".to_owned())?;
            let cylinder = json!({"kind":"cylinder","origin":xyz(origin),"axis":along(axis),"ref_direction":reference(axis),"radius":crate::reader::number(row,"radius")?*MM_PER_METRE});
            validated_carrier::<cadmpeg_ir::geometry::SurfaceGeometry>(
                &cylinder,
                "validated cylinder has no solved carrier",
            )?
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
                &json!({"kind":"cone","origin":xyz(point("origin")?),"axis":along(axis),
                "ref_direction":reference(axis),
                "radius":crate::reader::number(row,"radius")?*1000.0,"ratio":1.0,
                "half_angle":half_angle}),
            )?
        }
        (true, "TORUS") => {
            let axis = direction("axis")?;
            validated_surface(
                &json!({"kind":"torus","center":xyz(point("origin")?),"axis":along(axis),
                "ref_direction":reference(axis),
                "major_radius":crate::reader::number(row,"majorRadius")?*1000.0,
                "minor_radius":crate::reader::number(row,"minorRadius")?*1000.0}),
            )?
        }
        (false, "LINE") => {
            json!({"kind":"line","origin":xyz(point("origin")?),"direction":along(direction("direction")?)})
        }
        (false, "CIRCLE") => {
            let axis = if row.get("normal").is_some() {
                direction("normal")?
            } else {
                direction("direction")?
            };
            let circle = json!({"kind":"circle","center":xyz(point("origin")?),"axis":along(axis),"ref_direction":reference(axis),"radius":crate::reader::number(row,"radius")?*MM_PER_METRE});
            validated_carrier::<cadmpeg_ir::geometry::CurveGeometry>(
                &circle,
                "validated circle has no solved carrier",
            )?
        }
        (false, "ELLIPSE") => {
            let ellipse = json!({"kind":"ellipse","center":xyz(point("origin")?),
                "axis":along(direction("normal")?),
                "major_direction":along(direction("majorAxis")?),
                "major_radius":crate::reader::number(row,"majorRadius")?*MM_PER_METRE,
                "minor_radius":crate::reader::number(row,"minorRadius")?*MM_PER_METRE});
            validated_carrier::<cadmpeg_ir::geometry::CurveGeometry>(
                &ellipse,
                "validated ellipse has no solved carrier",
            )?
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
            assumed,
            BTreeSet::from([
                OnshapeLossCode::EvaluationReferenceDirectionAssumed,
                OnshapeLossCode::EvaluationConeAxisAssumed
            ])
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

    #[test]
    fn bad_circle_or_cylinder_radius_degrades_only_its_carrier() {
        let response = json!({
            "bodies": [{
                "id": "b",
                "type": "SOLID",
                "vertices": [{"id": "v0", "point": [0.0, 0.0, 0.0]}],
                "edges": [
                    {
                        "id": "bad_circle",
                        "vertices": ["v0"],
                        "curve": {"type": "CIRCLE", "origin": [0.0, 0.0, 0.0], "normal": [0.0, 0.0, 1.0], "radius": 0.0}
                    }
                ],
                "faces": [
                    {
                        "id": "plane_ok",
                        "orientation": true,
                        "surface": {"type": "PLANE", "origin": [0.0, 0.0, 0.0], "normal": [0.0, 0.0, 1.0]},
                        "loops": []
                    },
                    {
                        "id": "bad_cyl",
                        "orientation": true,
                        "surface": {"type": "CYLINDER", "origin": [0.0, 0.0, 0.0], "axis": [0.0, 0.0, 1.0], "radius": -0.001},
                        "loops": []
                    }
                ]
            }]
        });
        let scope = ProductDefinitionId::mint("onshape:model:product#studio").unwrap();
        let mut report = crate::reader::Report::default();
        let mut assumed = BTreeSet::new();
        let (state, _) = records(&response, &scope, &mut report, &mut assumed).unwrap();
        assert_eq!(state.records.faces.len(), 2);
        assert_eq!(state.records.edges.len(), 1);
    }
}
