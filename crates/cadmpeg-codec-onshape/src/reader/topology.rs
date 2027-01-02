// SPDX-License-Identifier: Apache-2.0
#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use crate::reader::MM_PER_METRE;
use std::collections::{BTreeMap, BTreeSet};
use std::rc::Rc;

use cadmpeg_core::json;
use serde_json::Value;

mod capped;
mod evaluations;
mod next;
mod start;
mod swept;
pub(in crate::reader) use start::StartGap;

const PROFILE_NORMAL_PARALLEL_TOLERANCE: f64 = 1e-9;
const PROFILE_PLANE_OFFSET_TOLERANCE_MM: f64 = 1e-6;
/// A face that is tilted less than this against a plane can lie in it.
const NEAR_PLANE_TILT: f64 = 1e-6;
/// The most boundary edges one face point test reads.
const ROWS_PER_FACE: usize = 10_000;

use super::refusal::{Cause, Reading, Refusal};
use super::selection::{Axis, Picked};
use super::{archive::Bundle, coordinate, features::queries, optional_rows, rows, text, Mapping};

pub(crate) fn vector(row: &Value, factor: f64) -> Mapping<[f64; 3]> {
    if let Some(values) = row.as_array() {
        let [x, y, z] = values.as_slice() else {
            return Err("a geometric vector needs three coordinates".into());
        };
        let scalar = |v: &Value| {
            v.as_f64()
                .filter(|v| v.is_finite())
                .ok_or_else(|| "a geometric coordinate is invalid".to_owned())
        };
        let result = [
            scalar(x)? * factor,
            scalar(y)? * factor,
            scalar(z)? * factor,
        ];
        return if result.iter().all(|v| v.is_finite()) {
            Ok(result)
        } else {
            Err("geometry exceeds the finite range".into())
        };
    }
    if !row.is_object() {
        return Err("a geometric vector is missing".into());
    }
    let result = [
        coordinate(row, "x")? * factor,
        coordinate(row, "y")? * factor,
        coordinate(row, "z")? * factor,
    ];
    if result.iter().all(|n| n.is_finite()) {
        Ok(result)
    } else {
        Err("geometry exceeds the finite range".into())
    }
}

fn dot(u: [f64; 3], v: [f64; 3]) -> f64 {
    u[0] * v[0] + u[1] * v[1] + u[2] * v[2]
}

fn conic_forward(
    kind: &str,
    geometry: &Value,
    [start, mid, end, center]: [[f64; 3]; 4],
    require_start_vector: bool,
    start_derivative: impl FnOnce() -> Mapping<[f64; 3]>,
    open_angles: impl FnOnce() -> Mapping<(f64, f64, f64)>,
) -> Mapping<bool> {
    let scale = super::intersection::extent([start, mid, end, center].into_iter().flatten());
    let gap = sub(end, start);
    let closed = dot(gap, gap).sqrt() <= EDGE_CLOSED_RELATIVE * scale;
    if closed {
        let Some(stated) = geometry.get("startVector") else {
            return if require_start_vector {
                Err(format!(
                    "a closed {kind} edge does not state its traversal direction"
                ))
            } else {
                Ok(true)
            };
        };
        let stated = unit(vector(stated, 1.0)?)?;
        let derivative = start_derivative()?;
        let alignment = dot(stated, derivative);
        if alignment.abs() < 1.0 - ELLIPSE_TANGENT_ALIGNMENT_TOLERANCE {
            return Err(format!(
                "closed {kind} startVector is not tangent to its carrier"
            ));
        }
        Ok(alignment > 0.0)
    } else {
        let (from, mid_angle, to) = open_angles()?;
        let turn = |target: f64| f64::rem_euclid(target - from, std::f64::consts::TAU);
        Ok(turn(mid_angle) < turn(to))
    }
}

pub(crate) fn point([x, y, z]: [f64; 3]) -> Value {
    json!({"x": x, "y": y, "z": z})
}
pub(crate) fn sub(
    [first_x, first_y, first_z]: [f64; 3],
    [second_x, second_y, second_z]: [f64; 3],
) -> [f64; 3] {
    [first_x - second_x, first_y - second_y, first_z - second_z]
}
pub(crate) fn cross(
    [first_x, first_y, first_z]: [f64; 3],
    [second_x, second_y, second_z]: [f64; 3],
) -> [f64; 3] {
    [
        first_y * second_z - first_z * second_y,
        first_z * second_x - first_x * second_z,
        first_x * second_y - first_y * second_x,
    ]
}
pub(crate) fn unit(v: [f64; 3]) -> Mapping<[f64; 3]> {
    let length = v.iter().map(|v| v * v).sum::<f64>().sqrt();
    if length > 0.0 && length.is_finite() {
        Ok(v.map(|n| n / length))
    } else {
        Err("geometry has no finite direction".into())
    }
}

#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord)]
pub(crate) enum OperandKind {
    Body,
    Face,
    Edge,
}

/// The stored geometry of an edge or vertex of a state, in millimetres.
#[derive(Debug, Clone, Copy, PartialEq)]
pub(in crate::reader) enum Carrier {
    Point([f64; 3]),
    Line {
        through: [f64; 3],
        direction: [f64; 3],
    },
    Circle {
        center: [f64; 3],
        normal: [f64; 3],
        radius: f64,
    },
}

#[derive(Debug, Clone, PartialEq)]
pub(in crate::reader) struct EdgeSample {
    pub(in crate::reader) edge: String,
    pub(in crate::reader) interior: [f64; 3],
    pub(in crate::reader) start: [f64; 3],
    pub(in crate::reader) end: [f64; 3],
    pub(in crate::reader) tangent: [f64; 3],
    pub(in crate::reader) vertices: Option<[String; 2]>,
}

#[derive(Debug, Clone, Copy, PartialEq)]
pub(in crate::reader) struct Cylinder {
    pub(in crate::reader) origin: [f64; 3],
    pub(in crate::reader) axis: [f64; 3],
    pub(in crate::reader) radius: f64,
    pub(in crate::reader) low: f64,
    pub(in crate::reader) high: f64,
}

#[derive(Debug, Clone)]
pub(in crate::reader) struct FaceSample {
    pub(in crate::reader) face: String,
    pub(in crate::reader) planar: bool,
    pub(in crate::reader) origin: [f64; 3],
    pub(in crate::reader) direction: [f64; 3],
}

/// A circular edge of a stored state, in millimetres.
#[derive(Debug, Clone)]
pub(in crate::reader) struct EdgeCircle {
    pub(in crate::reader) edge: String,
    pub(in crate::reader) center: [f64; 3],
    pub(in crate::reader) normal: [f64; 3],
    pub(in crate::reader) start: [f64; 3],
}

/// The stored state before one feature.
#[derive(Debug, Clone)]
pub(in crate::reader) struct InputState {
    pub(in crate::reader) bodies: Vec<String>,
    /// Every face id, also of a face that has no sample.
    pub(in crate::reader) face_ids: BTreeSet<String>,
    pub(in crate::reader) samples: Vec<EdgeSample>,
    pub(in crate::reader) faces: Vec<FaceSample>,
}

pub(crate) struct State {
    pub(in crate::reader) input: InputState,
    faces: BTreeMap<String, Value>,
    live_faces: BTreeSet<String>,
    /// The body of each face of a live solid body.
    solid_faces: BTreeMap<String, String>,
    edges: BTreeMap<String, Value>,
    absent_edges: BTreeMap<String, String>,
    absent_faces: BTreeMap<String, String>,
    /// The reason that each query text without a deterministic id names no stored entity.
    refused_queries: BTreeMap<String, String>,
    complete_vertices: bool,
    vertices: BTreeMap<String, Option<[f64; 3]>>,
    owners: BTreeMap<String, String>,
}
/// The rollback states that list each edge and each face, and the sketch entities.
#[derive(Debug)]
struct EntityIndex {
    edges: BTreeMap<String, Vec<usize>>,
    faces: BTreeMap<String, Vec<usize>>,
    sketch_entities: BTreeSet<String>,
}

pub(crate) struct Inputs<'a> {
    bundle: &'a Bundle<'a>,
    prefix: &'a str,
    mid: &'a str,
    sketch_planes: Mapping<BTreeMap<&'a str, Option<&'a Value>>>,
    snapshot: Option<Value>,
    creators: std::cell::OnceCell<Creators<'a>>,
    entity_index: std::cell::OnceCell<EntityIndex>,
    final_topology: Option<Value>,
    indices: BTreeSet<usize>,
    features: &'a [Value],
    body_features: Vec<usize>,
    provenance: std::cell::RefCell<Provenance<'a>>,
    pub(super) regions: std::cell::RefCell<super::regions::Recovery>,
    pub(super) profiles: std::cell::RefCell<
        BTreeMap<(String, String), super::refusal::Reading<super::selection::Profile>>,
    >,
    pub(super) sampling_report: std::cell::RefCell<super::Report>,
    assumed_states: std::cell::RefCell<BTreeSet<usize>>,
    pub(super) sketches: std::cell::RefCell<Vec<super::sketch::SolvedSketch>>,
    /// Whether the design already states the sketches, so that they gain no more curves.
    pub(super) sketches_stated: std::cell::Cell<bool>,
    blend_states: std::cell::RefCell<BTreeMap<usize, Rc<InputState>>>,
    /// The sketches whose in-plane frame is an assumption, by their ids.
    pub(super) assumed_sketch_frames: std::cell::RefCell<BTreeSet<String>>,
    /// The references of the construction planes, by the positions of the features.
    pub(super) plane_references: std::cell::RefCell<BTreeMap<usize, super::planes::References>>,
    /// The reason of each refused query text, by the position of its feature.
    refused_queries: std::cell::RefCell<BTreeMap<usize, BTreeMap<String, String>>>,
    /// For each sketch on a region of another sketch, the rollback index of that sketch.
    region_hosts: std::cell::RefCell<BTreeMap<usize, usize>>,
}

fn rollback_indices(bundle: &Bundle<'_>, prefix: &str) -> Mapping<BTreeSet<usize>> {
    let index = bundle
        .json(&format!("{prefix}/bodydetails/index.json"))
        .map_err(|_| "bodydetails/index.json is missing or unreadable; fetch a new bundle")?;
    let entries = index
        .as_array()
        .or_else(|| index.get("indices").and_then(Value::as_array))
        .filter(|rows| rows.len() <= crate::archive::ROWS)
        .ok_or("the bodydetails index is missing or exceeds the rollback limit")?;
    let mut indices = BTreeSet::new();
    for entry in entries {
        let ordinal = if let Some(ordinal) = entry.as_u64() {
            usize::try_from(ordinal)
                .map_err(|_| "a rollback index exceeds this platform's range")?
        } else {
            entry
                .as_str()
                .and_then(|path| path.strip_suffix(".json"))
                .and_then(|i| i.parse::<usize>().ok())
                .ok_or("a rollback index has no integer or file name")?
        };
        if !indices.insert(ordinal) {
            return Err("the bodydetails index repeats a rollback index".into());
        }
    }
    Ok(indices)
}

fn sketch_planes<'a>(
    bundle: &'a Bundle<'_>,
    prefix: &str,
) -> Mapping<BTreeMap<&'a str, Option<&'a Value>>> {
    let path = format!("{prefix}/sketches.json");
    if !bundle.contains(&path) {
        return Ok(BTreeMap::new());
    }
    let response = bundle
        .json(&path)
        .map_err(|_| "the sketch attachment response is unreadable")?;
    let mut index = BTreeMap::new();
    for row in rows(response, "sketches")? {
        let Some(native) = row.get("featureId").and_then(Value::as_str) else {
            continue;
        };
        cadmpeg_core::decode::insert_unique(&mut index, native, row);
    }
    Ok(index)
}

impl<'a> Inputs<'a> {
    pub(crate) fn new(
        bundle: &'a Bundle<'a>,
        prefix: &'a str,
        mid: &'a str,
        features: &'a [Value],
        report: &mut super::Report,
    ) -> Self {
        let path = format!("{prefix}/featurescript.json");
        let snapshot = if bundle.contains(&path) {
            match bundle
                .json(&path)
                .map_err(|e| e.to_string())
                .and_then(super::snapshot::read)
            {
                Ok(snapshot) => Some(snapshot),
                Err(reason) => {
                    report.push_coded(
                        &path,
                        crate::loss::OnshapeLossCode::SnapshotUnreadable,
                        format!("{reason}; used the legacy responses"),
                    );
                    None
                }
            }
        } else {
            None
        };
        let final_topology =
            snapshot
                .as_ref()
                .and_then(|snapshot| match super::snapshot::topology(snapshot) {
                    Ok(topology) => Some(topology),
                    Err(reason) => {
                        report.push_coded(
                            &path,
                            crate::loss::OnshapeLossCode::SnapshotUnreadable,
                            format!("{reason}; used the legacy rollback responses for topology"),
                        );
                        None
                    }
                });
        let indices = rollback_indices(bundle, prefix).unwrap_or_else(|reason| {
            report.push_coded(
                "bodydetails index",
                crate::loss::OnshapeLossCode::RecordMalformed,
                format!(
                    "{reason}; features that need rollback topology keep the final STEP geometry"
                ),
            );
            BTreeSet::new()
        });
        Self {
            bundle,
            prefix,
            mid,
            indices,
            snapshot,
            creators: std::cell::OnceCell::new(),
            entity_index: std::cell::OnceCell::new(),
            final_topology,
            sketch_planes: sketch_planes(bundle, prefix),
            features,
            body_features: features
                .iter()
                .enumerate()
                .filter(|(_, feature)| {
                    !matches!(
                        feature.get("featureType").and_then(Value::as_str),
                        Some("newSketch" | "assignVariable")
                    ) && !super::variables::is_reference(feature)
                        && feature.get("suppressed").and_then(Value::as_bool) != Some(true)
                        && feature.get("parentSuppressed").and_then(Value::as_bool) != Some(true)
                })
                .map(|(ordinal, _)| ordinal)
                .collect(),
            provenance: std::cell::RefCell::default(),
            regions: std::cell::RefCell::default(),
            profiles: std::cell::RefCell::default(),
            sampling_report: std::cell::RefCell::default(),
            assumed_states: std::cell::RefCell::default(),
            sketches: std::cell::RefCell::default(),
            sketches_stated: std::cell::Cell::default(),
            blend_states: std::cell::RefCell::default(),
            assumed_sketch_frames: std::cell::RefCell::default(),
            plane_references: std::cell::RefCell::default(),
            refused_queries: std::cell::RefCell::default(),
            region_hosts: std::cell::RefCell::default(),
        }
    }

    pub(super) fn variable_value(
        &self,
        name: &str,
        dimension: super::expression::Dimension,
    ) -> Option<f64> {
        let value = self.snapshot.as_ref()?.get("variables")?.get(name)?;
        let value = value
            .as_f64()
            .or_else(|| value.get("value").and_then(Value::as_f64))?;
        let factor = if dimension == super::expression::Dimension::Length {
            MM_PER_METRE
        } else {
            1.0
        };
        let value = value * factor;
        value.is_finite().then_some(value)
    }

    pub(crate) fn sketch_plane(&self, native: &str) -> Mapping<Option<Value>> {
        let snapshot = self
            .snapshot
            .as_ref()
            .and_then(|s| s.get("sketchPlanes"))
            .and_then(|s| s.get(native))
            .filter(|v| !v.is_null())
            .map(snapshot_plane);
        let (unread, filled) = match snapshot {
            Some(Ok((plane, None))) => return Ok(Some(plane)),
            Some(Ok((plane, Some(reason)))) => (reason, Some(plane)),
            Some(Err(reason)) => (reason, None),
            None => return self.legacy_sketch_plane(native),
        };
        let charge = |detail: String| {
            self.sampling_report.borrow_mut().push_coded(
                native,
                crate::loss::OnshapeLossCode::SnapshotUnreadable,
                detail,
            );
        };
        match (self.legacy_sketch_plane(native), filled) {
            (Ok(Some(plane)), _) => {
                charge(format!("{unread}; used the legacy sketch attachment"));
                Ok(Some(plane))
            }
            (_, Some(plane)) => {
                charge(format!("{unread}; read each omitted coordinate as 0"));
                Ok(Some(plane))
            }
            _ => {
                charge(format!("{unread}; used the support face frame"));
                Ok(None)
            }
        }
    }

    pub(in crate::reader) fn feature_record(&self, native: &str) -> Option<(usize, &Value)> {
        self.features
            .iter()
            .enumerate()
            .find(|(_, feature)| feature.get("featureId").and_then(Value::as_str) == Some(native))
    }

    pub(crate) fn plane_sketch_attachment(&self, plane: &str) -> Mapping<Option<Value>> {
        for feature in self.features {
            if super::sketch::plane_feature(feature).as_deref() != Some(plane) {
                continue;
            }
            if let Some(stored) = feature.get("plane") {
                return Ok(Some(stored.clone()));
            }
            let Some(sketch) = feature.get("featureId").and_then(Value::as_str) else {
                continue;
            };
            if let Some(stored) = self.sketch_plane(sketch)? {
                return Ok(Some(stored));
            }
        }
        Ok(None)
    }

    fn legacy_sketch_plane(&self, native: &str) -> Mapping<Option<Value>> {
        let index = self.sketch_planes.as_ref().map_err(Clone::clone)?;
        match index.get(native) {
            None => Ok(None),
            Some(None) => Err("the sketch attachment identity repeats".into()),
            Some(Some(row)) => super::planes::sketch_plane(row).map(Some),
        }
    }

    pub(crate) fn sketch_entities(&self, sketch: &str) -> Mapping<&[Value]> {
        let sketch = self
            .features
            .iter()
            .find(|feature| feature.get("featureId").and_then(Value::as_str) == Some(sketch))
            .ok_or("the region's source sketch is missing")?;
        rows(sketch, "entities")
    }

    pub(crate) fn sketch_entity(&self, sketch: &str, entity: &str) -> Mapping<&Value> {
        self.sketch_entities(sketch)?
            .iter()
            .find(|source| source.get("entityId").and_then(Value::as_str) == Some(entity))
            .ok_or_else(|| "the region's source sketch entity is missing".into())
    }

    /// Whether the studio is stored in another configuration than its default one.
    pub(in crate::reader) fn is_not_default(&self) -> bool {
        self.bundle
            .json(&format!("{}/configuration.json", self.prefix))
            .is_ok_and(super::configured_suppression::is_not_default)
    }

    /// Whether `sketches.json` reports the entity `entity` of the sketch `sketch`.
    pub(in crate::reader) fn reports_sketch_entity(
        &self,
        sketch: &str,
        entity: &str,
    ) -> Mapping<bool> {
        let path = format!("{}/sketches.json", self.prefix);
        if !self.bundle.contains(&path) {
            return Ok(false);
        }
        let response = self.bundle.json(&path).map_err(|error| error.to_string())?;
        for solved in rows(response, "sketches")? {
            if solved.get("featureId").and_then(Value::as_str) == Some(sketch)
                && rows(solved, "entities")?
                    .iter()
                    .any(|row| row.get("sketchEntityId").and_then(Value::as_str) == Some(entity))
            {
                return Ok(true);
            }
        }
        Ok(false)
    }

    pub(crate) fn load(&self, ordinal: usize, feature: &Value) -> Mapping<State> {
        if !self.indices.contains(&ordinal) {
            if let Some(response) = &self.final_topology {
                if self.body_features.iter().any(|&later| later >= ordinal)
                    && self.assumed_states.borrow_mut().insert(ordinal)
                {
                    self.sampling_report.borrow_mut().push_coded(
                        feature
                            .get("featureId")
                            .and_then(Value::as_str)
                            .unwrap_or("feature"),
                        crate::loss::OnshapeLossCode::SnapshotInputStateAssumed,
                        format!(
                            "no rollback response for index {ordinal}; the state before this feature was read as the final snapshot topology"
                        ),
                    );
                }
                let mut state = load_response(
                    response,
                    ordinal,
                    feature,
                    &mut self.sampling_report.borrow_mut(),
                )?;
                // The snapshot does not state the body of a vertex or an edge.
                state.owners.clear();
                self.state_refused_queries(ordinal, &mut state);
                return Ok(state);
            }
            return Err(format!(
                "bodydetails for rollback index {ordinal} is missing"
            ));
        }
        let mut report = self
            .sampling_report
            .try_borrow_mut()
            .map_err(|_| "edge sampling report is already in use")?;
        let mut state = load(
            self.bundle,
            self.prefix,
            ordinal,
            self.mid,
            feature,
            &mut report,
        )?;
        let mut missing = BTreeSet::new();
        for parameter in optional_rows(feature, "parameters").unwrap_or_default() {
            for query in optional_rows(parameter, "queries").unwrap_or_default() {
                for native in optional_rows(query, "deterministicIds").unwrap_or_default() {
                    let Some(native) = native.as_str() else {
                        continue;
                    };
                    if state.edges.contains_key(native)
                        || state.faces.contains_key(native)
                        || state.vertices.contains_key(native)
                        || state.input.bodies.iter().any(|body| body == native)
                    {
                        continue;
                    }
                    missing.insert(native);
                }
            }
        }
        if !missing.is_empty() {
            let index = self.entity_index.get_or_init(|| {
                let mut edges = BTreeMap::<String, Vec<usize>>::new();
                let mut faces = BTreeMap::<String, Vec<usize>>::new();
                for &at in &self.indices {
                    let Ok(response) = self
                        .bundle
                        .json(&format!("{}/bodydetails/{at}.json", self.prefix))
                    else {
                        continue;
                    };
                    if crate::archive::microversion(response, "microversionId", self.mid).is_err() {
                        continue;
                    }
                    for body in optional_rows(response, "bodies").unwrap_or_default() {
                        for (kind, states) in [("edges", &mut edges), ("faces", &mut faces)] {
                            let rows = body.get(kind).and_then(Value::as_array);
                            for row in rows.into_iter().flatten() {
                                let Some(id) = row.get("id").and_then(Value::as_str) else {
                                    continue;
                                };
                                let states = states.entry(id.to_owned()).or_default();
                                if states.last() != Some(&at) {
                                    states.push(at);
                                }
                            }
                        }
                    }
                }
                let sketch_entities = self
                    .features
                    .iter()
                    .filter(|feature| {
                        feature.get("featureType").and_then(Value::as_str) == Some("newSketch")
                    })
                    .flat_map(|feature| {
                        feature
                            .get("entities")
                            .and_then(Value::as_array)
                            .into_iter()
                            .flatten()
                    })
                    .filter_map(|entity| entity.get("entityId").and_then(Value::as_str))
                    .map(str::to_owned)
                    .collect();
                EntityIndex {
                    edges,
                    faces,
                    sketch_entities,
                }
            });
            for native in missing {
                let listed = |states: &BTreeMap<String, Vec<usize>>, sketch| {
                    let found = states.get(native).map_or(&[][..], Vec::as_slice);
                    absent_edge_case(ordinal, found, sketch).to_owned()
                };
                let sketch = index.sketch_entities.contains(native);
                state
                    .absent_edges
                    .insert(native.to_owned(), listed(&index.edges, sketch));
                state
                    .absent_faces
                    .insert(native.to_owned(), listed(&index.faces, false));
            }
        }
        self.state_refused_queries(ordinal, &mut state);
        if matches!(
            feature.get("featureType").and_then(Value::as_str),
            Some("fillet" | "chamfer")
        ) {
            self.blend_states
                .borrow_mut()
                .insert(ordinal, Rc::new(state.input.clone()));
        }
        Ok(state)
    }

    fn state_refused_queries(&self, ordinal: usize, state: &mut State) {
        if let Some(reasons) = self.refused_queries.borrow().get(&ordinal) {
            state.refused_queries.clone_from(reasons);
        }
    }

    /// The state before `feature` from its own rollback response, without
    /// the notes of its samples. A state read from the final snapshot is not one.
    pub(in crate::reader) fn rollback_state(
        &self,
        ordinal: usize,
        feature: &Value,
    ) -> Option<State> {
        if !self.indices.contains(&ordinal) {
            return None;
        }
        load(
            self.bundle,
            self.prefix,
            ordinal,
            self.mid,
            feature,
            &mut super::Report::default(),
        )
        .ok()
    }

    pub(in crate::reader) fn input_state(
        &self,
        ordinal: usize,
        feature: &Value,
    ) -> Option<Rc<InputState>> {
        if let Some(state) = self.blend_states.borrow().get(&ordinal) {
            return Some(state.clone());
        }
        self.load(ordinal, feature)
            .ok()
            .map(|state| Rc::new(state.input))
    }

    /// Whether the input edge `id` lies on a line, circle or ellipse.
    pub(in crate::reader) fn input_edge_is_analytic(
        &self,
        ordinal: usize,
        feature: &Value,
        id: &str,
    ) -> bool {
        // The state was loaded before; its sampling losses are charged once.
        let charged = self.sampling_report.take();
        let state = self.load(ordinal, feature);
        self.sampling_report.replace(charged);
        state.is_ok_and(|state| {
            state
                .edges
                .get(id)
                .and_then(|edge| edge.pointer("/curve/type"))
                .and_then(Value::as_str)
                .is_some_and(|kind| matches!(kind, "LINE" | "CIRCLE" | "ELLIPSE"))
        })
    }

    /// The one entity of the loaded input `state` that `producer` created. The
    /// ids that `query` stores must name the same entity.
    pub(crate) fn unique_created(
        &self,
        state: &State,
        ordinal: usize,
        producer: &str,
        kind: OperandKind,
        query: &Value,
    ) -> Mapping<String> {
        let (at, source) = self
            .features
            .iter()
            .enumerate()
            .take(ordinal)
            .find(|(_, f)| f.get("featureId").and_then(Value::as_str) == Some(producer))
            .ok_or("the created-by feature is unknown or not earlier")?;
        if super::suppression(source)? {
            return Err("the created-by feature is suppressed".into());
        }
        let candidates: Vec<_> = match kind {
            OperandKind::Body => state.input.bodies.iter().collect(),
            OperandKind::Face => state.faces.keys().collect(),
            OperandKind::Edge => state.edges.keys().collect(),
        };
        let mut selected = Vec::new();
        for native in candidates {
            if self.created(ordinal, native, kind, at)? {
                selected.push(native.as_str());
            }
        }
        let stored = optional_rows(query, "deterministicIds")?
            .iter()
            .map(|id| id.as_str().ok_or("a selected id is not a string"))
            .collect::<Result<std::collections::BTreeSet<_>, _>>()?;
        match selected.as_slice() {
            [] => Err("the created-by query has no proven entity in the input state".into()),
            [only] if stored.is_empty() || stored.iter().eq([only]) => Ok((*only).to_owned()),
            [_] => {
                Err("the stored ids of the created-by query name another entity than the one its feature created".into())
            }
            _ => {
                Err("the created-by query selects more than one entity in the input state".into())
            }
        }
    }

    /// Whether the feature at `producer` created the entity `native` of the
    /// state before `ordinal`. A later change of the entity has no effect.
    fn created(
        &self,
        ordinal: usize,
        native: &str,
        kind: OperandKind,
        producer: usize,
    ) -> Mapping<bool> {
        if let Some(entries) = self.creators().and_then(|creators| creators.get(native)) {
            return Ok(entries.iter().any(|(at, _)| *at == producer));
        }
        let provenance = self.observed(ordinal)?;
        let history = provenance
            .history
            .get(&kind)
            .and_then(|by_id| by_id.get(native))
            .ok_or("an entity of the input state has no stored creation")?;
        let mut present = false;
        let mut appearances = Vec::new();
        for transition in history.iter().take_while(|change| change.at <= ordinal) {
            if let Some(interval) = transition.interval.as_ref().filter(|_| !present) {
                appearances.push(interval);
            }
            present = transition.interval.is_some();
        }
        if !appearances
            .iter()
            .any(|interval| interval.contains(&producer))
        {
            return Ok(false);
        }
        match appearances.as_slice() {
            [interval] if self.body_features_in(interval)? == [producer] => Ok(true),
            _ => Err("the creator of an entity of the input state is ambiguous".into()),
        }
    }

    /// The features that the snapshot names as creators of each entity.
    fn creators(&self) -> Option<&Creators<'a>> {
        let created = self
            .snapshot
            .as_ref()
            .and_then(super::snapshot::creations)?;
        Some(self.creators.get_or_init(|| {
            let mut index = Creators::new();
            for (i, feature) in self.features.iter().enumerate() {
                let Some(id) = feature.get("featureId").and_then(Value::as_str) else {
                    continue;
                };
                let Some(ids) = created.get(id).and_then(Value::as_array) else {
                    continue;
                };
                for entity in ids.iter().filter_map(Value::as_str) {
                    let entries = index.entry(entity.to_owned()).or_default();
                    if entries.last() != Some(&(i, id)) {
                        entries.push((i, id));
                    }
                }
            }
            index
        }))
    }

    /// The changes of each entity through the state before `ordinal`.
    fn observed(&self, ordinal: usize) -> Mapping<std::cell::RefMut<'_, Provenance<'a>>> {
        let mut provenance = self
            .provenance
            .try_borrow_mut()
            .map_err(|_| "feature dependency provenance is already in use")?;
        if let Some((index, reason)) = &provenance.failed {
            if ordinal >= *index {
                return Err(reason.clone());
            }
        }
        if provenance.through.is_none_or(|through| through < ordinal) {
            let lower = provenance
                .through
                .map_or(std::ops::Bound::Unbounded, std::ops::Bound::Excluded);
            for index in self
                .indices
                .range((lower, std::ops::Bound::Included(ordinal)))
            {
                let response: &'a Value = self
                    .bundle
                    .json(&format!("{}/bodydetails/{index}.json", self.prefix))
                    .map_err(|_| "feature dependency rollback is unreadable")?;
                let current = match operands(response) {
                    Ok(current) => current,
                    Err(reason) => {
                        provenance.failed = Some((*index, reason.clone()));
                        return Err(reason);
                    }
                };
                let interval = provenance.through.unwrap_or(0)..*index;
                let changing = !self.body_features_in(&interval)?.is_empty();
                provenance.observe(*index, current, changing)?;
            }
        }
        Ok(provenance)
    }

    /// The features of `interval` that can change bodies.
    fn body_features_in(&self, interval: &std::ops::Range<usize>) -> Mapping<&[usize]> {
        let position = |limit: usize| {
            self.body_features
                .partition_point(|feature| *feature < limit)
        };
        self.body_features
            .get(position(interval.start)..position(interval.end))
            .ok_or_else(|| "feature dependency rollback range is unresolved".into())
    }

    pub(crate) fn body_scope_key(
        &self,
        state: &State,
        ordinal: usize,
        feature: &Value,
        key: &str,
    ) -> Mapping<()> {
        let mut normalized = feature.clone();
        for parameter in normalized
            .get_mut("parameters")
            .and_then(Value::as_array_mut)
            .ok_or("feature parameters are missing")?
        {
            if parameter.get("parameterId").and_then(Value::as_str) != Some(key) {
                continue;
            }
            for query in parameter
                .get_mut("queries")
                .and_then(Value::as_array_mut)
                .ok_or("scope queries are missing")?
            {
                if let Some(producer) = super::sketch::created_by(query, "BODY") {
                    let body =
                        self.unique_created(state, ordinal, &producer, OperandKind::Body, query)?;
                    *query = json!({"deterministicIds": [body]});
                }
            }
        }
        state.body_scope_key(&normalized, key)
    }

    pub(crate) fn producer(
        &self,
        ordinal: usize,
        native: &str,
        kind: OperandKind,
    ) -> Mapping<String> {
        if let Some([(at, producer), rest @ ..]) = self
            .creators()
            .and_then(|creators| creators.get(native))
            .map(Vec::as_slice)
        {
            if *at < ordinal && rest.first().is_none_or(|(next, _)| *next >= ordinal) {
                return Ok((*producer).to_owned());
            }
        }
        let provenance = self.observed(ordinal)?;
        let history = provenance
            .history
            .get(&kind)
            .and_then(|by_id| by_id.get(native))
            .ok_or("feature dependency topology id has no rollback producer")?;
        let position = history.partition_point(|transition| transition.at <= ordinal);
        let interval = position
            .checked_sub(1)
            .and_then(|at| history.get(at))
            .and_then(|transition| transition.interval.clone())
            .ok_or("feature dependency topology producer is unresolved")?;
        let candidates = self.body_features_in(&interval)?;
        let [producer] = candidates else {
            return Err(if candidates.is_empty() {
                "feature dependency topology producer is unresolved"
            } else {
                "feature dependency topology producer is ambiguous"
            }
            .into());
        };
        Ok(text(
            self.features
                .get(*producer)
                .ok_or("feature dependency producer is missing")?,
            "featureId",
        )?
        .to_owned())
    }

    pub(crate) fn created_before(&self, creator: &str, later: &str) -> bool {
        let position = |native: &str| {
            let mut at = self.features.iter().enumerate().filter(|(_, feature)| {
                feature.get("featureId").and_then(Value::as_str) == Some(native)
            });
            match (at.next(), at.next()) {
                (Some((index, _)), None) => Some(index),
                _ => None,
            }
        };
        match (position(creator), position(later)) {
            (Some(creator), Some(later)) => {
                creator < later && self.body_features.binary_search(&creator).is_ok()
            }
            _ => false,
        }
    }

    pub(crate) fn unique_feature(&self, native: &str, ordinal: usize) -> Mapping<()> {
        if self
            .features
            .iter()
            .take(ordinal)
            .filter(|feature| feature.get("featureId").and_then(Value::as_str) == Some(native))
            .count()
            != 1
        {
            return Err("the feature dependency producer id is missing or ambiguous".into());
        }
        Ok(())
    }

    pub(crate) fn solid_parts(&self, ordinal: usize) -> Mapping<BTreeMap<String, Option<String>>> {
        let parts = self.parts(ordinal)?;
        let response = self
            .bundle
            .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
            .map_err(|_| "the whole-studio rollback snapshot is unreadable")?;
        for body in rows(response, "bodies")? {
            if !is_free_solid(body)? {
                return Err("the whole-studio selection contains an unresolved or non-solid body; select a studio of separate solids".into());
            }
            text(body, "id")?;
        }
        Ok(parts)
    }

    pub(super) fn symmetric_caps(
        &self,
        ordinal: usize,
        sketch: Option<super::sketch::SketchFrame>,
        depth: f64,
    ) -> Mapping<bool> {
        let Some(sketch) = sketch else {
            return Ok(false);
        };
        let normal = unit(sketch.normal)?;
        let body_index = ordinal
            .checked_add(1)
            .ok_or("body detail ordinal overflow")?;
        let path = format!("{}/bodydetails/{body_index}.json", self.prefix);
        let Ok(response) = self.bundle.json(&path) else {
            return Ok(false);
        };
        let mut offsets = Vec::new();
        for body in rows(response, "bodies")? {
            for face in optional_rows(body, "faces")? {
                if face["surface"]["type"].as_str() != Some("PLANE") {
                    continue;
                }
                let Some(frame) = face_sample("", face) else {
                    continue;
                };
                if cross(unit(frame.direction)?, normal)
                    .iter()
                    .all(|v| v.abs() <= PROFILE_NORMAL_PARALLEL_TOLERANCE)
                {
                    offsets.push(
                        sub(frame.origin, sketch.origin)
                            .into_iter()
                            .zip(normal)
                            .map(|(a, b)| a * b)
                            .sum::<f64>(),
                    );
                }
            }
        }
        offsets.sort_by(f64::total_cmp);
        offsets.dedup_by(|a, b| (*a - *b).abs() <= PROFILE_PLANE_OFFSET_TOLERANCE_MM);
        let [below, above] = offsets.as_slice() else {
            return Ok(false);
        };
        if [below + depth / 2.0, above - depth / 2.0]
            .iter()
            .any(|gap| gap.abs() > PROFILE_PLANE_OFFSET_TOLERANCE_MM)
        {
            return Err("SYMMETRIC endBound stored caps contradict depth as the total distance between caps centred on the sketch plane".into());
        }
        Ok(true)
    }

    /// The free solid bodies of the state before the feature at `ordinal`.
    pub(in crate::reader) fn solids(&self, ordinal: usize) -> Mapping<Vec<&Value>> {
        let parts = self.parts(ordinal)?;
        let response = self
            .bundle
            .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
            .map_err(|_| format!("bodydetails for rollback index {ordinal} is unreadable"))?;
        let mut solids = Vec::new();
        for body in rows(response, "bodies")? {
            if parts.contains_key(text(body, "id")?) {
                solids.push(body);
            }
        }
        Ok(solids)
    }

    /// The solid bodies that the feature at `ordinal` adds to the bodies before it.
    pub(in crate::reader) fn new_solids(&self, ordinal: usize) -> Mapping<Vec<&Value>> {
        let before = self.parts(ordinal)?;
        let mut kept = 0;
        let mut added = Vec::new();
        let after = ordinal
            .checked_add(1)
            .ok_or("the feature ordinal overflows")?;
        for body in self.solids(after)? {
            if before.contains_key(text(body, "id")?) {
                kept = usize::checked_add(kept, 1).ok_or("the count of bodies overflows")?;
            } else {
                added.push(body);
            }
        }
        if kept != before.len() {
            return Err("the feature changes a body that it should leave alone".into());
        }
        if added.is_empty() {
            return Err("the feature adds no solid body".into());
        }
        Ok(added)
    }

    pub(crate) fn solid_parts_across(&self, ordinal: usize) -> Mapping<(Parts, Parts)> {
        let others = |at: usize| -> Mapping<BTreeMap<String, String>> {
            let response = self
                .bundle
                .json(&format!("{}/bodydetails/{at}.json", self.prefix))
                .map_err(|_| "the whole-studio rollback snapshot is unreadable")?;
            let mut others = BTreeMap::new();
            for body in rows(response, "bodies")? {
                let kind = text(body, "type")?;
                let consumed = consumed_by_composite(body)?;
                if !is_free_solid(body)? {
                    others.insert(text(body, "id")?.to_owned(), format!("{kind}/{consumed}"));
                }
            }
            Ok(others)
        };
        let after_ordinal = ordinal
            .checked_add(1)
            .ok_or("the derived rollback index overflows")?;
        if others(ordinal)? != others(after_ordinal)? {
            return Err("the derived feature changes a body that is not a free solid".into());
        }
        Ok((self.parts(ordinal)?, self.parts(after_ordinal)?))
    }

    pub(in crate::reader) fn frozen(&self, ordinal: usize) -> Mapping<Value> {
        let parts = self.solid_parts(ordinal)?;
        if parts.is_empty() {
            return Err("the custom feature rollback has no solid bodies".into());
        }
        self.bundle
            .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
            .cloned()
            .map_err(|_| "the custom feature rollback is unreadable".into())
    }

    pub(crate) fn parts(&self, ordinal: usize) -> Mapping<BTreeMap<String, Option<String>>> {
        if !self.indices.contains(&ordinal) {
            return Err(format!(
                "bodydetails for rollback index {ordinal} is missing"
            ));
        }
        let response = self
            .bundle
            .json(&format!("{}/bodydetails/{ordinal}.json", self.prefix))
            .map_err(|_| {
                format!("bodydetails for rollback index {ordinal} is missing or unreadable")
            })?;
        crate::archive::microversion(response, "microversionId", self.mid)?;
        let mut parts = BTreeMap::new();
        for body in rows(response, "bodies")? {
            if !is_free_solid(body)? {
                continue;
            }
            let name = body
                .pointer("/properties/name")
                .and_then(Value::as_str)
                .filter(|name| !name.trim().is_empty())
                .map(str::to_owned);
            if parts.insert(text(body, "id")?.to_owned(), name).is_some() {
                return Err("bodydetails repeats a body id".into());
            }
        }
        Ok(parts)
    }
}

fn consumed_by_composite(body: &Value) -> Mapping<bool> {
    body.get("consumedByComposite").map_or(Ok(false), |value| {
        value
            .as_bool()
            .ok_or_else(|| "a body does not state whether a composite consumed it".into())
    })
}

fn is_free_solid(body: &Value) -> Mapping<bool> {
    let solid = body.get("type").and_then(Value::as_str) == Some("SOLID");
    Ok(!consumed_by_composite(body)? && solid)
}

struct Operand<'a> {
    record: &'a Value,
    boundary: Vec<(&'a str, usize)>,
}

const F64_EXACT_INTEGER_LIMIT: u64 = 9_007_199_254_740_992;
/// Relative distance below which the stored start and end points of an edge coincide, so the
/// edge is closed.
const EDGE_CLOSED_RELATIVE: f64 = 1e-9;
const ELLIPSE_TANGENT_ALIGNMENT_TOLERANCE: f64 = 1e-9;
/// The largest distance of an edge end from the carriers of its two faces.
const END_ON_CARRIER_TOLERANCE_MM: f64 = 1e-6;
/// The smallest sine between two face normals that fixes an end tangent.
const FACE_NORMAL_CROSSING_MIN_SINE: f64 = 1e-2;
/// Below this sine a tangent from face normals does not separate a corner from
/// a tangent joint.
const DERIVED_TANGENT_CORNER_MIN_SINE: f64 = 1e-4;

fn stored_equal(first: &Value, second: &Value) -> bool {
    if std::ptr::eq(first, second) {
        return true;
    }
    match (first, second) {
        (Value::Number(first), Value::Number(second)) => {
            if first == second {
                return true;
            }
            if first.is_f64() == second.is_f64() {
                return false;
            }
            let integer = if first.is_f64() { second } else { first };
            let magnitude = integer
                .as_u64()
                .or_else(|| integer.as_i64().map(i64::unsigned_abs));
            magnitude.is_some_and(|value| value <= F64_EXACT_INTEGER_LIMIT)
                && first.as_f64() == second.as_f64()
        }
        (Value::Array(first), Value::Array(second)) => {
            first.len() == second.len()
                && first
                    .iter()
                    .zip(second)
                    .all(|(first, second)| stored_equal(first, second))
        }
        (Value::Object(first), Value::Object(second)) => {
            first.len() == second.len()
                && first.iter().all(|(key, value)| {
                    second
                        .get(key)
                        .is_some_and(|other| stored_equal(value, other))
                })
        }
        _ => first == second,
    }
}

impl PartialEq for Operand<'_> {
    fn eq(&self, other: &Self) -> bool {
        self.boundary == other.boundary && stored_equal(self.record, other.record)
    }
}

type Parts = BTreeMap<String, Option<String>>;

type Operands<'a> = BTreeMap<OperandKind, BTreeMap<&'a str, Operand<'a>>>;

/// The position and id of each feature that created an entity, by entity id.
type Creators<'a> = BTreeMap<String, Vec<(usize, &'a str)>>;

struct Transition {
    at: usize,
    interval: Option<std::ops::Range<usize>>,
}

#[derive(Default)]
struct Provenance<'a> {
    through: Option<usize>,
    previous: Operands<'a>,
    history: BTreeMap<OperandKind, BTreeMap<&'a str, Vec<Transition>>>,
    failed: Option<(usize, String)>,
}

impl<'a> Provenance<'a> {
    /// Records the entities that the state at `at` adds, changes or lacks. Without a feature
    /// that can change bodies since the last state, a stored entity that differs is the same
    /// entity measured again.
    fn observe(&mut self, at: usize, mut current: Operands<'a>, changing: bool) -> Mapping<()> {
        for (kind, previous) in &self.previous {
            for native in previous.keys() {
                if current
                    .get(kind)
                    .and_then(|values| values.get(*native))
                    .is_none()
                {
                    self.history
                        .entry(*kind)
                        .or_default()
                        .entry(*native)
                        .or_default()
                        .push(Transition { at, interval: None });
                }
            }
        }
        for kind in [OperandKind::Edge, OperandKind::Face, OperandKind::Body] {
            let Some(values) = current.get_mut(&kind) else {
                continue;
            };
            for (native, value) in values {
                for (edge, revision) in &mut value.boundary {
                    *revision = self
                        .history
                        .get(&OperandKind::Edge)
                        .and_then(|edges| edges.get(*edge))
                        .and_then(|changes| changes.last())
                        .ok_or("feature dependency boundary has no stored edge revision")?
                        .at;
                }
                let before = self
                    .previous
                    .get(&kind)
                    .and_then(|values| values.get(*native));
                if before.is_none() || changing && before != Some(value) {
                    self.history
                        .entry(kind)
                        .or_default()
                        .entry(*native)
                        .or_default()
                        .push(Transition {
                            at,
                            interval: Some(self.through.unwrap_or(0)..at),
                        });
                }
            }
        }
        self.previous = current;
        self.through = Some(at);
        Ok(())
    }
}

fn operands(response: &Value) -> Mapping<Operands<'_>> {
    let mut result = Operands::new();
    let mut insert = |kind, native, record, boundary| -> Mapping<()> {
        if result
            .entry(kind)
            .or_default()
            .insert(native, Operand { record, boundary })
            .is_some()
        {
            return Err("feature dependency topology id repeats within its kind".into());
        }
        Ok(())
    };
    for body in rows(response, "bodies")? {
        insert(OperandKind::Body, text(body, "id")?, body, Vec::new())?;
        let mut edges = BTreeMap::new();
        for edge in optional_rows(body, "edges")? {
            let native = text(edge, "id")?;
            if edges.insert(native, edge).is_some() {
                return Err("feature dependency topology repeats an edge".into());
            }
            insert(OperandKind::Edge, native, edge, Vec::new())?;
        }
        for face in optional_rows(body, "faces")? {
            let mut boundary = BTreeMap::new();
            for row in optional_rows(face, "loops")? {
                for coedge in optional_rows(row, "coedges")? {
                    let native = text(coedge, "edgeId")?;
                    if !edges.contains_key(native) {
                        return Err("feature dependency boundary edge is unresolved".into());
                    }
                    boundary.insert(native, 0usize);
                }
            }
            insert(
                OperandKind::Face,
                text(face, "id")?,
                face,
                boundary.into_iter().collect(),
            )?;
        }
    }
    Ok(result)
}

fn edge_carrier(edge: &Value) -> Mapping<Carrier> {
    let curve = edge.get("curve").ok_or("the edge has no analytic curve")?;
    let field = |key: &str, factor: f64| {
        let row = curve
            .get(key)
            .ok_or_else(|| format!("the edge curve states no {key}"))?;
        vector(row, factor)
    };
    match text(curve, "type")? {
        "LINE" => Ok(Carrier::Line {
            through: field("origin", 1000.0).or_else(|_| {
                let start = edge
                    .pointer("/geometry/startPoint")
                    .ok_or("the edge states no point of its line")?;
                vector(start, 1000.0)
            })?,
            direction: unit(field("direction", 1.0)?)?,
        }),
        "CIRCLE" => Ok(Carrier::Circle {
            center: field("origin", 1000.0)?,
            normal: unit(field("normal", 1.0).or_else(|_| field("direction", 1.0))?)?,
            radius: super::number(curve, "radius")? * 1000.0,
        }),
        kind => Err(format!(
            "the edge lies on a {kind} curve, which has no reading here"
        )),
    }
}

fn absent_edge_case(ordinal: usize, states: &[usize], sketch: bool) -> &'static str {
    if ordinal
        .checked_add(1)
        .is_some_and(|next| states.contains(&next))
    {
        "feature own result"
    } else if states.iter().any(|&at| at > ordinal) {
        "later state"
    } else if states.iter().any(|&at| at < ordinal) {
        "earlier state only"
    } else if sketch {
        "sketch edge"
    } else {
        "no captured state"
    }
}

fn load(
    bundle: &Bundle,
    prefix: &str,
    ordinal: usize,
    mid: &str,
    feature: &Value,
    report: &mut super::Report,
) -> Mapping<State> {
    let response = bundle
        .json(&format!("{prefix}/bodydetails/{ordinal}.json"))
        .map_err(|_| {
            format!("bodydetails for rollback index {ordinal} is missing or unreadable")
        })?;
    crate::archive::microversion(response, "microversionId", mid)?;
    load_response(response, ordinal, feature, report)
}

fn load_response(
    response: &Value,
    ordinal: usize,
    feature: &Value,
    report: &mut super::Report,
) -> Mapping<State> {
    let mut faces = BTreeMap::new();
    let mut live_faces = BTreeSet::new();
    let mut solid_faces = BTreeMap::new();
    let mut edges = BTreeMap::new();
    let mut bodies = BTreeSet::new();
    let mut vertices = BTreeMap::new();
    let mut owners = BTreeMap::new();
    let mut complete_vertices = true;
    let mut samples = Vec::new();
    for body in rows(response, "bodies")? {
        if !bodies.insert(text(body, "id")?.to_owned()) {
            return Err("bodydetails repeats a body id".into());
        }
        let consumed = consumed_by_composite(body)?;
        for face in optional_rows(body, "faces")? {
            let face_id = text(face, "id")?;
            if faces.insert(face_id.to_owned(), face.clone()).is_some() {
                return Err("bodydetails repeats a face id".into());
            }
            if !consumed {
                live_faces.insert(face_id.to_owned());
                if body.get("type").and_then(Value::as_str) == Some("SOLID") {
                    solid_faces.insert(face_id.to_owned(), text(body, "id")?.to_owned());
                }
            }
        }
        let mut body_vertices = BTreeSet::new();
        for vertex in optional_rows(body, "vertices")? {
            let vertex_id = text(vertex, "id")?;
            owners.insert(vertex_id.to_owned(), text(body, "id")?.to_owned());
            let at = vertex
                .get("point")
                .and_then(|at| vector(at, MM_PER_METRE).ok());
            if vertices.insert(vertex_id.to_owned(), at).is_some()
                || !body_vertices.insert(vertex_id.to_owned())
            {
                return Err("bodydetails repeats an input vertex id".into());
            }
        }
        if vertices.len() > crate::archive::ROWS {
            return Err("bodydetails exceeds the vertex limit".into());
        }
        for edge in optional_rows(body, "edges")? {
            owners.insert(text(edge, "id")?.to_owned(), text(body, "id")?.to_owned());
            complete_vertices &=
                edge.get("vertices")
                    .and_then(Value::as_array)
                    .is_some_and(|ids| {
                        ids.len() <= 2
                            && ids
                                .iter()
                                .all(|id| id.as_str().is_some_and(|id| body_vertices.contains(id)))
                    });
            if edges
                .insert(text(edge, "id")?.to_owned(), edge.clone())
                .is_some()
            {
                return Err("bodydetails repeats an edge id".into());
            }
        }
        if faces.len() > crate::archive::ROWS || edges.len() > crate::archive::ROWS {
            return Err("bodydetails exceeds the topology limit".into());
        }
    }
    let mut edge_faces: BTreeMap<&str, Vec<&Value>> = BTreeMap::new();
    for face in faces.values() {
        for lp in rows(face, "loops")? {
            for coedge in rows(lp, "coedges")? {
                let edge = text(coedge, "edgeId")?;
                if !edges.contains_key(edge) {
                    return Err("a face loop refers to a missing input edge".into());
                }
                let adjacent = edge_faces.entry(edge).or_default();
                if adjacent
                    .last()
                    .is_none_or(|prev| !std::ptr::eq(*prev, face))
                {
                    adjacent.push(face);
                }
            }
        }
    }
    for (edge_id, edge) in &edges {
        let adjacent = edge_faces
            .get(edge_id.as_str())
            .map_or(&[][..], Vec::as_slice);
        match sample_with_adjacent(edge, adjacent) {
            Ok(sample) => samples.push(sample),
            Err(reason) => report.push_coded(
                edge_id,
                crate::loss::OnshapeLossCode::EdgeGeometryUnsampled,
                format!("rollback index {ordinal}: {reason}; omitted the edge geometry sample"),
            ),
        }
    }
    text(feature, "featureId")?;
    let faces_sampled = faces
        .iter()
        .filter_map(|(id, face)| {
            if face.get("surface").is_some_and(|surface| {
                surface.get("type").and_then(Value::as_str) == Some("CYLINDER")
            }) {
                let (code, message) = if face["surface"].get("axis").is_some() {
                    (
                        crate::loss::OnshapeLossCode::CylinderAxisAssumed,
                        "the cylinder axis is read from the `axis` field, which no recorded sample settles",
                    )
                } else {
                    (
                        crate::loss::OnshapeLossCode::CylinderAxisMissing,
                        "cylinder surface axis is missing; omitted the face witness direction",
                    )
                };
                report.push_coded(
                    id,
                    code,
                    format!("rollback index {ordinal}: {message}"),
                );
            }
            face_sample(id, face)
        })
        .collect();
    Ok(State {
        input: InputState {
            bodies: bodies.into_iter().collect(),
            face_ids: faces.keys().cloned().collect(),
            samples,
            faces: faces_sampled,
        },
        faces,
        live_faces,
        solid_faces,
        edges,
        absent_edges: BTreeMap::new(),
        absent_faces: BTreeMap::new(),
        refused_queries: BTreeMap::new(),
        complete_vertices,
        vertices,
        owners,
    })
}

pub(super) fn cylinder_axis_frame(surface: &Value) -> Mapping<([f64; 3], [f64; 3])> {
    if text(surface, "type")? != "CYLINDER" {
        return Err("the selected axis face is not cylindrical".into());
    }
    Ok((
        vector(
            surface
                .get("origin")
                .ok_or("the cylinder origin is missing")?,
            MM_PER_METRE,
        )?,
        unit(vector(
            surface.get("axis").ok_or("the cylinder axis is missing")?,
            1.0,
        )?)?,
    ))
}

fn face_sample(id: &str, face: &Value) -> Option<FaceSample> {
    let surface = face.get("surface")?;
    let (planar, (origin, direction)) = match text(surface, "type").ok()? {
        "PLANE" => (
            true,
            (
                vector(surface.get("origin")?, MM_PER_METRE).ok()?,
                unit(vector(surface.get("normal")?, 1.0).ok()?).ok()?,
            ),
        ),
        "CYLINDER" => (false, cylinder_axis_frame(surface).ok()?),
        _ => return None,
    };
    Some(FaceSample {
        face: id.to_owned(),
        planar,
        origin,
        direction,
    })
}

fn sample_with_faces(edge: &Value, faces: &BTreeMap<String, Value>) -> Mapping<EdgeSample> {
    sample(edge).or_else(|reason| {
        if edge.pointer("/curve/type").and_then(Value::as_str) != Some("ICURVE") {
            return Err(reason);
        }
        let edge_id = text(edge, "id").map_err(|_| reason.clone())?;
        let adjacent: Vec<_> = faces
            .values()
            .filter(|face| {
                face.get("loops")
                    .and_then(Value::as_array)
                    .is_some_and(|loops| {
                        loops.iter().any(|lp| {
                            lp.get("coedges")
                                .and_then(Value::as_array)
                                .is_some_and(|coedges| {
                                    coedges.iter().any(|coedge| {
                                        coedge.get("edgeId").and_then(Value::as_str)
                                            == Some(edge_id)
                                    })
                                })
                        })
                    })
            })
            .collect();
        intersection_sample_with_adjacent(edge, &adjacent).ok_or(reason)
    })
}

fn sample_with_adjacent(edge: &Value, adjacent: &[&Value]) -> Mapping<EdgeSample> {
    sample(edge).or_else(|reason| intersection_sample_with_adjacent(edge, adjacent).ok_or(reason))
}

fn length(v: [f64; 3]) -> f64 {
    dot(v, v).sqrt()
}

/// The two faces whose loops use the edge, when exactly two do.
fn adjacent_faces<'a>(edge_id: &str, faces: &'a BTreeMap<String, Value>) -> Option<[&'a Value; 2]> {
    let uses = |face: &&Value| {
        optional_rows(face, "loops")
            .unwrap_or_default()
            .iter()
            .flat_map(|lp| optional_rows(lp, "coedges").unwrap_or_default())
            .any(|coedge| coedge.get("edgeId").and_then(Value::as_str) == Some(edge_id))
    };
    let mut adjacent = faces.values().filter(uses);
    let pair = [adjacent.next()?, adjacent.next()?];
    adjacent.next().is_none().then_some(pair)
}

/// The axis of a surface of revolution, with the axial and the radial part of
/// the offset of `point` from the surface origin.
fn axial_offset(surface: &Value, point: [f64; 3]) -> Mapping<([f64; 3], f64, [f64; 3])> {
    let field = |key: &str| {
        surface
            .get(key)
            .ok_or_else(|| format!("the surface {key} is missing"))
    };
    let axis = unit(vector(field("axis")?, 1.0)?)?;
    let offset = sub(point, vector(field("origin")?, 1000.0)?);
    let along = dot(offset, axis);
    Ok((axis, along, sub(offset, axis.map(|v| v * along))))
}

/// The unit normal, of either sign, of the stated carrier of `face` at `point`.
fn carrier_normal(face: &Value, point: [f64; 3]) -> Mapping<[f64; 3]> {
    let surface = face.get("surface").ok_or("the face states no surface")?;
    match text(surface, "type")? {
        "PLANE" => unit(vector(
            surface.get("normal").ok_or("the plane normal is missing")?,
            1.0,
        )?),
        "CYLINDER" => unit(axial_offset(surface, point)?.2),
        "CONE" => {
            let (axis, _, radial) = axial_offset(surface, point)?;
            let (sin, cos) = super::number(surface, "halfAngle")?.sin_cos();
            unit(sub(unit(radial)?.map(|v| v * cos), axis.map(|v| v * sin)))
        }
        "TORUS" => {
            let (axis, along, radial) = axial_offset(surface, point)?;
            let major = super::number(surface, "majorRadius")? * 1000.0;
            let from_ring = length(radial) - major;
            let outward = unit(radial)?;
            unit([0, 1, 2].map(|i| outward[i] * from_ring + axis[i] * along))
        }
        kind => Err(format!("a {kind} face states no carrier with a normal")),
    }
}

/// The distance in millimetres of `point` from the stated carrier of `face`.
fn carrier_gap(face: &Value, point: [f64; 3]) -> Mapping<f64> {
    let surface = face.get("surface").ok_or("the face states no surface")?;
    let millimetres = |key: &str| super::number(surface, key).map(|v| v * 1000.0);
    let gap = match text(surface, "type")? {
        "PLANE" => {
            let origin = surface.get("origin").ok_or("the plane origin is missing")?;
            dot(
                sub(point, vector(origin, 1000.0)?),
                carrier_normal(face, point)?,
            )
        }
        "CYLINDER" => length(axial_offset(surface, point)?.2) - millimetres("radius")?,
        "CONE" => {
            let (_, along, radial) = axial_offset(surface, point)?;
            let (sin, cos) = super::number(surface, "halfAngle")?.sin_cos();
            (length(radial) - millimetres("radius")?) * cos - along * sin
        }
        "TORUS" => {
            let (_, along, radial) = axial_offset(surface, point)?;
            (length(radial) - millimetres("majorRadius")?).hypot(along)
                - millimetres("minorRadius")?
        }
        kind => return Err(format!("a {kind} face states no carrier with a normal")),
    };
    Ok(gap.abs())
}

/// Refuses a cone `face` where no stored point of `edge` shows the direction in
/// which the section radius grows: a point in the plane of the cone origin fits
/// both directions.
fn require_cone_direction(face: &Value, edge: &Value) -> Mapping<()> {
    let surface = face.get("surface").ok_or("the face states no surface")?;
    if text(surface, "type")? != "CONE" {
        return Ok(());
    }
    let sine = super::number(surface, "halfAngle")?.sin();
    let mut shown = false;
    for key in ["startPoint", "midPoint", "endPoint"] {
        let Some(row) = edge.get("geometry").and_then(|geometry| geometry.get(key)) else {
            continue;
        };
        let point = vector(row, 1000.0)?;
        if carrier_gap(face, point)? > END_ON_CARRIER_TOLERANCE_MM {
            return Err(format!("{key} is off the cone of an adjacent face"));
        }
        shown |= (axial_offset(surface, point)?.1 * sine).abs() > END_ON_CARRIER_TOLERANCE_MM;
    }
    if shown {
        Ok(())
    } else {
        Err("no stored point of the edge shows the direction in which the cone radius grows".into())
    }
}

/// The direction, of either sign, in which the carriers of the two faces of an
/// edge meet at the end `point_key` of that edge.
fn end_tangent_from_faces(
    edge_id: &str,
    edge: &Value,
    point_key: &str,
    faces: &BTreeMap<String, Value>,
) -> Mapping<[f64; 3]> {
    let end = edge
        .get("geometry")
        .and_then(|geometry| geometry.get(point_key))
        .ok_or_else(|| format!("the edge states no {point_key}"))?;
    let end = vector(end, 1000.0)?;
    let [first, second] =
        adjacent_faces(edge_id, faces).ok_or("the edge does not bound exactly two faces")?;
    for face in [first, second] {
        let gap = carrier_gap(face, end)?;
        if gap.is_nan() || gap > END_ON_CARRIER_TOLERANCE_MM {
            return Err(format!(
                "{point_key} is off the carrier of an adjacent face"
            ));
        }
        require_cone_direction(face, edge)?;
    }
    let crossing = cross(carrier_normal(first, end)?, carrier_normal(second, end)?);
    if length(crossing) < FACE_NORMAL_CROSSING_MIN_SINE {
        return Err(format!(
            "the normals of the two adjacent faces are parallel or almost parallel at {point_key}"
        ));
    }
    unit(crossing)
}

/// Whether an edge without vertices is a ring: a circle, or an edge whose
/// stored start and end points coincide.
fn closed_without_vertices(edge: &Value) -> bool {
    if edge.pointer("/curve/type").and_then(Value::as_str) == Some("CIRCLE") {
        return true;
    }
    let end = |key: &str| {
        let row = edge.get("geometry")?.get(key)?;
        vector(row, 1000.0).ok()
    };
    end("startPoint")
        .zip(end("endPoint"))
        .is_some_and(|(start, end)| {
            let scale = start
                .iter()
                .chain(&end)
                .fold(1.0_f64, |scale, v| scale.max(v.abs()));
            length(sub(end, start)) <= EDGE_CLOSED_RELATIVE * scale
        })
}

/// The tangent of an edge at one of its ends, of either sign.
#[derive(Clone)]
struct EndTangent {
    direction: [f64; 3],
    from_faces: bool,
}

fn end_tangent(
    edge_id: &str,
    edge: &Value,
    [vector_key, point_key]: [&str; 2],
    faces: &BTreeMap<String, Value>,
) -> Mapping<EndTangent> {
    let stated = edge
        .get("geometry")
        .and_then(|geometry| geometry.get(vector_key))
        .and_then(|row| unit(vector(row, 1.0).ok()?).ok());
    if let Some(direction) = stated {
        return Ok(EndTangent {
            direction,
            from_faces: false,
        });
    }
    end_tangent_from_faces(edge_id, edge, point_key, faces)
        .map(|direction| EndTangent {
            direction,
            from_faces: true,
        })
        .map_err(|reason| {
            format!(
                "tangent propagation needs the endpoint tangents of each edge that it meets; edge {edge_id} states no usable {vector_key}, and its faces do not give one: {reason}"
            )
        })
}

fn intersection_sample_with_adjacent(edge: &Value, adjacent: &[&Value]) -> Option<EdgeSample> {
    if edge.pointer("/curve/type")?.as_str()? != "ICURVE" {
        return None;
    }
    let [first, second] = adjacent else {
        return None;
    };
    let normal = |face: &Value, point: [f64; 3]| carrier_normal(face, point).ok();
    let geometry = edge.get("geometry")?;
    let start = vector(geometry.get("startPoint")?, MM_PER_METRE).ok()?;
    let mid = vector(geometry.get("midPoint")?, MM_PER_METRE).ok()?;
    let start_tangent = unit(cross(normal(first, start)?, normal(second, start)?)).ok()?;
    let stated = unit(vector(geometry.get("startVector")?, 1.0).ok()?).ok()?;
    let alignment = (0..3).map(|i| stated[i] * start_tangent[i]).sum::<f64>();
    if alignment.abs() < 1.0 - PROFILE_NORMAL_PARALLEL_TOLERANCE {
        return None;
    }
    let tangent = unit(cross(normal(first, mid)?, normal(second, mid)?)).ok()?;
    let mut line = edge.clone();
    line["curve"] = json!({"type":"LINE","direction":point(tangent)});
    let mut result = sample(&line).ok()?;
    result.tangent = tangent.map(|v| if alignment < 0.0 { -v } else { v });
    Some(result)
}

pub(in crate::reader) fn sample(edge: &Value) -> Mapping<EdgeSample> {
    let curve = edge
        .get("curve")
        .ok_or("the input edge has no analytic curve")?;
    let geometry = edge
        .get("geometry")
        .ok_or("the input edge has no geometric data")?;
    let mid = vector(
        geometry.get("midPoint").ok_or("edge midpoint is missing")?,
        MM_PER_METRE,
    )?;
    let start = vector(
        geometry.get("startPoint").ok_or("edge start is missing")?,
        MM_PER_METRE,
    )?;
    let end = vector(
        geometry.get("endPoint").ok_or("edge end is missing")?,
        MM_PER_METRE,
    )?;
    let tangent = match text(curve, "type")? {
        "LINE" => unit(vector(
            curve.get("direction").ok_or("line direction is missing")?,
            1.0,
        )?)?,
        "CIRCLE" => {
            let center = vector(
                curve.get("origin").ok_or("circle center is missing")?,
                MM_PER_METRE,
            )?;
            let axis = unit(vector(
                curve
                    .get("normal")
                    .or_else(|| curve.get("direction"))
                    .ok_or("circle axis is missing")?,
                1.0,
            )?)?;
            let ccw = unit(cross(axis, sub(mid, center)))?;
            let forward = conic_forward(
                "circle",
                geometry,
                [start, mid, end, center],
                false,
                || unit(cross(axis, sub(start, center))),
                || {
                    let u = unit(sub(start, center))?;
                    let v = cross(axis, u);
                    let angle = |point: [f64; 3]| {
                        let offset = sub(point, center);
                        dot(offset, v).atan2(dot(offset, u))
                    };
                    Ok((0.0, angle(mid), angle(end)))
                },
            )?;
            if forward {
                ccw
            } else {
                ccw.map(|v| -v)
            }
        }
        "ELLIPSE" => {
            let center = vector(
                curve.get("origin").ok_or("ellipse center is missing")?,
                MM_PER_METRE,
            )?;
            let normal = unit(vector(
                curve.get("normal").ok_or("ellipse normal is missing")?,
                1.0,
            )?)?;
            let major = unit(vector(
                curve
                    .get("majorAxis")
                    .ok_or("ellipse major axis is missing")?,
                1.0,
            )?)?;
            let radius = |key: &str| {
                super::number(curve, key)
                    .ok()
                    .filter(|r| *r > 0.0)
                    .map(|r| r * MM_PER_METRE)
                    .ok_or_else(|| format!("ellipse {key} is missing or not positive"))
            };
            let (a, b) = (radius("majorRadius")?, radius("minorRadius")?);
            let minor = cross(normal, major);
            let local = |point: [f64; 3]| {
                let offset = sub(point, center);
                (dot(offset, major), dot(offset, minor))
            };
            let (x, y) = local(mid);
            let forward = conic_forward(
                "ellipse",
                geometry,
                [start, mid, end, center],
                true,
                || {
                    let (sx, sy) = local(start);
                    unit([0, 1, 2].map(|i| -a * sy / b * major[i] + b * sx / a * minor[i]))
                },
                || {
                    let angle = |(px, py): (f64, f64)| (py / b).atan2(px / a);
                    Ok((angle(local(start)), angle((x, y)), angle(local(end))))
                },
            )?;
            let sense = if forward { 1.0 } else { -1.0 };
            let (along_major, along_minor) = (-sense * a * y / b, sense * b * x / a);
            unit([0, 1, 2].map(|i| along_major * major[i] + along_minor * minor[i]))?
        }
        other => {
            let mut stored: Vec<&str> = curve
                .as_object()
                .map(|fields| fields.keys().map(String::as_str).collect())
                .unwrap_or_default();
            stored.sort_unstable();
            return Err(format!(
                "{other} input edges have no tangent rule; the stored curve fields are [{}]; the exporter must store an analytic carrier or spline degree, knots, control points and weights; sample points alone do not define the curve",
                stored.join(", ")
            ));
        }
    };
    Ok(EdgeSample {
        edge: text(edge, "id")?.to_owned(),
        interior: mid,
        start,
        end,
        tangent,
        vertices: match edge
            .get("vertices")
            .and_then(Value::as_array)
            .map(Vec::as_slice)
        {
            Some([start, end]) => start
                .as_str()
                .zip(end.as_str())
                .map(|(start, end)| [start.to_owned(), end.to_owned()]),
            _ => None,
        },
    })
}

impl State {
    pub(crate) fn body_scope_key(&self, feature: &Value, key: &str) -> Mapping<()> {
        let bodies: BTreeSet<&str> = self.input.bodies.iter().map(String::as_str).collect();
        if bodies.is_empty() {
            return Err("the input body id is missing".into());
        }
        let mut selected = BTreeSet::new();
        for query in queries(feature, key)? {
            for native in rows(query, "deterministicIds")? {
                let native = native
                    .as_str()
                    .ok_or("a Boolean scope id is not a string")?;
                selected.insert(native);
            }
        }
        if selected.is_empty() || !selected.is_subset(&bodies) {
            return Err(
                "the Boolean scope does not select bodies that exist at this feature's rollback index"
                    .into(),
            );
        }
        Ok(())
    }

    pub(in crate::reader) fn selection(
        &self,
        feature: &Value,
        key: &str,
        kind: OperandKind,
    ) -> Reading<Picked> {
        self.select(feature, key, kind, false)
    }

    /// The edges that the query list `key` of a fillet rounds: each selected
    /// edge, and each edge that bounds a selected face.
    pub(in crate::reader) fn fillet_edges(&self, feature: &Value, key: &str) -> Reading<Picked> {
        self.select(feature, key, OperandKind::Edge, true)
    }

    fn select(
        &self,
        feature: &Value,
        key: &str,
        kind: OperandKind,
        faces_give_edges: bool,
    ) -> Reading<Picked> {
        let (kind, stored) = match kind {
            OperandKind::Edge => ("edges", &self.edges),
            OperandKind::Body | OperandKind::Face => ("faces", &self.faces),
        };
        let refuse = |reason: String| Refusal::new(Cause::Parameter(key.to_owned()), reason);
        let mut selected = BTreeSet::new();
        for query in queries(feature, key)? {
            let ids = rows(query, "deterministicIds").map_err(refuse)?;
            if ids.is_empty() {
                let suppressed = if matches!(super::suppression(feature), Ok(true)) {
                    "; the feature is suppressed"
                } else {
                    ""
                };
                let reason = query
                    .get("queryString")
                    .and_then(Value::as_str)
                    .and_then(|source| self.refused_queries.get(source))
                    .map(|reason| format!(": {reason}"))
                    .unwrap_or_default();
                return Err(refuse(format!(
                    "a query of {key} states no deterministic id, and its query string is not evaluated against the input {kind}{suppressed}{reason}"
                )));
            }
            for entry in ids {
                let native = entry
                    .as_str()
                    .ok_or_else(|| refuse("a deterministic id is not a string".into()))?;
                if let Some(face) = self.faces.get(native).filter(|_| faces_give_edges) {
                    let mut bounded = false;
                    for lp in rows(face, "loops").map_err(refuse)? {
                        for coedge in rows(lp, "coedges").map_err(refuse)? {
                            let edge = text(coedge, "edgeId").map_err(refuse)?;
                            let (edge, _) = self.edges.get_key_value(edge).ok_or_else(|| {
                                refuse("a selected face bounds a missing input edge".into())
                            })?;
                            selected.insert(edge.as_str());
                            bounded = true;
                        }
                    }
                    if !bounded {
                        return Err(refuse(format!(
                            "the selected face {native} states no boundary edge"
                        )));
                    }
                    continue;
                }
                if !stored.contains_key(native) {
                    let detail = if kind == "edges" {
                        self.absent_edges
                            .get(native)
                            .map(|case| format!("; {case}; no input edge identity is proved"))
                            .unwrap_or_default()
                    } else {
                        let plane = super::features::datum_plane(feature, key)
                            .ok()
                            .flatten()
                            .map(|plane| {
                                format!("; the query names the construction plane {plane}")
                            });
                        let case = self
                            .absent_faces
                            .get(native)
                            .map(|case| format!("; {case}; no input face identity is proved"));
                        [plane, case].into_iter().flatten().collect()
                    };
                    return Err(refuse(format!("deterministic {kind} id {native} is absent at this feature's rollback index{detail}")));
                }
                selected.insert(native);
            }
        }
        Ok(Picked {
            ids: selected.into_iter().map(str::to_owned).collect(),
        })
    }
    pub(in crate::reader) fn tangent_chain(&self, selection: &Picked) -> Mapping<Picked> {
        let reason = "tangent propagation needs complete input vertices and endpoint tangents; an edge states neither two vertices nor a closed curve";
        if !self.complete_vertices {
            return Err(reason.into());
        }
        let mut incident: BTreeMap<&str, Vec<(&str, Mapping<EndTangent>)>> = BTreeMap::new();
        for (edge_id, edge) in &self.edges {
            let vertices = rows(edge, "vertices").map_err(|_| reason)?;
            if vertices.is_empty() && closed_without_vertices(edge) {
                continue;
            }
            let [start, end] = vertices else {
                return Err(reason.into());
            };
            for (vertex, keys) in [
                (start, ["startVector", "startPoint"]),
                (end, ["endVector", "endPoint"]),
            ] {
                incident
                    .entry(vertex.as_str().ok_or(reason)?)
                    .or_default()
                    .push((
                        edge_id.as_str(),
                        end_tangent(edge_id, edge, keys, &self.faces),
                    ));
            }
        }
        let mut selected: BTreeSet<String> = selection.ids.iter().cloned().collect();
        let mut pending: Vec<String> = selected.iter().cloned().collect();
        while let Some(edge_id) = pending.pop() {
            let edge = self.edges.get(&edge_id).ok_or(reason)?;
            for vertex in rows(edge, "vertices").map_err(|_| reason)? {
                let neighbours = incident.get(vertex.as_str().ok_or(reason)?).ok_or(reason)?;
                let tangent = neighbours
                    .iter()
                    .find(|(id, _)| *id == edge_id)
                    .map(|(_, tangent)| tangent.clone())
                    .ok_or(reason)??;
                for (other, other_tangent) in neighbours.iter().filter(|(id, _)| *id != edge_id) {
                    let other_tangent = other_tangent.clone()?;
                    let (a, b) = (tangent.direction, other_tangent.direction);
                    if dot(a, b).abs() >= 1.0 - PROFILE_NORMAL_PARALLEL_TOLERANCE {
                        if selected.insert((*other).to_owned()) {
                            pending.push((*other).to_owned());
                        }
                    } else if (tangent.from_faces || other_tangent.from_faces)
                        && length(cross(a, b)) < DERIVED_TANGENT_CORNER_MIN_SINE
                    {
                        return Err(format!(
                            "tangent propagation cannot decide whether edges {edge_id} and {other} are tangent: an end tangent comes from face normals, and the angle is too small to prove a corner"
                        ));
                    }
                }
            }
        }
        Ok(Picked {
            ids: selected.into_iter().collect(),
        })
    }

    pub(in crate::reader) fn require_edges(&self, selection: &Picked) -> Mapping<()> {
        for edge_id in &selection.ids {
            sample_with_faces(
                self.edges.get(edge_id).ok_or("input edge is missing")?,
                &self.faces,
            )?;
        }
        Ok(())
    }
    pub(in crate::reader) fn next_face(
        &self,
        feature: &Value,
        profile: &super::selection::Profile,
        sketches: &[super::sketch::SolvedSketch],
    ) -> Mapping<Picked> {
        next::prove(self, feature, profile, sketches).map_err(|reason| {
            format!(
                "UP_TO_NEXT needs exact coverage and first intersection over the complete profile: {reason}"
            )
        })
    }

    pub(in crate::reader) fn profile_face_frame(&self, id: &str) -> Mapping<Value> {
        let mut frame = self.face_frame(id)?;
        let oriented = self
            .faces
            .get(id)
            .and_then(|face| face.get("orientation"))
            .and_then(Value::as_bool)
            .ok_or("the profile face orientation is missing")?;
        if !oriented {
            let normal = vector(&frame["normal"], -1.0)?;
            frame["normal"] = point(normal);
        }
        Ok(frame)
    }

    pub(in crate::reader) fn require_profile_plane(&self, selection: &Picked) -> Mapping<()> {
        let mut plane: Option<([f64; 3], [f64; 3])> = None;
        if selection.ids.is_empty() {
            return Err("the body-face profile is empty".into());
        }
        for id in &selection.ids {
            let frame = self.profile_face_frame(id)?;
            let origin = vector(&frame["origin"], 1.0)?;
            let normal = vector(&frame["normal"], 1.0)?;
            if let Some((first_origin, first_normal)) = plane {
                let parallel = cross(first_normal, normal);
                let offset = sub(origin, first_origin);
                if parallel
                    .iter()
                    .any(|v| v.abs() > PROFILE_NORMAL_PARALLEL_TOLERANCE)
                    || offset
                        .iter()
                        .zip(first_normal)
                        .map(|(a, b)| a * b)
                        .sum::<f64>()
                        .abs()
                        > PROFILE_PLANE_OFFSET_TOLERANCE_MM
                {
                    return Err("the body-face profile faces are not coplanar".into());
                }
            } else {
                plane = Some((origin, normal));
            }
        }
        Ok(())
    }

    pub(in crate::reader) fn require_terminating_face(&self, selection: &Picked) -> Mapping<()> {
        let [face_id] = selection.ids.as_slice() else {
            return Err("more than one terminating face is not supported yet".into());
        };
        let face = self.faces.get(face_id).ok_or("input face is missing")?;
        let surface = face
            .get("surface")
            .ok_or("terminating face surface is missing")?;
        if surface.get("type").and_then(Value::as_str) == Some("PLANE") {
            return self.require_planes(selection);
        }
        evaluations::require_surface_carrier(surface)
            .map_err(|reason| format!("terminating face: {reason}"))
    }

    /// Proves that the selection is one planar face of the input state.
    pub(in crate::reader) fn require_planar_face(&self, selection: &Picked) -> Mapping<()> {
        let [face_id] = selection.ids.as_slice() else {
            return Err("a mirror plane needs one face".into());
        };
        let face = self.faces.get(face_id).ok_or("input face is missing")?;
        if face.pointer("/surface/type").and_then(Value::as_str) != Some("PLANE") {
            return Err("the mirror plane face is not planar".into());
        }
        Ok(())
    }

    pub(in crate::reader) fn require_planes(&self, selection: &Picked) -> Mapping<()> {
        let [face_id] = selection.ids.as_slice() else {
            return Err("more than one terminating face is not supported yet".into());
        };
        let face = self.faces.get(face_id).ok_or("input face is missing")?;
        if face.pointer("/surface/type").and_then(Value::as_str) != Some("PLANE") {
            return Err("non-planar terminating faces are not supported yet".into());
        }
        let loops = rows(face, "loops")?;
        if loops.is_empty() {
            return Err("the terminating face boundary is missing".into());
        }
        for lp in loops {
            for coedge in rows(lp, "coedges")? {
                sample_with_faces(
                    self.edges
                        .get(text(coedge, "edgeId")?)
                        .ok_or("face boundary edge is missing")?,
                    &self.faces,
                )?;
            }
        }
        Ok(())
    }

    pub(in crate::reader) fn holders(&self, id: &str) -> &[String] {
        match self.owners.get(id) {
            Some(body) => std::slice::from_ref(body),
            None if self.vertices.contains_key(id) || self.edges.contains_key(id) => {
                &self.input.bodies
            }
            None => &[],
        }
    }

    pub(in crate::reader) fn vertex(&self, id: &str) -> Option<[f64; 3]> {
        *self.vertices.get(id)?
    }

    /// The stored geometry of the edge or vertex `id`, or `None` where the
    /// state lists neither under that id.
    pub(in crate::reader) fn carrier(&self, id: &str) -> Option<Mapping<Carrier>> {
        if let Some(vertex) = self.vertices.get(id) {
            return Some(
                vertex
                    .map(Carrier::Point)
                    .ok_or_else(|| "the vertex states no position".into()),
            );
        }
        self.edges.get(id).map(edge_carrier)
    }

    pub(in crate::reader) fn straight_edge(&self, id: &str) -> Option<&EdgeSample> {
        let edge = self.edges.get(id)?;
        if edge.pointer("/curve/type").and_then(Value::as_str) != Some("LINE") {
            return None;
        }
        self.input.samples.iter().find(|sample| sample.edge == id)
    }
    pub(in crate::reader) fn plane_operand(&self, id: &str) -> Option<&'static str> {
        if self.faces.contains_key(id) {
            return self.face_frame(id).ok().map(|_| "plane");
        }
        if let Some(edge) = self.edges.get(id) {
            return Some(
                if edge.pointer("/curve/type").and_then(Value::as_str) == Some("LINE") {
                    "line"
                } else {
                    "curve"
                },
            );
        }
        self.vertices.contains_key(id).then_some("point")
    }

    pub(in crate::reader) fn lists_face(&self, id: &str) -> bool {
        self.faces.contains_key(id)
    }

    /// A point and the unit direction of the line that carries the edge, in millimetres.
    pub(in crate::reader) fn edge_line(&self, id: &str) -> Mapping<([f64; 3], [f64; 3])> {
        let curve = self
            .edges
            .get(id)
            .and_then(|edge| edge.get("curve"))
            .ok_or("the edge carrier is missing")?;
        let read = |key, factor| {
            vector(
                curve
                    .get(key)
                    .ok_or("the edge line has no origin or direction")?,
                factor,
            )
        };
        Ok((read("origin", 1000.0)?, unit(read("direction", 1.0)?)?))
    }

    /// The end points of the edge in millimetres, each with the stored unit tangent there.
    pub(in crate::reader) fn edge_ends(&self, id: &str) -> Mapping<Vec<([f64; 3], [f64; 3])>> {
        let geometry = self
            .edges
            .get(id)
            .and_then(|edge| edge.get("geometry"))
            .ok_or("the edge has no stored end points")?;
        let read = |key, factor| {
            vector(
                geometry
                    .get(key)
                    .ok_or("the edge has no stored end points or end tangents")?,
                factor,
            )
        };
        [("startPoint", "startVector"), ("endPoint", "endVector")]
            .into_iter()
            .map(|(point, tangent)| Ok((read(point, 1000.0)?, unit(read(tangent, 1.0)?)?)))
            .collect()
    }

    /// The position of the vertex in millimetres: its stored point, or the end point of an
    /// edge that lists the vertex.
    pub(in crate::reader) fn vertex_point(&self, id: &str) -> Mapping<[f64; 3]> {
        if let Some(point) = self.vertex(id) {
            return Ok(point);
        }
        for edge in self.edges.values() {
            let Some([start, end]) = edge
                .get("vertices")
                .and_then(Value::as_array)
                .map(Vec::as_slice)
            else {
                continue;
            };
            for (vertex, key) in [(start, "startPoint"), (end, "endPoint")] {
                if vertex.as_str() == Some(id) {
                    if let Some(point) = edge.get("geometry").and_then(|g| g.get(key)) {
                        return vector(point, 1000.0);
                    }
                }
            }
        }
        Err("the selected vertex has no stored position".into())
    }

    /// The stored edges of the loops of `face_id`, each once.
    pub(in crate::reader) fn face_edges(&self, face_id: &str) -> Mapping<Vec<Value>> {
        let face = self
            .faces
            .get(face_id)
            .ok_or("the sketched face is missing from its input state")?;
        let mut seen = BTreeSet::new();
        let mut edges = Vec::new();
        for lp in rows(face, "loops")? {
            for coedge in rows(lp, "coedges")? {
                let id = text(coedge, "edgeId")?;
                if seen.insert(id) {
                    edges.push(
                        self.edges
                            .get(id)
                            .ok_or("a face loop refers to a missing input edge")?
                            .clone(),
                    );
                }
            }
        }
        if edges.is_empty() {
            return Err("the sketched face stores no edges".into());
        }
        Ok(edges)
    }

    /// The stored edges of every flat face within `slack` millimetres of the plane through `origin`
    /// across the unit vector `normal`, each once. Refuses where one of the faces `sketched` lies
    /// elsewhere. The state lists every face, so it holds one that it does not name under another id.
    pub(in crate::reader) fn level_edges(
        &self,
        origin: [f64; 3],
        normal: [f64; 3],
        slack: f64,
        sketched: &[&str],
    ) -> Mapping<Vec<Value>> {
        let mut edges = BTreeMap::new();
        let mut level = BTreeSet::new();
        for (id, face) in &self.faces {
            let Some(surface) = face
                .get("surface")
                .filter(|surface| surface.get("type").and_then(Value::as_str) == Some("PLANE"))
            else {
                continue;
            };
            let stored = |key: &str| surface.get(key).ok_or("a stored plane is incomplete");
            let tilt = cross(unit(vector(stored("normal")?, 1.0)?)?, normal);
            let aside = sub(vector(stored("origin")?, MM_PER_METRE)?, origin);
            let height: f64 = aside.iter().zip(normal).map(|(a, b)| a * b).sum();
            if tilt.iter().all(|part| part.abs() <= NEAR_PLANE_TILT) && height.abs() <= slack {
                level.insert(id.clone());
                for edge in self.face_edges(id)? {
                    edges.insert(text(&edge, "id")?.to_owned(), edge);
                }
            }
        }
        if sketched
            .iter()
            .any(|face| self.faces.contains_key(*face) && !level.contains(*face))
        {
            return Err(
                "the sketched face does not lie in the sketch plane before the sketch".into(),
            );
        }
        Ok(edges.into_values().collect())
    }

    /// The stored orientation of the face: `false` reverses its surface normal.
    pub(crate) fn face_sense(&self, face_id: &str) -> Option<bool> {
        self.faces.get(face_id)?.get("orientation")?.as_bool()
    }

    pub(crate) fn face_frame(&self, face_id: &str) -> Mapping<Value> {
        let face = self
            .faces
            .get(face_id)
            .ok_or("the sketch face is absent at this feature's rollback index")?;
        let surface = face
            .get("surface")
            .ok_or("the sketch attachment surface is missing")?;
        if text(surface, "type")? != "PLANE" {
            return Err("the sketch attachment surface is not planar".into());
        }
        Ok(
            json!({"origin":point(vector(surface.get("origin").ok_or("the sketch attachment support origin is missing")?,MM_PER_METRE)?),
            "normal":point(unit(vector(surface.get("normal").ok_or("the sketch attachment support normal is missing")?,1.0)?)?)}),
        )
    }

    pub(in crate::reader) fn cylinder(&self, feature: &Value, key: &str) -> Reading<Cylinder> {
        let selection = self.selection(feature, key, OperandKind::Face)?;
        let (
            face,
            Axis {
                origin,
                direction: axis,
                ..
            },
        ) = self.cylinder_axis(&selection)?;
        let radius = super::number(&face["surface"], "radius")? * MM_PER_METRE;
        if !(radius > 0.0 && radius.is_finite()) {
            return Err("the cylinder radius is not positive".into());
        }
        let mut low = f64::INFINITY;
        let mut high = f64::NEG_INFINITY;
        let mut note = |point: [f64; 3]| {
            let along: f64 = sub(point, origin)
                .iter()
                .zip(axis)
                .map(|(a, b)| a * b)
                .sum();
            low = low.min(along);
            high = high.max(along);
        };
        for lp in rows(face, "loops")? {
            for coedge in rows(lp, "coedges")? {
                let edge = self
                    .edges
                    .get(text(coedge, "edgeId")?)
                    .ok_or("a cylinder boundary edge is missing")?;
                if edge.pointer("/curve/type").and_then(Value::as_str) == Some("CIRCLE") {
                    let center = edge
                        .pointer("/curve/origin")
                        .ok_or("a cylinder boundary circle has no origin")?;
                    note(vector(center, MM_PER_METRE)?);
                    continue;
                }
                let geometry = edge
                    .get("geometry")
                    .ok_or("a cylinder boundary edge has no geometry")?;
                for key in ["startPoint", "endPoint"] {
                    note(vector(
                        geometry
                            .get(key)
                            .ok_or("a cylinder boundary edge end is missing")?,
                        MM_PER_METRE,
                    )?);
                }
            }
        }
        if !(low.is_finite() && high.is_finite() && high > low) {
            return Err("the cylinder face has no axial extent".into());
        }
        Ok(Cylinder {
            origin,
            axis,
            radius,
            low,
            high,
        })
    }

    /// The axis of a full turn about `key`. A circular edge states it: its
    /// sense does not change the set of turned positions.
    pub(in crate::reader) fn full_turn_axis(&self, feature: &Value, key: &str) -> Reading<Axis> {
        let circle = self
            .selection(feature, key, OperandKind::Edge)
            .ok()
            .and_then(|selection| match selection.ids.as_slice() {
                [edge] => self.edges.get(edge)?.get("curve"),
                _ => None,
            })
            .filter(|curve| curve.get("type").and_then(Value::as_str) == Some("CIRCLE"));
        let Some(circle) = circle else {
            return self.axis(feature, key);
        };
        Ok(Axis {
            origin: vector(
                circle.get("origin").ok_or("axis origin is missing")?,
                1000.0,
            )?,
            direction: unit(vector(
                circle.get("normal").ok_or("axis direction is missing")?,
                1.0,
            )?)?,
            line: None,
        })
    }

    /// The circle of the one edge that `key` selects, or `None` when `key` selects
    /// anything else.
    pub(in crate::reader) fn circle(
        &self,
        feature: &Value,
        key: &str,
    ) -> Reading<Option<EdgeCircle>> {
        let Ok(selection) = self.selection(feature, key, OperandKind::Edge) else {
            return Ok(None);
        };
        let [id] = selection.ids.as_slice() else {
            return Ok(None);
        };
        let edge = self.edges.get(id).ok_or("the circular edge is missing")?;
        let curve = edge.get("curve").ok_or("the edge curve is missing")?;
        if text(curve, "type")? != "CIRCLE" {
            return Ok(None);
        }
        Ok(Some(EdgeCircle {
            edge: id.clone(),
            center: vector(
                curve.get("origin").ok_or("the circle center is missing")?,
                1000.0,
            )?,
            normal: unit(vector(
                curve.get("normal").ok_or("the circle normal is missing")?,
                1.0,
            )?)?,
            start: vector(
                edge.pointer("/geometry/startPoint")
                    .ok_or("the circular edge start is missing")?,
                1000.0,
            )?,
        }))
    }

    pub(in crate::reader) fn axis(&self, feature: &Value, key: &str) -> Reading<Axis> {
        let selection = match self.selection(feature, key, OperandKind::Edge) {
            Ok(selection) => selection,
            Err(refusal) => {
                return match self.selection(feature, key, OperandKind::Face) {
                    Ok(faces) => Ok(self.cylinder_axis(&faces)?.1),
                    Err(_) => Err(refusal),
                }
            }
        };
        let [edge_id] = selection.ids.as_slice() else {
            return Err("a revolve axis needs exactly one straight input edge".into());
        };
        let edge = self.edges.get(edge_id).ok_or("axis edge is missing")?;
        let curve = edge.get("curve").ok_or("axis curve is missing")?;
        match text(curve, "type")? {
            "LINE" => {}
            "CIRCLE" => {
                return Err(format!(
                    "{key} selects a circular edge, and the sense of an axis from its normal is not established (ONSHAPE-045)"
                )
                .into())
            }
            _ => {
                return Err(format!("{key} selects a curved edge that states no straight axis").into())
            }
        }
        Ok(Axis {
            origin: vector(
                curve.get("origin").ok_or("axis origin is missing")?,
                MM_PER_METRE,
            )?,
            direction: unit(vector(
                curve.get("direction").ok_or("axis direction is missing")?,
                1.0,
            )?)?,
            line: None,
        })
    }
}

impl State {
    /// The one cylindrical face of `faces`, and its axis.
    fn cylinder_axis(&self, faces: &Picked) -> Reading<(&Value, Axis)> {
        let [face_id] = faces.ids.as_slice() else {
            return Err("an axis from a face needs exactly one cylindrical face".into());
        };
        let face = self.faces.get(face_id).ok_or("the axis face is missing")?;
        let surface = face
            .get("surface")
            .ok_or("the axis face surface is missing")?;
        let (origin, direction) = cylinder_axis_frame(surface)?;
        let axis = Axis {
            origin,
            direction,
            line: None,
        };
        Ok((face, axis))
    }
}

#[cfg(test)]
impl State {
    pub(crate) fn testing_faces(faces: Vec<Value>, edges: Vec<Value>) -> Self {
        let mut state = Self::testing(edges);
        state.faces = faces
            .into_iter()
            .filter_map(|face| Some((face.get("id")?.as_str()?.to_owned(), face)))
            .collect();
        state
    }

    pub(crate) fn testing(edges: Vec<Value>) -> Self {
        Self {
            input: InputState {
                bodies: Vec::new(),
                face_ids: BTreeSet::new(),
                samples: Vec::new(),
                faces: Vec::new(),
            },
            faces: BTreeMap::new(),
            live_faces: BTreeSet::new(),
            solid_faces: BTreeMap::new(),
            absent_edges: BTreeMap::new(),
            absent_faces: BTreeMap::new(),
            refused_queries: BTreeMap::new(),
            complete_vertices: true,
            vertices: BTreeMap::new(),
            owners: BTreeMap::new(),
            edges: edges
                .into_iter()
                .filter_map(|edge| Some((edge.get("id")?.as_str()?.to_owned(), edge)))
                .collect(),
        }
    }
}

#[cfg(test)]
mod tests;

fn snapshot_plane(plane: &Value) -> Mapping<(Value, Option<String>)> {
    if plane.get("sketchMatrix").is_some() {
        return super::planes::sketch_plane(plane).map(|plane| (plane, None));
    }
    let mut omitted = Vec::new();
    let mut triple = |key: &str, factor: f64| -> Mapping<[f64; 3]> {
        let row = plane
            .get(key)
            .ok_or_else(|| format!("snapshot plane {key} is missing"))?;
        if row.is_object() && ["x", "y", "z"].iter().any(|axis| row.get(axis).is_none()) {
            omitted.push(key.to_owned());
        }
        vector(row, factor)
    };
    let origin = point(triple("origin", 1.0)?);
    let normal = point(unit(triple("normal", 1.0)?)?);
    let x = point(unit(triple("x", 1.0)?)?);
    let reason = (!omitted.is_empty()).then(|| {
        format!(
            "snapshot plane {} does not state three coordinates",
            omitted.join(", ")
        )
    });
    Ok((json!({"origin": origin, "normal": normal, "x": x}), reason))
}
