// SPDX-License-Identifier: Apache-2.0
//! The references that a construction plane selects, with their stored geometry in the state
//! before the feature, in millimetres.

use cadmpeg_ir::design::ids::{SketchEntityId, SketchId};
use cadmpeg_ir::design::selection::PrincipalEntity;
use serde_json::Value;

use crate::reader::history::History;
use crate::reader::refusal::Reading;
use crate::reader::sketch::{self, SketchFrame, SolvedGeometry, SolvedSketch};
use crate::reader::{features, id, query, rows, topology, Mapping};

/// What one selected reference names.
#[derive(Debug, Clone, PartialEq)]
pub(in crate::reader) enum Target {
    /// A default plane or the model origin.
    Principal(PrincipalEntity),
    /// An earlier construction-plane feature, by its identity.
    Datum(String),
    /// A point, a curve end or a curve of an earlier sketch.
    Sketch {
        sketch: SketchId,
        entity: Option<SketchEntityId>,
        native: String,
    },
    /// An entity of a body, by its deterministic id.
    Stored(String),
}

#[derive(Debug, Clone, PartialEq)]
pub(super) enum Geometry {
    Plane {
        origin: [f64; 3],
        normal: [f64; 3],
        /// The in-plane axis, which a face does not store.
        x_axis: Option<[f64; 3]>,
    },
    Line {
        origin: [f64; 3],
        direction: [f64; 3],
    },
    /// The end points of a curve, each with the tangent there.
    Curve {
        ends: Vec<([f64; 3], [f64; 3])>,
    },
    Point([f64; 3]),
}

#[derive(Debug, Clone, PartialEq)]
pub(in crate::reader) struct Reference {
    pub(in crate::reader) target: Target,
    /// `plane`, `line`, `curve` or `point`.
    pub(in crate::reader) kind: &'static str,
    pub(super) geometry: Mapping<Geometry>,
}

/// The references of the construction plane `feature`, in source order.
pub(super) fn read(
    feature: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
    history: &History,
) -> Reading<Vec<Reference>> {
    let state = std::cell::OnceCell::new();
    let mut references = Vec::new();
    for query in features::queries(feature, "entities")? {
        if sketch::names_origin(query) {
            references.push(Reference {
                target: Target::Principal(PrincipalEntity::Origin),
                kind: "point",
                geometry: Ok(Geometry::Point([0.0; 3])),
            });
            continue;
        }
        if let Some(reference) = plane(query, inputs, history)? {
            references.push(reference);
            continue;
        }
        let leaves = query::resolved_leaves(query).unwrap_or_default();
        if let [leaf] = leaves.as_slice() {
            if let Some(reference) = in_sketch(leaf, &inputs.sketches.borrow()) {
                references.push(reference);
                continue;
            }
        }
        let ids = rows(query, "deterministicIds")
            .ok()
            .filter(|ids| !ids.is_empty())
            .ok_or("a query of entities states no deterministic id")?;
        let state = state
            .get_or_init(|| inputs.load(ordinal, feature))
            .as_ref()
            .map_err(Clone::clone);
        for native in ids {
            let native = native
                .as_str()
                .ok_or("a deterministic id of entities is not a string")?;
            references.push(stored(native, state.clone(), named_kind(&leaves, feature))?);
        }
    }
    Ok(references)
}

/// The frame of the default plane `name`, and the principal plane that it is.
fn principal(name: &str) -> Option<(PrincipalEntity, SketchFrame)> {
    let (entity, normal, u_axis) = match name {
        "Top" => (PrincipalEntity::XyPlane, [0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        "Front" => (PrincipalEntity::XzPlane, [0.0, -1.0, 0.0], [1.0, 0.0, 0.0]),
        "Right" => (PrincipalEntity::YzPlane, [1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        _ => return None,
    };
    Some((
        entity,
        SketchFrame {
            origin: [0.0; 3],
            normal,
            u_axis,
        },
    ))
}

/// The default plane or construction-plane feature that `query` names.
fn plane(
    query: &Value,
    inputs: &topology::Inputs<'_>,
    history: &History,
) -> Reading<Option<Reference>> {
    let Some(name) = sketch::named_plane(query) else {
        return Ok(None);
    };
    let geometry = |frame: SketchFrame| Geometry::Plane {
        origin: frame.origin,
        normal: frame.normal,
        x_axis: Some(frame.u_axis),
    };
    if let Some((entity, frame)) = principal(&name) {
        return Ok(Some(Reference {
            target: Target::Principal(entity),
            kind: "plane",
            geometry: Ok(geometry(frame)),
        }));
    }
    if inputs
        .feature_record(&name)
        .and_then(|(_, record)| record.get("featureType"))
        .and_then(Value::as_str)
        != Some("cPlane")
    {
        return Ok(None);
    }
    let feature = id("feature", &name);
    if !history.features.contains_key(&feature) {
        return Err("a selected construction plane is not an earlier feature".into());
    }
    Ok(Some(Reference {
        target: Target::Datum(feature),
        kind: "plane",
        geometry: history.plane(&name).map(geometry),
    }))
}

/// The sketch point, curve end or curve that a query leaf names.
fn in_sketch(leaf: &Value, sketches: &[SolvedSketch]) -> Option<Reference> {
    let text = |key: &str| leaf.get(key).and_then(Value::as_str);
    if text("queryType") != Some("SKETCH_ENTITY") {
        return None;
    }
    if text("entityType") == Some("VERTEX") {
        let vertex = features::sketch_vertex_leaf(leaf, sketches).ok()?;
        let solved = sketches.iter().find(|solved| solved.id == vertex.sketch)?;
        let position = match &vertex.point {
            Some(point) => solved.entity(point.as_str())?.geometry.at("position"),
            None => curve_end(solved, &vertex.native),
        };
        return Some(Reference {
            target: Target::Sketch {
                sketch: vertex.sketch,
                entity: vertex.point,
                native: vertex.native,
            },
            kind: "point",
            geometry: position
                .map(|position| Geometry::Point(placed(solved.frame, position.u, position.v))),
        });
    }
    if text("entityType") != Some("EDGE") {
        return None;
    }
    let [operation] = rows(leaf, "operationId").ok()? else {
        return None;
    };
    let operation = operation.as_str()?.strip_suffix(".wireOp")?;
    let native = text("sketchEntityId")?;
    let sketch_id = id("sketch", operation);
    let solved = sketches
        .iter()
        .find(|solved| solved.id.as_str() == sketch_id)?;
    let entity = solved.entity(&id("entity", &format!("{operation}/{native}")))?;
    let (kind, geometry) = curve(solved.frame, &entity.geometry);
    Some(Reference {
        target: Target::Sketch {
            sketch: solved.id.clone(),
            entity: Some(entity.id.clone()),
            native: native.to_owned(),
        },
        kind,
        geometry,
    })
}

/// The position of the curve end that `native` names in its sketch.
fn curve_end(solved: &SolvedSketch, native: &str) -> Mapping<cadmpeg_ir::math::Point2> {
    solved
        .entities
        .iter()
        .find_map(|entity| {
            let at = entity.endpoint_refs.iter().position(|end| end == native)?;
            Some(match &entity.geometry {
                SolvedGeometry::Arc { .. } => entity.geometry.arc_end(at == 0),
                _ => entity.geometry.at(if at == 0 { "start" } else { "end" }),
            })
        })
        .unwrap_or_else(|| Err("the selected sketch curve end is missing".into()))
}

fn curve(frame: SketchFrame, geometry: &SolvedGeometry) -> (&'static str, Mapping<Geometry>) {
    match geometry {
        SolvedGeometry::Line { start, end } => {
            let origin = placed(frame, start.u, start.v);
            let line = topology::unit(topology::sub(placed(frame, end.u, end.v), origin))
                .map(|direction| Geometry::Line { origin, direction });
            ("line", line)
        }
        SolvedGeometry::Arc {
            start_angle,
            end_angle,
            ..
        } => {
            let end = |angle: f64, start: bool| -> Mapping<([f64; 3], [f64; 3])> {
                let at = geometry.arc_end(start)?;
                let ahead = placed(frame, at.u - angle.sin(), at.v + angle.cos());
                let at = placed(frame, at.u, at.v);
                Ok((at, topology::unit(topology::sub(ahead, at))?))
            };
            let ends = end(*start_angle, true)
                .and_then(|first| Ok(vec![first, end(*end_angle, false)?]))
                .map(|ends| Geometry::Curve { ends });
            ("curve", ends)
        }
        _ => (
            "curve",
            Err("the selected sketch curve states no end tangent".into()),
        ),
    }
}

/// The model-space position of the sketch coordinates `u` and `v`.
fn placed(frame: SketchFrame, u: f64, v: f64) -> [f64; 3] {
    let v_axis = topology::cross(frame.normal, frame.u_axis);
    std::array::from_fn(|i| frame.origin[i] + u * frame.u_axis[i] + v * v_axis[i])
}

/// The operand kind that the query itself states, where the stored state does not list the
/// entity. A `LINE_POINT` plane admits an edge only as its line.
fn named_kind(leaves: &[Value], feature: &Value) -> Option<&'static str> {
    let mut kinds = leaves
        .iter()
        .map(|leaf| leaf.get("entityType").and_then(Value::as_str));
    let first = kinds.next()??;
    if kinds.any(|kind| kind != Some(first)) {
        return None;
    }
    match first {
        "FACE" => Some("plane"),
        "VERTEX" => Some("point"),
        "EDGE" if features::value(feature, "cplaneType") == Some("LINE_POINT") => Some("line"),
        "EDGE" => Some("curve"),
        _ => None,
    }
}

/// The entity `native` of the stored state, or of the kind `named` where the state does not
/// list it.
fn stored(
    native: &str,
    state: Result<&topology::State, String>,
    named: Option<&'static str>,
) -> Reading<Reference> {
    let listed = state
        .as_ref()
        .ok()
        .and_then(|state| Some((*state, state.plane_operand(native)?)));
    let (kind, geometry) = match (listed, named) {
        (Some((state, kind)), _) => (kind, geometry(state, native, kind)),
        (None, Some(kind)) => (
            kind,
            Err(match state {
                Ok(state) if state.lists_face(native) => {
                    return Err("a selected face is not planar".into())
                }
                Ok(_) => "a selected entity is absent from the state before the feature".to_owned(),
                Err(reason) => reason,
            }),
        ),
        (None, None) => return Err("the selected entity kind is unresolved".into()),
    };
    Ok(Reference {
        target: Target::Stored(native.to_owned()),
        kind,
        geometry,
    })
}

fn geometry(state: &topology::State, native: &str, kind: &str) -> Mapping<Geometry> {
    match kind {
        "plane" => {
            let frame = state.face_frame(native)?;
            // A stored orientation of `false` reverses the surface normal (ONSHAPE-040).
            let outward = if state.face_sense(native) == Some(false) {
                -1.0
            } else {
                1.0
            };
            Ok(Geometry::Plane {
                origin: topology::vector(&frame["origin"], 1.0)?,
                normal: topology::vector(&frame["normal"], outward)?,
                x_axis: None,
            })
        }
        "line" => {
            let (origin, direction) = state.edge_line(native)?;
            Ok(Geometry::Line { origin, direction })
        }
        "curve" => Ok(Geometry::Curve {
            ends: state.edge_ends(native)?,
        }),
        _ => state.vertex_point(native).map(Geometry::Point),
    }
}
