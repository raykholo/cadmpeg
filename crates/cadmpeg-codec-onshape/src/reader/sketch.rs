// SPDX-License-Identifier: Apache-2.0
const SPLINE_DOMAIN_TOLERANCE: f64 = 1e-9;
const EPS_FRAME_X_IN_PLANE: f64 = 64.0 * f64::EPSILON;
const EPS_FRAME_ROUNDOFF: f64 = 64.0 * f64::EPSILON;
use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_core::json;
use cadmpeg_ir::design::ids::{SketchConstraintId, SketchEntityId};
use cadmpeg_ir::design::ops::sketch::EllipseAxes;
use cadmpeg_ir::math::Point2;
use serde_json::Value;

use super::expression::Dimension;
use super::history::{History, Staged};
use super::operation::Operation;
use super::parameter::{self as quantities, Kind, Parameter, Row};
use super::refusal::{Reading, Refusal};
use super::Report;
use super::{
    coordinate,
    features::{parameter, quantity, queries},
    id, number, optional_rows, query as compressed, rows, text, topology, Mapping,
};

mod face;
mod offset;
mod outside;
mod pattern;
mod record;
mod round;
pub(in crate::reader) use face::FaceEdge;
use outside::{Outside, Trace};
pub(in crate::reader) use record::{
    find, find_entity, mint_entity, spline, External, Located, Locus, LocusKind, Operand,
    PatternLayout, Reference, Relation, SketchFrame, SolvedEntity, SolvedGeometry, SolvedRelation,
    SolvedSketch,
};
const ORIGIN_ID: &str = "IB";
pub(super) fn frame(
    feature: &Value,
    face: &dyn Fn(&str) -> Reading<Value>,
    datum: &dyn Fn(&str) -> Reading<Value>,
) -> Reading<Value> {
    let [query] = queries(feature, "sketchPlane")? else {
        return Err(Refusal::form(
            "multiple sketch planes are not supported yet",
        ));
    };
    if query.get("deterministicIds").is_some() {
        for native in rows(query, "deterministicIds")? {
            if !native.is_string() {
                return Err("a sketch face id is not a string".into());
            }
        }
    }
    let deterministic = query
        .get("deterministicIds")
        .and_then(Value::as_array)
        .filter(|ids| !ids.is_empty());
    let face_frame = || -> Reading<Value> {
        let [native] = deterministic.map(Vec::as_slice).unwrap_or_default() else {
            return Err(Refusal::form(
                "a sketch on more than one face is not supported yet",
            ));
        };
        let support = face(native.as_str().ok_or("a sketch face id is not a string")?)?;
        // Without a stored plane object the face closure returns the frame admitted from
        // the sketch's `sketchMatrix` row, complete with its in-plane axis.
        if feature.get("plane").is_none() && support.get("u_axis").is_some() {
            return Ok(support);
        }
        Ok(attachment_frame(feature, &support)?)
    };
    let plane = if query
        .get("queryString")
        .and_then(Value::as_str)
        .is_some_and(|s| s.contains("qCompressed("))
        || compressed::is_plain_dummy(query)
    {
        let resolved = compressed::resolved(query)?;
        if resolved.get("queryType").and_then(Value::as_str) == Some("CAP_FACE") {
            if text(&resolved, "entityType")? != "FACE"
                || text(&resolved, "historyType")? != "CREATION"
            {
                return Err("the cap attachment query has no stored face creation".into());
            }
            super::boolean_field(&resolved, "isStart")?;
            return if deterministic.is_some() {
                face_frame()
            } else {
                Ok(stored_frame(feature)?)
            };
        }
        if resolved.get("queryType").and_then(Value::as_str) != Some("DUMMY") {
            if resolved.get("entityType").and_then(Value::as_str) != Some("FACE") {
                return Err("the sketch plane query does not select a face".into());
            }
            return face_frame();
        }
        let [operation] = rows(&resolved, "operationId")? else {
            return Err("the sketch plane has multiple source operations".into());
        };
        if resolved.get("entityType").and_then(Value::as_str) != Some("FACE")
            || resolved.get("historyType").and_then(Value::as_str) != Some("CREATION")
            || resolved.get("queryType").and_then(Value::as_str) != Some("DUMMY")
            || resolved.get("disambiguationData").is_some()
        {
            return Err("this sketch-plane query has no resolved in-plane frame".into());
        }
        operation
            .as_str()
            .and_then(|s| s.strip_suffix(".planeOp"))
            .ok_or("this sketch plane has no resolved in-plane frame")?
            .to_owned()
    } else if let Some(feature_id) = query
        .get("featureId")
        .and_then(Value::as_str)
        .filter(|native| deterministic.is_none() || datum(native).is_ok())
    {
        feature_id.to_owned()
    } else if let Some(plane) = query
        .get("queryString")
        .and_then(Value::as_str)
        .and_then(dummy_plane_operation)
    {
        plane
    } else if deterministic.is_some() {
        return face_frame();
    } else {
        let source_query = text(query, "queryString")?;
        let query_string = source_query
            .chars()
            .filter(|c| !c.is_whitespace())
            .collect::<String>();
        ["Top", "Front", "Right"]
            .into_iter()
            .find(|name| {
                source_query.contains(&format!("\"{name}\""))
                    && query_string.trim_end_matches(';')
                        == format!("qCreatedBy(makeId(\"{name}\"),EntityType.FACE)")
            })
            .ok_or_else(|| Refusal::form("the sketch plane query is not supported yet"))?
            .to_owned()
    };
    let (normal, u_axis) = match plane.as_str() {
        "Top" => ([0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        "Front" => ([0.0, -1.0, 0.0], [1.0, 0.0, 0.0]),
        "Right" => ([1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        _ => {
            let support = datum(&plane)?;
            return if feature.get("plane").is_some() {
                Ok(attachment_frame(feature, &support)?)
            } else {
                Ok(support)
            };
        }
    };
    let support = json!({"origin": topology::point([0.0; 3]), "normal": topology::point(normal), "u_axis": topology::point(u_axis)});
    if feature.get("plane").is_some() {
        Ok(attachment_frame(feature, &support)?)
    } else {
        Ok(support)
    }
}

/// The default plane that a plain `qCreatedBy(makeId(name),EntityType.FACE)` query names.
pub(super) fn created_default_plane(query: &Value) -> Option<&'static str> {
    let producer = created_by(query, "FACE")?;
    ["Top", "Front", "Right"]
        .into_iter()
        .find(|name| *name == producer)
}

pub(super) fn created_by(query: &Value, entity: &str) -> Option<String> {
    // Spaces inside the quoted feature id belong to it.
    let mut quoted = false;
    let compact: String = query
        .get("queryString")?
        .as_str()?
        .chars()
        .filter(|&c| {
            quoted ^= c == '"';
            quoted || !c.is_whitespace()
        })
        .collect();
    let native = compact
        .trim_end_matches(';')
        .trim_start_matches("query=")
        .strip_prefix("qCreatedBy(makeId(\"")?
        .strip_suffix(&format!("\"),EntityType.{entity})"))?;
    (!native.is_empty() && !native.contains('"')).then(|| native.to_owned())
}

/// The plane feature named by `dummyQuery(id+"<feature>.planeOp",EntityType.FACE)`.
pub(super) fn dummy_plane_operation(query: &str) -> Option<String> {
    let compact = query
        .chars()
        .filter(|c| !c.is_whitespace())
        .collect::<String>();
    let body = compact
        .trim_end_matches(';')
        .strip_prefix("query=")
        .unwrap_or(&compact)
        .strip_prefix("dummyQuery(id+\"")?
        .strip_suffix("\",EntityType.FACE)")?;
    let feature = body.strip_suffix(".planeOp")?;
    (!feature.is_empty() && !feature.contains('"')).then(|| feature.to_owned())
}

/// The plane feature that a sketch's `sketchPlane` query names, when it names one.
pub(super) fn plane_feature(sketch: &Value) -> Option<String> {
    let [query] = queries(sketch, "sketchPlane").ok()? else {
        return None;
    };
    named_plane(query)
}

/// The feature that a plane `query` names, when it names one.
pub(super) fn named_plane(query: &Value) -> Option<String> {
    let text = query.get("queryString").and_then(Value::as_str);
    if text.is_some_and(|s| s.contains("qCompressed(")) {
        let resolved = compressed::resolved(query).ok()?;
        let [operation] = rows(&resolved, "operationId").ok()? else {
            return None;
        };
        return operation
            .as_str()?
            .strip_suffix(".planeOp")
            .map(str::to_owned);
    }
    query
        .get("featureId")
        .and_then(Value::as_str)
        .map(str::to_owned)
        .or_else(|| text.and_then(dummy_plane_operation))
        .or_else(|| created_by(query, "FACE"))
}

pub(super) fn stored_attachment(plane: &Value) -> Mapping<Value> {
    stored_frame(&json!({"plane": plane}))
}

pub(super) fn built_in_frame(feature: &Value) -> bool {
    let Ok([query]) = queries(feature, "sketchPlane") else {
        return false;
    };
    if query
        .get("queryString")
        .and_then(Value::as_str)
        .is_some_and(|text| text.contains("qCompressed("))
        && !compressed::resolved(query)
            .is_ok_and(|query| query.get("queryType").and_then(Value::as_str) == Some("DUMMY"))
    {
        return false;
    }
    frame(feature, &|_| Err("historical face".into()), &|_| {
        Err("created plane".into())
    })
    .is_ok()
}

fn stored_frame(feature: &Value) -> Mapping<Value> {
    let plane = feature
        .get("plane")
        .ok_or("the stored plane and x axis leave the sketch attachment translation and rotation unresolved")?;
    let origin = topology::vector(
        plane
            .get("origin")
            .ok_or("the sketch attachment origin is missing")?,
        1000.0,
    )?;
    let normal = topology::unit(topology::vector(
        plane
            .get("normal")
            .ok_or("the sketch attachment normal is missing")?,
        1.0,
    )?)?;
    let x = topology::unit(topology::vector(
        plane
            .get("x")
            .ok_or("the sketch attachment stored x axis is missing")?,
        1.0,
    )?)?;
    let dot: f64 = x.into_iter().zip(normal).map(|(a, b)| a * b).sum();
    if dot.abs() > EPS_FRAME_X_IN_PLANE {
        return Err("the stored sketch x axis is not in its plane".into());
    }
    Ok(
        json!({"origin":topology::point(origin),"normal":topology::point(normal),"u_axis":topology::point(x)}),
    )
}

fn attachment_frame(feature: &Value, support: &Value) -> Mapping<Value> {
    let frame = stored_frame(feature)?;
    let read = |row: &Value, key| {
        topology::vector(row.get(key).ok_or("attachment datum is missing")?, 1.0)
    };
    let origin = read(&frame, "origin")?;
    let normal = read(&frame, "normal")?;
    let support_origin = read(support, "origin")?;
    let support_normal = read(support, "normal")?;
    let dot = |a: [f64; 3], b: [f64; 3]| a.into_iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    let scale = origin
        .into_iter()
        .chain(support_origin)
        .map(f64::abs)
        .fold(1.0_f64, f64::max);
    let roundoff = EPS_FRAME_ROUNDOFF;
    if (dot(normal, support_normal).abs() - 1.0).abs() > roundoff
        || dot(topology::sub(origin, support_origin), support_normal).abs() > roundoff * scale
    {
        return Err("the stored sketch attachment frame contradicts its planar face".into());
    }
    Ok(frame)
}

fn point(u: f64, v: f64) -> Point2 {
    Point2 { u, v }
}

fn text_field<'a>(entity: &'a Value, key: &str) -> Mapping<&'a str> {
    if entity.get(key).is_some() {
        return text(entity, key);
    }
    text(parameter(entity, key)?, "value")
}

/// Whether the design text of `entity` states its parameter row `row`. A false
/// mirror flag leaves the text as it is.
pub(super) fn text_stated(entity: &Value, row: &Value) -> bool {
    match row["parameterId"].as_str() {
        Some(key @ ("text" | "fontName")) => entity
            .get(key)
            .is_none_or(|direct| row.get("value") == Some(direct)),
        Some("mirrorHorizontal" | "mirrorVertical") => row["value"] == Value::Bool(false),
        _ => false,
    }
}

/// Whether the design text of `entity` states all of its controls.
fn text_controls_stated(entity: &Value) -> bool {
    let rows = match optional_rows(entity, "parameters") {
        Ok(rows) => rows.iter().all(|row| text_stated(entity, row)),
        Err(_) => entity["parameters"].is_null(),
    };
    let unmirrored = ["mirrorHorizontal", "mirrorVertical"].iter().all(|key| {
        entity
            .get(key)
            .is_none_or(|value| value == &Value::Bool(false))
    });
    let boxes = &entity["controlBoxIds"];
    rows && unmirrored && (boxes.is_null() || boxes.as_array().is_some_and(Vec::is_empty))
}

pub(super) fn geometry(entity: &Value) -> Mapping<SolvedGeometry> {
    if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchPoint-158") {
        return Ok(SolvedGeometry::Point {
            position: point(
                coordinate(entity, "x")? * 1000.0,
                coordinate(entity, "y")? * 1000.0,
            ),
        });
    }
    if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchTextEntity-1761") {
        use cadmpeg_core::text::NonBlankString;
        use cadmpeg_ir::design::dimension::Dimension;
        use cadmpeg_ir::design::ops::sketch::TextContent;
        use cadmpeg_ir::scalar::{Angle, Length};
        let content =
            NonBlankString::new(text_field(entity, "text")?).ok_or("the sketch text is blank")?;
        let font = (entity.get("fontName").is_some() || parameter(entity, "fontName").is_ok())
            .then(|| {
                NonBlankString::new(text_field(entity, "fontName")?)
                    .ok_or_else(|| "the sketch font is blank".to_owned())
            })
            .transpose()?;
        let height = entity
            .get("ascent")
            .map(|_| {
                Length::new(number(entity, "ascent")? * 1000.0)
                    .map(Dimension::Literal)
                    .ok_or_else(|| "the sketch text height is invalid".to_owned())
            })
            .transpose()?;
        let angle = if entity.get("baselineDirectionX").is_some()
            || entity.get("baselineDirectionY").is_some()
        {
            let x = coordinate(entity, "baselineDirectionX")?;
            let y = coordinate(entity, "baselineDirectionY")?;
            if x == 0.0 && y == 0.0 {
                return Err("the sketch text baseline has no direction".into());
            }
            Some(Dimension::Literal(
                Angle::new(y.atan2(x)).ok_or("the sketch text angle is invalid")?,
            ))
        } else {
            None
        };
        return Ok(SolvedGeometry::Text {
            controls_stated: text_controls_stated(entity),
            anchor: point(
                coordinate(entity, "baselineStartX")? * 1000.0,
                coordinate(entity, "baselineStartY")? * 1000.0,
            ),
            content: TextContent {
                content,
                font,
                height,
                angle,
                width_factor: None,
                horizontal: None,
                vertical: None,
                horizontal_box: None,
                vertical_box: None,
                tracking: None,
                oblique: None,
                filled: None,
            },
        });
    }
    let geometry = entity
        .get("geometry")
        .ok_or("a sketch entity has no solved geometry")?;
    match text(geometry, "btType")? {
        "BTCurveGeometryLine-117" => {
            if entity.get("btType").and_then(Value::as_str) != Some("BTMSketchCurveSegment-155") {
                return Err("unbounded sketch lines are not supported yet".into());
            }
            let x = coordinate(geometry, "pntX")?;
            let y = coordinate(geometry, "pntY")?;
            let dx = coordinate(geometry, "dirX")?;
            let dy = coordinate(geometry, "dirY")?;
            let start = coordinate(entity, "startParam")?;
            let end = coordinate(entity, "endParam")?;
            Ok(SolvedGeometry::Line {
                start: point((x + start * dx) * 1000.0, (y + start * dy) * 1000.0),
                end: point((x + end * dx) * 1000.0, (y + end * dy) * 1000.0),
            })
        }
        "BTCurveGeometryCircle-115" => {
            let center = point(
                coordinate(geometry, "xCenter")? * 1000.0,
                coordinate(geometry, "yCenter")? * 1000.0,
            );
            let radius = number(geometry, "radius")? * 1000.0;
            if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchCurve-4") {
                return Ok(SolvedGeometry::Circle { center, radius });
            }
            let direction = coordinate(geometry, "yDir")?.atan2(coordinate(geometry, "xDir")?);
            let sign = if super::boolean_field(geometry, "clockwise")? {
                -1.0
            } else {
                1.0
            };
            let a = direction + sign * coordinate(entity, "startParam")?;
            let b = direction + sign * coordinate(entity, "endParam")?;
            let (a, b) = if sign < 0.0 { (b, a) } else { (a, b) };
            Ok(SolvedGeometry::Arc {
                center,
                radius,
                start_angle: a,
                end_angle: b,
            })
        }
        "BTCurveGeometryEllipse-1189" => {
            let x = coordinate(geometry, "xDir")?;
            let y = coordinate(geometry, "yDir")?;
            if x == 0.0 && y == 0.0 {
                return Err("the ellipse axis has no resolved direction".into());
            }
            let mut bounds = None;
            if entity.get("btType").and_then(Value::as_str) != Some("BTMSketchCurve-4") {
                if entity.get("btType").and_then(Value::as_str) != Some("BTMSketchCurveSegment-155")
                {
                    return Err("this elliptical sketch curve is not supported yet".into());
                }
                let start = coordinate(entity, "startParam")?;
                let end = coordinate(entity, "endParam")?;
                let (start, end) = if super::boolean_field(geometry, "clockwise")? {
                    (-end, -start)
                } else {
                    (start, end)
                };
                if end <= start || end - start > std::f64::consts::TAU {
                    return Err(
                        "the elliptical arc must span a positive interval of at most one turn"
                            .into(),
                    );
                }
                bounds = Some([start, end]);
            }
            let axes = EllipseAxes {
                angle: y.atan2(x),
                radii: [
                    number(geometry, "radius")? * 1000.0,
                    number(geometry, "minorRadius")? * 1000.0,
                ],
                range: bounds,
            }
            .major_first();
            Ok(SolvedGeometry::Ellipse {
                center: point(
                    coordinate(geometry, "xCenter")? * 1000.0,
                    coordinate(geometry, "yCenter")? * 1000.0,
                ),
                major_angle: axes.angle,
                major_radius: axes.radii[0],
                minor_radius: axes.radii[1],
                bounds: axes.range,
            })
        }
        "BTCurveGeometrySpline-118" | "BTCurveGeometryControlPointSpline-2197" => {
            let knots = rows(geometry, "knots")?;
            match entity.get("btType").and_then(Value::as_str) {
                Some("BTMSketchCurve-4") => {}
                Some("BTMSketchCurveSegment-155") => {
                    let first = knots.first().and_then(Value::as_f64);
                    let last = knots.last().and_then(Value::as_f64);
                    let (Some(first), Some(last)) = (first, last) else {
                        return Err("spline knots are missing".into());
                    };
                    let tolerance = SPLINE_DOMAIN_TOLERANCE * (last - first).abs().max(1.0);
                    if (coordinate(entity, "startParam")? - first).abs() > tolerance
                        || (coordinate(entity, "endParam")? - last).abs() > tolerance
                    {
                        return Err("trimmed sketch splines are not supported yet".into());
                    }
                }
                _ => return Err("trimmed sketch splines are not supported yet".into()),
            }
            if super::boolean_field(geometry, "isRational")?
                || super::boolean_field(geometry, "isPeriodic")?
                || geometry.get("dimension").and_then(Value::as_u64) != Some(2)
            {
                return Err(
                    "rational, periodic, or non-planar sketch splines are not supported yet".into(),
                );
            }
            let controls = rows(geometry, "controlPoints")?;
            if controls.len() % 2 != 0
                || geometry.get("controlPointCount").and_then(Value::as_u64)
                    != Some(cadmpeg_core::decode::u64_from_index(controls.len() / 2))
            {
                return Err("spline control point count does not match its coordinates".into());
            }
            let mut points = Vec::new();
            for [u, v] in controls.as_chunks::<2>().0 {
                points.push(point(
                    u.as_f64().ok_or("spline coordinate is missing")? * 1000.0,
                    v.as_f64().ok_or("spline coordinate is missing")? * 1000.0,
                ));
            }
            Ok(SolvedGeometry::Nurbs {
                degree: geometry.get("degree").cloned().unwrap_or(Value::Null),
                knots: knots.to_vec(),
                points,
            })
        }
        other => Err(format!("{other} sketch geometry is not supported yet")),
    }
}

pub(super) fn map(
    feature: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
    history: &History,
    staged: &mut Staged,
    report: &mut Report,
) -> Reading<Operation> {
    if feature.get("btType").and_then(Value::as_str) != Some("BTMSketch-151") {
        return Err("only planar sketches are supported yet".into());
    }
    let mut normalized = feature.clone();
    if let [query] = queries(feature, "sketchPlane")? {
        if let Some(producer) = created_by(query, "FACE") {
            if !matches!(producer.as_str(), "Top" | "Front" | "Right") {
                let (position, source) = inputs
                    .feature_record(&producer)
                    .ok_or("the sketch plane query names an unknown feature")?;
                if position >= ordinal || super::suppression(source)? {
                    return Err("the created-by plane is later or suppressed".into());
                }
            }
            let replacement = if matches!(producer.as_str(), "Top" | "Front" | "Right")
                || history.plane(&producer).is_ok()
            {
                json!({"featureId": producer})
            } else {
                let state = inputs.load(ordinal, feature)?;
                let face = inputs.unique_created(
                    &state,
                    ordinal,
                    &producer,
                    topology::OperandKind::Face,
                )?;
                json!({"deterministicIds": [face]})
            };
            for parameter in normalized
                .get_mut("parameters")
                .and_then(Value::as_array_mut)
                .ok_or("sketch parameters are missing")?
            {
                if parameter.get("parameterId").and_then(Value::as_str) == Some("sketchPlane") {
                    parameter["queries"] = json!([replacement]);
                }
            }
        }
    }
    let feature = &normalized;
    let native = text(feature, "featureId")?;
    let sketch_id = record::mint_sketch(native)?;
    let created_plane = std::cell::Cell::new(false);
    let imprinted = matches!(
        super::features::enabled(feature, "disableImprinting"),
        Ok(false)
    );
    let face_edges = std::cell::RefCell::new(Ok(Vec::new()));
    let mut plane = frame(
        feature,
        &|face| {
            let state = inputs.load(ordinal, feature)?;
            let support = state.face_frame(face)?;
            if imprinted {
                *face_edges.borrow_mut() = state.face_edges(face);
            }
            if feature.get("plane").is_some() {
                return Ok(support);
            }
            let Some(stored) = inputs.sketch_plane(native)? else {
                return Ok(support);
            };
            Ok(attachment_frame(&json!({"plane":stored}), &support)?)
        },
        &|native| {
            let frame = history.plane(native)?;
            created_plane.set(true);
            Ok(frame.json())
        },
    )?;
    if feature.get("plane").is_none() && created_plane.get() {
        let attachment = inputs.sketch_plane(native).and_then(|stored| {
            let stored = stored.ok_or("the sketch attachment matrix is missing")?;
            attachment_frame(&json!({"plane":stored}), &plane)
        });
        match attachment {
            Ok(stored) => plane = stored,
            Err(reason) => report.push_coded(
                native,
                crate::loss::OnshapeLossCode::SketchPlaneAssumed,
                format!("{reason}; assumed the support plane's in-plane frame"),
            ),
        }
    }
    let frame = SketchFrame::from_json(&plane)?;
    frame.value()?;
    let mut loci = BTreeMap::new();
    let mut entities = Vec::new();
    let mut clockwise_curves = BTreeSet::new();
    // A curve that stores no id for a point is named by its own id with
    // `.start`, `.end`, or `.center`. A stored id of that spelling wins.
    let mut unnamed_points = Vec::new();
    for entity in rows(feature, "entities")? {
        let native_entity = text(entity, "entityId")?;
        let entity_id = record::mint_entity(native, native_entity)?;
        if loci
            .insert(
                native_entity.to_owned(),
                Locus {
                    kind: LocusKind::Entity,
                    entity: entity_id.clone(),
                },
            )
            .is_some()
        {
            return Err("sketch entity ids repeat".into());
        }
        let clockwise =
            super::boolean_field(entity.get("geometry").unwrap_or(&Value::Null), "clockwise")?;
        let stored = |key: &str| {
            entity
                .get(key)
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
        };
        // A clockwise arc runs counterclockwise from Onshape's end point.
        let endpoint_refs = match (stored("startPointId"), stored("endPointId")) {
            (Some(start), Some(end)) if clockwise => vec![end.to_owned(), start.to_owned()],
            (Some(start), Some(end)) => vec![start.to_owned(), end.to_owned()],
            _ => Vec::new(),
        };
        let (start_kind, end_kind) = if clockwise {
            (LocusKind::End, LocusKind::Start)
        } else {
            (LocusKind::Start, LocusKind::End)
        };
        for (key, kind) in [
            ("startPointId", start_kind),
            ("endPointId", end_kind),
            ("centerId", LocusKind::Center),
        ] {
            if let Some(endpoint) = entity
                .get(key)
                .and_then(Value::as_str)
                .filter(|s| !s.is_empty())
            {
                if loci
                    .insert(
                        endpoint.to_owned(),
                        Locus {
                            kind,
                            entity: entity_id.clone(),
                        },
                    )
                    .is_some()
                {
                    return Err("sketch endpoint ids repeat".into());
                }
            }
        }
        let geometry = match geometry(entity) {
            Ok(geometry) => match geometry.admit() {
                Ok(()) => geometry,
                Err(reason) => {
                    report.push_coded(
                        native,
                        crate::loss::OnshapeLossCode::SketchGeometryNotSupported,
                        reason.clone(),
                    );
                    record::native_geometry(&reason)
                }
            },
            Err(reason) => {
                report.push_coded(
                    native,
                    crate::loss::OnshapeLossCode::SketchGeometryNotSupported,
                    reason.clone(),
                );
                record::native_geometry(&reason)
            }
        };
        let has_ends = matches!(
            geometry,
            SolvedGeometry::Line { .. } | SolvedGeometry::Arc { .. }
        );
        let has_center = matches!(
            geometry,
            SolvedGeometry::Circle { .. }
                | SolvedGeometry::Arc { .. }
                | SolvedGeometry::Ellipse { .. }
        );
        for (key, suffix, kind, applies) in [
            ("startPointId", "start", start_kind, has_ends),
            ("endPointId", "end", end_kind, has_ends),
            ("centerId", "center", LocusKind::Center, has_center),
        ] {
            if applies && stored(key).is_none() {
                unnamed_points.push((
                    format!("{native_entity}.{suffix}"),
                    Locus {
                        kind,
                        entity: entity_id.clone(),
                    },
                ));
            }
        }
        if matches!(geometry, SolvedGeometry::Text { .. }) {
            report.push_coded(native, crate::loss::OnshapeLossCode::SketchTextAssumed,
                "sketch text uses metres for ascent, ascent as cap height, the baseline vector as the text direction, and fontName as the font");
        }
        if matches!(geometry, SolvedGeometry::Text { .. })
            && optional_rows(feature, "constraints")?
                .iter()
                .any(|constraint| {
                    optional_rows(constraint, "parameters").is_ok_and(|parameters| {
                        parameters.iter().any(|parameter| {
                            parameter.get("value").and_then(Value::as_str)
                                == Some(format!("{native_entity}.sketch_text.baseline").as_str())
                        })
                    })
                })
        {
            let x = coordinate(entity, "baselineStartX")?;
            let y = coordinate(entity, "baselineStartY")?;
            let dx = coordinate(entity, "baselineDirectionX")?;
            let dy = coordinate(entity, "baselineDirectionY")?;
            if dx != 0.0 || dy != 0.0 {
                let baseline = format!("{native_entity}.sketch_text.baseline");
                let baseline_id = record::mint_entity(native, &baseline)?;
                if loci
                    .insert(
                        baseline,
                        Locus {
                            kind: LocusKind::Entity,
                            entity: baseline_id.clone(),
                        },
                    )
                    .is_some()
                {
                    return Err("sketch entity ids repeat".into());
                }
                report.push_coded(native, crate::loss::OnshapeLossCode::SketchTextBaselineUnlinked,
                    format!("text {native_entity} baseline keeps its solved line; the link from text direction and anchor to baseline geometry is severed"));
                entities.push(SolvedEntity {
                    id: baseline_id,
                    construction: true,
                    endpoint_refs: Vec::new(),
                    geometry: SolvedGeometry::Line {
                        start: point(x * 1000.0, y * 1000.0),
                        end: point((x + dx) * 1000.0, (y + dy) * 1000.0),
                    },
                });
            }
        }
        if clockwise {
            clockwise_curves.insert(entity_id.clone());
        }
        entities.push(SolvedEntity {
            id: entity_id,
            construction: super::boolean_field(entity, "isConstruction")?,
            endpoint_refs,
            geometry,
        });
    }
    for (operand, locus) in unnamed_points {
        loci.entry(operand).or_insert(locus);
    }
    let name = feature
        .get("name")
        .and_then(Value::as_str)
        .map(str::to_owned);
    let mut sketch = SolvedSketch {
        id: sketch_id.clone(),
        owner: id("feature", native),
        name,
        frame,
        entities,
        carriers: Vec::new(),
        relations: Vec::new(),
        unread: false,
        face: face_edges
            .into_inner()
            .and_then(|edges| face::boundary(native, frame, &edges)),
    };
    let scope = DimensionScope {
        native,
        ordinal,
        history,
        constraints: optional_rows(feature, "constraints")?,
    };
    let outside = Outside::new(inputs, history, ordinal, feature, frame);
    let constraints = optional_rows(feature, "constraints")?;
    for (index, constraint) in constraints.iter().enumerate() {
        // An offset record reads the dimension of its group, which can follow it.
        if offset::is_offset(constraint) {
            continue;
        }
        let stated = constraint_row(
            (constraint, index),
            &scope,
            &outside,
            &loci,
            &sketch.entities,
            staged,
        )
        .and_then(|stated| {
            let repeats = stated
                .relations
                .iter()
                .any(|relation| sketch.relations.iter().any(|known| known.id == relation.id));
            if repeats {
                return Err("sketch constraint ids repeat".into());
            }
            Ok(stated)
        });
        match stated {
            Ok(stated) => {
                if stated.relations.iter().any(|relation| {
                    matches!(
                        relation.relation,
                        Relation::Pattern {
                            layout: PatternLayout::Linear { .. },
                            ..
                        }
                    )
                }) {
                    report.push_coded(
                        native,
                        crate::loss::OnshapeLossCode::SketchPatternPitchAssumed,
                        "a linear sketch pattern stores no pitch; assumed the solved distance between its instances",
                    );
                }
                if let Some(parameter) = stated.parameter {
                    staged.parameters.push(parameter);
                }
                sketch.carriers.extend(stated.carrier);
                sketch.relations.extend(stated.relations);
            }
            Err(reason) => keep_native(constraint, &reason, feature, &loci, &mut sketch, report)?,
        }
    }
    let offsets = offset::Offsets {
        native,
        constraints,
        loci: &loci,
        entities: &sketch.entities,
        clockwise: &clockwise_curves,
        parameters: &staged.parameters,
    };
    let stated: Vec<_> = constraints
        .iter()
        .filter(|constraint| offset::is_offset(constraint))
        .map(|constraint| (constraint, offsets.relation(constraint)))
        .collect();
    offsets.state_dimensions(&mut sketch.relations);
    for (constraint, relation) in stated {
        let relation = relation.and_then(|relation| {
            let id = record::mint_constraint(native, text(constraint, "entityId")?)?;
            if sketch.relations.iter().any(|known| known.id == id) {
                return Err("sketch constraint ids repeat".into());
            }
            Ok(SolvedRelation {
                id,
                constraint_type: "OFFSET".to_owned(),
                relation,
                operands: operands(constraint, &loci, None)?,
            })
        });
        match relation {
            Ok(relation) => sketch.relations.push(relation),
            Err(reason) => keep_native(constraint, &reason, feature, &loci, &mut sketch, report)?,
        }
    }
    staged.sketch = Some(sketch);
    Ok(Operation::Sketch)
}

struct StatedConstraint {
    carrier: Option<SolvedEntity>,
    relations: Vec<SolvedRelation>,
    parameter: Option<Parameter>,
}

/// The sketch feature whose dimensions are read.
struct DimensionScope<'a> {
    native: &'a str,
    /// Its position in the history.
    ordinal: usize,
    history: &'a History,
    /// The constraints it stores.
    constraints: &'a [Value],
}

/// Keeps `constraint`, which the reader does not read for `reason`, as a native
/// relation of `sketch`.
fn keep_native(
    constraint: &Value,
    reason: &str,
    feature: &Value,
    loci: &BTreeMap<String, Locus>,
    sketch: &mut SolvedSketch,
    report: &mut Report,
) -> Mapping<()> {
    let native = text(feature, "featureId")?;
    match native_row(constraint, native, loci, sketch) {
        Ok(relation) => sketch.relations.push(relation),
        Err(_) => sketch.unread = true,
    }
    let kind = constraint
        .get("constraintType")
        .and_then(Value::as_str)
        .unwrap_or("Unknown");
    report.push_coded(
        feature
            .get("name")
            .and_then(Value::as_str)
            .unwrap_or(native),
        crate::loss::OnshapeLossCode::ConstraintNotSupported,
        format!("{kind} sketch constraint is not supported yet: {reason}; kept the solved sketch geometry"),
    );
    Ok(())
}

/// The relation of a constraint the reader does not read.
fn native_row(
    constraint: &Value,
    native: &str,
    loci: &BTreeMap<String, Locus>,
    sketch: &SolvedSketch,
) -> Mapping<SolvedRelation> {
    let id = record::mint_constraint(native, text(constraint, "entityId")?)?;
    if sketch.relations.iter().any(|relation| relation.id == id) {
        return Err("sketch constraint ids repeat".into());
    }
    Ok(SolvedRelation {
        id,
        constraint_type: text(constraint, "constraintType")?.to_owned(),
        relation: Relation::Native,
        operands: operands(constraint, loci, None)?,
    })
}

/// The stored parameters of `constraint`, of which `dimension` is the row of a
/// dimension.
fn operands(
    constraint: &Value,
    loci: &BTreeMap<String, Locus>,
    dimension: Option<&(&Value, Operand)>,
) -> Mapping<Vec<Operand>> {
    Ok(optional_rows(constraint, "parameters")?
        .iter()
        .map(|row| {
            if let Some((_, operand)) = dimension.filter(|(stated, _)| std::ptr::eq(*stated, row)) {
                return operand.clone();
            }
            row.get("value")
                .and_then(Value::as_str)
                .and_then(|name| loci.get(name))
                .map_or_else(
                    || Operand::Row(row.clone()),
                    |locus| Operand::Locus {
                        locus: locus.clone(),
                        row: Some(row.clone()),
                    },
                )
        })
        .collect())
}

fn locus_position(locus: &Locus, entities: &[SolvedEntity]) -> Mapping<Point2> {
    let entity = entities
        .iter()
        .find(|entity| entity.id == locus.entity)
        .ok_or("the sketch point's entity is missing")?;
    if matches!(entity.geometry, SolvedGeometry::Arc { .. })
        && matches!(locus.kind, LocusKind::Start | LocusKind::End)
    {
        return entity.geometry.arc_end(locus.kind == LocusKind::Start);
    }
    let key = match (locus.kind, entity.geometry.kind()) {
        (LocusKind::Entity, "point") => "position",
        (LocusKind::Start, "line") => "start",
        (LocusKind::End, "line") => "end",
        (LocusKind::Center, _) => "center",
        _ => return Err("this sketch point locus is not supported yet".into()),
    };
    entity.geometry.at(key)
}
pub(super) fn names_origin(query: &Value) -> bool {
    let source = query
        .get("queryString")
        .and_then(Value::as_str)
        .unwrap_or("")
        .trim();
    let by_id = source.is_empty()
        && query
            .get("deterministicIds")
            .and_then(Value::as_array)
            .is_some_and(|ids| ids.len() == 1 && ids.iter().all(|id| id == ORIGIN_ID));
    by_id
        || matches!(
            source.trim_end_matches(';'),
            "qOrigin(EntityType.VERTEX)" | "query=qOrigin(EntityType.VERTEX)"
        )
        || (query.get("featureId").and_then(Value::as_str) == Some("Origin")
            && query.get("btType").and_then(Value::as_str)
                == Some("BTMIndividualCreatedByQuery-137"))
}

pub(super) struct ConstraintOutput {
    pub entities: usize,
    pub constraints: usize,
    pub parameters: usize,
}

pub(super) fn constraint_output(constraint: &Value) -> Mapping<ConstraintOutput> {
    let (entities, constraints, parameters) = match text(constraint, "constraintType")? {
        "MIDPOINT" => (1, 3, 0),
        "LENGTH" | "DISTANCE" | "CENTERLINE_DIMENSION" | "RADIUS" | "DIAMETER" | "ANGLE" => {
            (0, 1, 1)
        }
        // A projected circle holds its centre and its radius.
        "PROJECTED" => (0, 2, 0),
        "HORIZONTAL" | "VERTICAL" | "FIX" | "PARALLEL" | "PERPENDICULAR" | "TANGENT" | "EQUAL"
        | "CONCENTRIC" | "COINCIDENT" | "MIRROR" | "OFFSET" | "CIRCULAR_PATTERN"
        | "LINEAR_PATTERN" => (0, 1, 0),
        kind => return Err(format!("{kind} sketch constraints are not supported yet")),
    };
    Ok(ConstraintOutput {
        entities,
        constraints,
        parameters,
    })
}

/// The dimension that the parameter row `dimension` of the constraint
/// `constraint` states.
fn dimension_record(
    dimension: &Value,
    angular: bool,
    (constraint, index): (&str, usize),
    scope: &DimensionScope<'_>,
    staged: &Staged,
) -> Reading<Parameter> {
    let history = scope.history;
    let owner = quantities::owner(scope.native)?;
    let kind = if angular {
        Dimension::Angle
    } else {
        Dimension::Length
    };
    let value = quantity(dimension, angular, history).ok();
    let id = quantities::mint(&format!("{}/{constraint}", scope.native))
        .map_err(|_| "the sketch dimension id is not an id")?;
    Ok(Parameter {
        id,
        owner: Some(owner),
        name: format!(
            "dimension{}",
            history.parameters.len() + staged.parameters.len()
        ),
        dimension: kind,
        value,
        definition: super::expression::definition(dimension, kind, history)?,
        kind: Kind::SketchDimension,
        row: Row::new(dimension, kind, scope.ordinal, index),
    })
}

fn constraint_row(
    (constraint, index): (&Value, usize),
    scope: &DimensionScope<'_>,
    outside: &Outside<'_, '_>,
    loci: &BTreeMap<String, Locus>,
    entities: &[SolvedEntity],
    staged: &Staged,
) -> Mapping<StatedConstraint> {
    let native = scope.native;
    constraint_output(constraint)?;
    let kind = text(constraint, "constraintType")?;
    let cid = record::mint_constraint(native, text(constraint, "entityId")?)?;
    let locus = |key: &str| -> Mapping<Locus> {
        let operand = parameter(constraint, key)?
            .get("value")
            .and_then(Value::as_str)
            .ok_or("a constraint operand is missing")?;
        loci.get(operand)
            .cloned()
            .ok_or_else(|| format!("constraint operand {operand} has no local geometry"))
    };
    let entity = |key: &str| -> Mapping<SketchEntityId> {
        let locus = locus(key)?;
        if locus.kind != LocusKind::Entity {
            return Err("an endpoint constraint needs explicit loci".into());
        }
        Ok(locus.entity)
    };
    // A Horizontal or Vertical constraint states one line, or its first point
    // and a second point: a sketch point (`localSecond`) or the model origin
    // (`externalSecond`), which Onshape stores for a point snapped to it.
    let aligned = || -> Mapping<(Locus, Option<Reference>)> {
        let first = locus("localFirst")?;
        if parameter(constraint, "localSecond").is_ok() {
            return Ok((first, Some(locus("localSecond")?.into())));
        }
        if parameter(constraint, "externalSecond").is_ok() {
            let [query] = queries(constraint, "externalSecond")? else {
                return Err("multiple external constraint references are not supported yet".into());
            };
            if !names_origin(query) {
                return Err("the external point of a horizontal or vertical constraint does not identify the sketch origin".into());
            }
            return Ok((first, Some(Reference::External(outside.origin()?))));
        }
        if first.kind != LocusKind::Entity {
            return Err("an endpoint constraint needs explicit loci".into());
        }
        Ok((first, None))
    };
    let mut carrier = None;
    let mut relations = Vec::new();
    let mut parameter_record = None;
    let mut dimension_row = None;
    let relation = match kind {
        "HORIZONTAL" => {
            let (of, with) = aligned()?;
            Relation::Horizontal { of, with }
        }
        "VERTICAL" => {
            let (of, with) = aligned()?;
            Relation::Vertical { of, with }
        }
        "FIX" => Relation::Fixed {
            of: entity("localFirst")?,
        },
        "PARALLEL" => Relation::Parallel {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        "PERPENDICULAR" => Relation::Perpendicular {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        "TANGENT" | "EQUAL" | "CONCENTRIC"
            if parameter(constraint, "externalSecond").is_ok()
                || parameter(constraint, "externalFirst").is_ok() =>
        {
            let (external, local) = if parameter(constraint, "externalSecond").is_ok() {
                ("externalSecond", "localFirst")
            } else {
                ("externalFirst", "localSecond")
            };
            let operand = outside.operand(constraint, external)?;
            let of = outside::curve(kind, &locus(local)?, &operand, entities)?;
            match kind {
                "TANGENT" => Relation::TangentOutside {
                    of,
                    with: operand.reference,
                },
                "EQUAL" => Relation::Equal {
                    first: of,
                    second: Reference::External(operand.reference),
                },
                _ => Relation::Concentric {
                    first: of,
                    second: Reference::External(operand.reference),
                },
            }
        }
        "TANGENT" => Relation::Tangent {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        "EQUAL" => Relation::Equal {
            first: entity("localFirst")?,
            second: entity("localSecond")?.into(),
        },
        "CONCENTRIC" => Relation::Concentric {
            first: entity("localFirst")?,
            second: entity("localSecond")?.into(),
        },
        "MIRROR" => {
            let first = locus("localFirst")?;
            let second = locus("localSecond")?;
            let kind_of = |locus: &Locus| {
                if locus.kind != LocusKind::Entity {
                    return Some("point");
                }
                entities
                    .iter()
                    .find(|entity| entity.id == locus.entity)
                    .map(|entity| entity.geometry.kind())
            };
            let about = if parameter(constraint, "externalMirror").is_ok() {
                None
            } else {
                Some(entity("localMirror")?)
            };
            if about.as_ref().is_some_and(|about| {
                !entities.iter().any(|entity| {
                    entity.id == *about && matches!(entity.geometry, SolvedGeometry::Line { .. })
                })
            }) {
                return Err("a sketch mirror needs a line to mirror about".into());
            }
            if kind_of(&first).is_none() || kind_of(&first) != kind_of(&second) {
                return Err("a sketch mirror pairs two points or two curves of one kind".into());
            }
            let about: Reference = match about {
                Some(about) => about.into(),
                None => {
                    let operand =
                        outside
                            .operand(constraint, "externalMirror")
                            .map_err(|reason| {
                                format!("the mirror line lies outside the sketch: {reason}")
                            })?;
                    outside::require_mirrored(&first, &second, &operand, entities)?;
                    Reference::External(operand.reference)
                }
            };
            Relation::Symmetric {
                first,
                second,
                about,
            }
        }
        "COINCIDENT"
            if parameter(constraint, "externalSecond").is_ok()
                || parameter(constraint, "externalFirst").is_ok() =>
        {
            let (external, local) = if parameter(constraint, "externalSecond").is_ok() {
                ("externalSecond", "localFirst")
            } else {
                ("externalFirst", "localSecond")
            };
            let operand = outside.operand(constraint, external)?;
            let first = locus(local)?;
            let at = Trace::of(&first, entities)?;
            if !at.meets(&operand.trace) {
                return Err(format!(
                    "the operand coincident with {} is not at {} in the solved sketch",
                    operand.name, operand.name
                ));
            }
            match (&at, &operand.trace) {
                (Trace::Line(_), Trace::Line(_)) => Relation::Collinear {
                    first: first.entity,
                    second: operand.reference,
                },
                (Trace::Circle { .. }, Trace::Circle { .. }) => {
                    return Err(format!(
                        "two coincident circles have no single relation: {}",
                        operand.name
                    ))
                }
                _ => Relation::Coincident {
                    first,
                    second: Reference::External(operand.reference),
                },
            }
        }
        "CIRCULAR_PATTERN" | "LINEAR_PATTERN" => pattern::relation(
            kind,
            constraint,
            &pattern::Stored {
                loci,
                entities,
                constraints: scope.constraints,
            },
        )?,
        "PROJECTED" => {
            let projection = outside.projection(constraint, &locus("localFirst")?, entities)?;
            if let Some(size) = projection.size {
                relations.push(SolvedRelation {
                    id: SketchConstraintId::mint(format!("{}-size", cid.as_str()))
                        .map_err(|_| "the sketch constraint id is not an id")?,
                    constraint_type: kind.to_owned(),
                    relation: size,
                    operands: operands(constraint, loci, None)?,
                });
            }
            projection.place
        }
        "COINCIDENT" => Relation::Coincident {
            first: locus("localFirst")?,
            second: locus("localSecond")?.into(),
        },
        "MIDPOINT" => {
            if parameter(constraint, "localMidpoint").is_err() {
                let first = locus("localEntity1")?;
                let second = locus("localEntity2")?;
                let (point, line) = if locus_position(&first, entities).is_ok() {
                    (first, second)
                } else {
                    (second, first)
                };
                locus_position(&point, entities)?;
                if line.kind != LocusKind::Entity
                    || !entities.iter().any(|e| {
                        e.id == line.entity && matches!(e.geometry, SolvedGeometry::Line { .. })
                    })
                {
                    return Err("a midpoint carrier must be a line".into());
                }
                relations.push(SolvedRelation {
                    id: cid,
                    constraint_type: kind.to_owned(),
                    relation: Relation::Midpoint {
                        point,
                        carrier: line.entity,
                    },
                    operands: operands(constraint, loci, None)?,
                });
                return Ok(StatedConstraint {
                    carrier,
                    relations,
                    parameter: None,
                });
            }
            let point = locus("localMidpoint")?;
            locus_position(&point, entities)?;
            let first = locus("localEntity1")?;
            let second = locus("localEntity2")?;
            let a = locus_position(&first, entities)?;
            let b = locus_position(&second, entities)?;
            if a == b {
                return Err("a midpoint needs two distinct source points".into());
            }
            let line = SketchEntityId::mint(id(
                "entity",
                &format!("{native}/midpoint/{}", text(constraint, "entityId")?),
            ))
            .map_err(|_| "the sketch entity id is not an id")?;
            carrier = Some(SolvedEntity {
                id: line.clone(),
                construction: true,
                endpoint_refs: Vec::new(),
                geometry: SolvedGeometry::Line { start: a, end: b },
            });
            for (suffix, endpoint, source, key) in [
                ("a", LocusKind::Start, first, "localEntity1"),
                ("b", LocusKind::End, second, "localEntity2"),
            ] {
                let end = Locus {
                    kind: endpoint,
                    entity: line.clone(),
                };
                relations.push(SolvedRelation {
                    id: SketchConstraintId::mint(format!("{}-{suffix}", cid.as_str()))
                        .map_err(|_| "the sketch constraint id is not an id")?,
                    constraint_type: kind.to_owned(),
                    operands: vec![
                        Operand::Locus {
                            locus: end.clone(),
                            row: None,
                        },
                        Operand::Locus {
                            locus: source.clone(),
                            row: Some(parameter(constraint, key)?.clone()),
                        },
                    ],
                    relation: Relation::Coincident {
                        first: end,
                        second: source.into(),
                    },
                });
            }
            Relation::Midpoint {
                point,
                carrier: line,
            }
        }
        "LENGTH" | "DISTANCE" | "CENTERLINE_DIMENSION" | "RADIUS" | "DIAMETER" | "ANGLE" => {
            if super::boolean_field(constraint, "drivenDimension")? {
                return Err("driven sketch dimensions are not supported yet".into());
            }
            let named = |key: &str| {
                parameter(constraint, key).is_ok_and(|row| {
                    rows(row, "queries").map_or(true, |queries| !queries.is_empty())
                })
            };
            let external = match (named("externalFirst"), named("externalSecond")) {
                (false, false) => None,
                (true, false) => Some(("externalFirst", "localSecond")),
                (false, true) => Some(("externalSecond", "localFirst")),
                (true, true) => {
                    return Err("both dimension operands point outside the sketch".into())
                }
            };
            let external = external
                .map(|(external, local)| -> Mapping<_> {
                    if !matches!(kind, "DISTANCE" | "CENTERLINE_DIMENSION" | "ANGLE") {
                        return Err(format!(
                            "a {kind} dimension measures a sketch curve, and its operand points outside the sketch"
                        ));
                    }
                    let operand = outside.operand(constraint, external).map_err(|reason| {
                        format!("a dimension operand points outside the sketch: {reason}")
                    })?;
                    Ok((operand, locus(local)?, external == "externalFirst"))
                })
                .transpose()?;
            let key = match kind {
                "LENGTH" | "CENTERLINE_DIMENSION" => "length",
                "DISTANCE" => "distance",
                "RADIUS" => "radius",
                "DIAMETER" => "length",
                _ => "angle",
            };
            let row = parameter(constraint, key).or_else(|reason| {
                if matches!(kind, "DISTANCE" | "RADIUS") {
                    return parameter(constraint, "length");
                }
                if kind == "DIAMETER"
                    && rows(constraint, "parameters").is_ok_and(|rows| {
                        rows.iter()
                            .all(|p| p.get("parameterId").and_then(Value::as_str) != Some("length"))
                    })
                {
                    parameter(constraint, "diameter")
                } else {
                    Err(reason)
                }
            })?;
            let dimension = dimension_record(
                row,
                kind == "ANGLE",
                (text(constraint, "entityId")?, index),
                scope,
                staged,
            )?;
            let value = dimension.id.clone();
            let measured = dimension.value;
            parameter_record = Some(dimension);
            dimension_row = Some((
                row,
                Operand::Dimension {
                    value: value.clone(),
                    angular: kind == "ANGLE",
                },
            ));
            match kind {
                _ if external.is_some() => {
                    let Some((operand, local, leads)) = external else {
                        return Err("the external dimension operand is missing".into());
                    };
                    outside::dimension(
                        kind,
                        constraint,
                        (operand, local, leads),
                        (value, measured),
                        entities,
                    )?
                }
                "LENGTH" => Relation::Length {
                    of: entity("localFirst")?,
                    value,
                },
                "DISTANCE" => 'distance: {
                    let mut first = locus("localFirst")?;
                    let mut second = locus("localSecond")?;
                    let direction = match parameter(constraint, "direction") {
                        Ok(row) => row
                            .get("value")
                            .and_then(Value::as_str)
                            .ok_or("the distance direction is not text")?,
                        Err(_) => "MINIMUM",
                    };
                    let axis = match direction {
                        "MINIMUM" => None,
                        "HORIZONTAL" => Some(true),
                        "VERTICAL" => Some(false),
                        _ => break 'distance Relation::UnsupportedDistance,
                    };
                    if let Some(horizontal) = axis {
                        let a = locus_position(&first, entities)?;
                        let b = locus_position(&second, entities)?;
                        let delta = if horizontal { b.u - a.u } else { b.v - a.v };
                        if delta < 0.0 {
                            std::mem::swap(&mut first, &mut second);
                        }
                    } else {
                        for operand in [&first, &second] {
                            if operand.kind == LocusKind::Entity
                                && (parameter(constraint, "halfSpace0").is_ok()
                                    || parameter(constraint, "halfSpace1").is_ok())
                                && !round::measures(&first, &second, measured, entities)
                                && entities.iter().any(|e| {
                                    e.id == operand.entity
                                        && matches!(
                                            e.geometry,
                                            SolvedGeometry::Circle { .. }
                                                | SolvedGeometry::Arc { .. }
                                                | SolvedGeometry::Ellipse { .. }
                                        )
                                })
                            {
                                break 'distance Relation::UnsupportedDistance;
                            }
                        }
                    }
                    Relation::Distance {
                        first: first.into(),
                        second: second.into(),
                        value,
                        axis,
                    }
                }
                "CENTERLINE_DIMENSION" => {
                    if parameter(constraint, "direction").is_ok_and(|row| {
                        row.get("value").and_then(Value::as_str) != Some("MINIMUM")
                    }) {
                        return Err("a directed centerline dimension is not supported yet".into());
                    }
                    let (across, centerline) = outside::across(
                        (locus("localFirst")?, locus("localSecond")?),
                        measured,
                        entities,
                    )?;
                    Relation::DistanceAcross {
                        point: across.into(),
                        centerline: centerline.entity.into(),
                        value,
                    }
                }
                "ANGLE" => Relation::Angle {
                    first: entity("localFirst")?.into(),
                    second: entity("localSecond")?.into(),
                    value,
                },
                "RADIUS" => Relation::Radius {
                    of: entity("localFirst")?,
                    value,
                },
                _ => Relation::Diameter {
                    of: entity("localFirst")?,
                    value,
                },
            }
        }
        _ => return Err(format!("{kind} sketch constraints are not supported yet")),
    };
    relations.push(SolvedRelation {
        id: cid,
        constraint_type: kind.to_owned(),
        relation,
        operands: operands(constraint, loci, dimension_row.as_ref())?,
    });
    Ok(StatedConstraint {
        carrier,
        relations,
        parameter: parameter_record,
    })
}

#[cfg(test)]
mod tests;
