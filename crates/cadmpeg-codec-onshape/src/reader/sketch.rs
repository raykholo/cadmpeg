// SPDX-License-Identifier: Apache-2.0
const SPLINE_DOMAIN_TOLERANCE: f64 = 1e-9;
const POINT_U_TOLERANCE: f64 = 1e-6;
const POINT_V_TOLERANCE: f64 = 1e-6;
use crate::reader::MM_PER_METRE;
use std::collections::BTreeMap;

use cadmpeg_core::json;
use cadmpeg_ir::design::ids::{FeatureId, SketchConstraintId, SketchEntityId};
use cadmpeg_ir::design::ops::sketch::EllipseAxes;
use cadmpeg_ir::math::{Point2, Point3};
use cadmpeg_ir::scalar::UnitVector3;
use cadmpeg_ir::topology::parallel;
use serde_json::Value;

use super::expression::Dimension;
use super::history::{History, Staged};
use super::intersection::ROUNDOFF;
use super::operation::Operation;
use super::parameter::{self as quantities, Kind, Parameter, Row};
use super::refusal::{Reading, Refusal};
use super::Report;
use super::{
    coordinate,
    features::{parameter, quantity, queries, value as value_of},
    id, number, optional_rows, query as compressed, rows, text, topology, Mapping,
};

mod face;
mod interpolated;
mod outside;
mod record;
pub(in crate::reader) use face::{boundary as face_boundary, FaceEdge};
use outside::Outside;
pub(in crate::reader) use record::{
    find, find_entity, mint_entity, Against, Aligned, ConicFrame, External, Located, Locus,
    LocusKind, ModelVertex, Operand, Reference, Relation, SketchFrame, SolvedEntity,
    SolvedGeometry, SolvedRelation, SolvedSketch,
};
const ORIGIN_ID: &str = "IB";
pub(super) enum PlanePick<'a> {
    Plane(String),
    Face(&'a str),
    Cap,
}

pub(super) fn plane_pick<'a>(
    queries: &'a [Value],
    is_plane: &dyn Fn(&str) -> bool,
) -> Reading<PlanePick<'a>> {
    let [query] = queries else {
        return Err(Refusal::form(
            "multiple sketch planes are not supported yet",
        ));
    };
    let mut ids = Vec::new();
    if query.get("deterministicIds").is_some() {
        for native in rows(query, "deterministicIds")? {
            ids.push(native.as_str().ok_or("a sketch face id is not a string")?);
        }
    }
    let face = || match ids.as_slice() {
        [native] => Ok(PlanePick::Face(native)),
        _ => Err(Refusal::form(
            "a sketch on more than one face is not supported yet",
        )),
    };
    let script = query.get("queryString").and_then(Value::as_str);
    if script.is_some_and(|s| s.contains("qCompressed(")) || compressed::is_plain_dummy(query) {
        let resolved = compressed::resolved(query)?;
        if resolved.get("queryType").and_then(Value::as_str) == Some("CAP_FACE") {
            if text(&resolved, "entityType")? != "FACE"
                || text(&resolved, "historyType")? != "CREATION"
            {
                return Err("the cap attachment query has no stored face creation".into());
            }
            super::boolean_field(&resolved, "isStart")?;
            return if ids.is_empty() {
                Ok(PlanePick::Cap)
            } else {
                face()
            };
        }
        if resolved.get("queryType").and_then(Value::as_str) != Some("DUMMY") {
            if resolved.get("entityType").and_then(Value::as_str) != Some("FACE") {
                return Err("the sketch plane query does not select a face".into());
            }
            return face();
        }
        let [operation] = rows(&resolved, "operationId")? else {
            return Err("the sketch plane has multiple source operations".into());
        };
        if resolved.get("entityType").and_then(Value::as_str) != Some("FACE")
            || resolved.get("historyType").and_then(Value::as_str) != Some("CREATION")
            || resolved.get("disambiguationData").is_some()
        {
            return Err("this sketch-plane query has no resolved in-plane frame".into());
        }
        let plane = operation
            .as_str()
            .and_then(|s| s.strip_suffix(".planeOp"))
            .ok_or("this sketch plane has no resolved in-plane frame")?;
        return Ok(PlanePick::Plane(plane.to_owned()));
    }
    if let Some(native) = query
        .get("featureId")
        .and_then(Value::as_str)
        .filter(|native| ids.is_empty() || is_plane(native))
    {
        return Ok(PlanePick::Plane(native.to_owned()));
    }
    if let Some(plane) = script.and_then(|script| {
        dummy_plane_operation(script).or_else(|| created_default_plane(script).map(str::to_owned))
    }) {
        return Ok(PlanePick::Plane(plane));
    }
    if let Some(native) =
        created_by(query, "FACE").filter(|native| ids.is_empty() || is_plane(native))
    {
        return Ok(PlanePick::Plane(native));
    }
    if ids.is_empty() {
        text(query, "queryString")?;
        return Err(Refusal::form("the sketch plane query is not supported yet"));
    }
    face()
}

pub(super) fn plane_frame(
    queries: &[Value],
    face: &dyn Fn(&str) -> Reading<SketchFrame>,
    datum: &dyn Fn(&str) -> Reading<SketchFrame>,
) -> Reading<SketchFrame> {
    match plane_pick(queries, &|native| datum(native).is_ok())? {
        PlanePick::Plane(name) => default_plane(&name).map_or_else(|| datum(&name), Ok),
        PlanePick::Face(native) => face(native),
        PlanePick::Cap => Err("the cap face that the query names has no stored id".into()),
    }
}

pub(super) fn frame(
    feature: &Value,
    face: &dyn Fn(&str) -> Reading<Value>,
    datum: &dyn Fn(&str) -> Reading<Value>,
) -> Reading<Value> {
    let queries = queries(feature, "sketchPlane")?;
    let stored = feature.get("plane").is_some();
    let (support, complete) = match plane_pick(queries, &|native| datum(native).is_ok())? {
        PlanePick::Cap => return Ok(stored_frame(feature)?),
        PlanePick::Plane(name) => (
            match default_plane(&name) {
                Some(plane) => plane.json(),
                None => datum(&name)?,
            },
            true,
        ),
        PlanePick::Face(native) => {
            let support = face(native)?;
            let complete = support.get("u_axis").is_some();
            (support, complete)
        }
    };
    if complete && !stored {
        return Ok(support);
    }
    Ok(attachment_frame(feature, &support)?)
}

fn default_plane(name: &str) -> Option<SketchFrame> {
    let (normal, u_axis) = match name {
        "Top" => ([0.0, 0.0, 1.0], [1.0, 0.0, 0.0]),
        "Front" => ([0.0, -1.0, 0.0], [1.0, 0.0, 0.0]),
        "Right" => ([1.0, 0.0, 0.0], [0.0, 1.0, 0.0]),
        _ => return None,
    };
    Some(SketchFrame {
        origin: [0.0; 3],
        normal,
        u_axis,
    })
}

fn query_call(script: &str) -> String {
    let compact: String = script.chars().filter(|c| !c.is_whitespace()).collect();
    let call = compact.trim_end_matches(';');
    call.strip_prefix("query=").unwrap_or(call).to_owned()
}

fn created_default_plane(script: &str) -> Option<&'static str> {
    let call = query_call(script);
    ["Top", "Front", "Right"].into_iter().find(|name| {
        script.contains(&format!("\"{name}\""))
            && call == format!("qCreatedBy(makeId(\"{name}\"),EntityType.FACE)")
    })
}

pub(super) fn dummy_plane_operation(query: &str) -> Option<String> {
    let call = query_call(query);
    let feature = call
        .strip_prefix("dummyQuery(id+\"")?
        .strip_suffix(".planeOp\",EntityType.FACE)")?;
    (!feature.is_empty() && !feature.contains('"')).then(|| feature.to_owned())
}

pub(super) fn plane_feature(sketch: &Value) -> Option<String> {
    match plane_pick(queries(sketch, "sketchPlane").ok()?, &|_| true).ok()? {
        PlanePick::Plane(name) => Some(name),
        PlanePick::Face(_) | PlanePick::Cap => None,
    }
}

/// The feature that a plane `query` names, when it names one.
pub(super) fn named_plane(query: &Value) -> Option<String> {
    match plane_pick(std::slice::from_ref(query), &|_| true).ok()? {
        PlanePick::Plane(name) => Some(name),
        PlanePick::Face(_) | PlanePick::Cap => None,
    }
}

/// The default plane that a plain `qCreatedBy(makeId(name),EntityType.FACE)` query names.
pub(super) fn created_plane(query: &Value) -> Option<&'static str> {
    created_default_plane(query.get("queryString")?.as_str()?)
}

/// The feature whose entities of the kind `entity` a plain `qCreatedBy` query selects.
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

pub(super) fn stored_attachment(plane: &Value) -> Mapping<Value> {
    stored_frame(&json!({"plane": plane}))
}

/// The mirror and its seed plane, when `native` names the copy of a plane:
/// `<mirror>.<instance>.<seed>`.
pub(super) fn copied_plane(native: &str) -> Option<(&str, &str)> {
    let mut parts = native.split('.');
    let (mirror, _, seed) = (parts.next()?, parts.next()?, parts.next()?);
    parts.next().is_none().then_some((mirror, seed))
}

/// Whether the queries select the copy of a construction plane.
pub(super) fn names_copied_plane(queries: &[Value]) -> bool {
    matches!(plane_pick(queries, &|_| false), Ok(PlanePick::Plane(name)) if copied_plane(&name).is_some())
}

/// The stored frame of a sketch on the copy that a mirror makes of a construction plane. The
/// source states no frame for the copy itself. `None` when `native` names no copy.
fn copied_plane_frame(
    native: &str,
    sketch: &Value,
    ordinal: usize,
    inputs: &topology::Inputs<'_>,
) -> Reading<Option<Value>> {
    let Some((mirror, seed)) = copied_plane(native) else {
        return Ok(None);
    };
    let (position, source) = inputs
        .feature_record(mirror)
        .ok_or("the sketch plane query names an unknown feature")?;
    if position >= ordinal || super::suppression(source)? {
        return Err("the copied plane is later or suppressed".into());
    }
    let copies = source.get("featureType").and_then(Value::as_str) == Some("mirror")
        && rows(
            super::features::parameter(source, "instanceFunction")?,
            "featureIds",
        )?
        .iter()
        .any(|id| id.as_str() == Some(seed));
    if !copies {
        return Err("the sketch plane is a copy that no mirror of a plane makes".into());
    }
    let stored = match sketch.get("plane") {
        Some(plane) => Some(plane.clone()),
        None => inputs.sketch_plane(text(sketch, "featureId")?)?,
    };
    let stored = stored.ok_or("the sketch on a copied plane stores no attachment frame")?;
    Ok(Some(stored_attachment(&stored)?))
}

pub(super) fn names_default_plane(queries: &[Value]) -> bool {
    matches!(plane_pick(queries, &|_| false), Ok(PlanePick::Plane(name)) if default_plane(&name).is_some())
}

fn stored_frame(feature: &Value) -> Mapping<Value> {
    let plane = feature
        .get("plane")
        .ok_or("the stored plane and x axis leave the sketch attachment translation and rotation unresolved")?;
    let origin = topology::vector(
        plane
            .get("origin")
            .ok_or("the sketch attachment origin is missing")?,
        MM_PER_METRE,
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
    if dot.abs() > ROUNDOFF {
        return Err("the stored sketch x axis is not in its plane".into());
    }
    Ok(
        json!({"origin":topology::point(origin),"normal":topology::point(normal),"u_axis":topology::point(x)}),
    )
}

/// The stored frame of a sketch, moved along its normal onto the face `support`. None where the
/// two are not parallel.
fn moved_frame(stored: &Value, support: &Value) -> Mapping<Option<Value>> {
    let mut frame = stored_attachment(stored)?;
    let read = |row: &Value, key| {
        topology::vector(row.get(key).ok_or("an attachment datum is missing")?, 1.0)
    };
    let (origin, normal) = (read(&frame, "origin")?, read(&frame, "normal")?);
    let face = read(support, "origin")?;
    let distance: f64 = face
        .into_iter()
        .zip(origin)
        .zip(normal)
        .map(|((face, origin), normal)| (face - origin) * normal)
        .sum();
    frame["origin"] = topology::point(std::array::from_fn(|axis| {
        origin[axis] + distance * normal[axis]
    }));
    Ok(on_support(&frame, support, 0.0)?.then_some(frame))
}

/// The x axis that a sketch on a face with the normal `normal` takes: world x on a level face, and
/// the level axis that leaves world z upwards on an upright face.
fn face_x_axis([x, y, z]: [f64; 3]) -> Option<[f64; 3]> {
    if x.hypot(y) <= ROUNDOFF {
        Some([1.0, 0.0, 0.0])
    } else if z.abs() <= ROUNDOFF {
        Some([-y, x, 0.0])
    } else {
        None
    }
}

/// `frame` with its normal along `outward`. A sketch on a face looks out of the material, so a
/// stored frame that looks into it belongs to a configuration where the face lies on the other
/// side of the part.
fn turned_frame(mut frame: Value, outward: Option<[f64; 3]>) -> Mapping<(Value, bool)> {
    let read = |key| topology::vector(frame.get(key).ok_or("an attachment datum is missing")?, 1.0);
    let (normal, x) = (read("normal")?, read("u_axis")?);
    let along = |a: [f64; 3], b: [f64; 3]| a.into_iter().zip(b).map(|(a, b)| a * b).sum::<f64>();
    if outward.is_none_or(|outward| along(outward, normal) > 0.0) {
        return Ok((frame, false));
    }
    let back = normal.map(|part| -part);
    let turned = face_x_axis(normal)
        .filter(|known| along(*known, x) >= 1.0 - ROUNDOFF)
        .and_then(|_| face_x_axis(back))
        .ok_or("the stored sketch frame looks into the material of its face, and its x axis states no rotation")?;
    frame["normal"] = topology::point(back);
    frame["u_axis"] = topology::point(turned);
    Ok((frame, true))
}

fn attachment_frame(feature: &Value, support: &Value) -> Mapping<Value> {
    let frame = stored_frame(feature)?;
    if !on_support(&frame, support, 0.0)? {
        return Err("the stored sketch attachment frame contradicts its planar face".into());
    }
    Ok(frame)
}

/// Whether the sides of the closed curve that a sketch record states as
/// `geometry` count clockwise. The sense of a clockwise ellipse is not proven.
pub(super) fn side_clockwise(geometry: &Value) -> Mapping<bool> {
    let clockwise = super::boolean_field(geometry, "clockwise")?;
    let ellipse =
        geometry.get("btType").and_then(Value::as_str) == Some("BTCurveGeometryEllipse-1189");
    if ellipse && (clockwise || super::boolean_field(geometry, super::solved::ASSUMED_SENSE)?) {
        return Err(record::OPEN_SIDE.into());
    }
    Ok(clockwise)
}

pub(super) const SUPPORT_NORMAL_SINE: f64 = 4.472_135_953_881_546e-5;
const SUPPORT_OFFSET_TOLERANCE_MM: f64 = 1e-6;

pub(super) fn point_normal(origin: [f64; 3], normal: [f64; 3]) -> Option<(Point3, UnitVector3)> {
    Some((origin.into(), UnitVector3::normalized(normal.into())?))
}

/// Whether the plane of the stored attachment `frame` is the plane of the face
/// `support` after a move by `distance` along the normal of the frame.
pub(super) fn on_support(frame: &Value, support: &Value, distance: f64) -> Mapping<bool> {
    let plane = |row: &Value| -> Mapping<_> {
        let read =
            |key| topology::vector(row.get(key).ok_or("an attachment datum is missing")?, 1.0);
        Ok(point_normal(read("origin")?, read("normal")?))
    };
    Ok(plane(frame)?
        .zip(plane(support)?)
        .and_then(|(plane, face)| parallel::planes(plane, face, SUPPORT_NORMAL_SINE))
        .is_some_and(|(_, face_at)| (face_at + distance).abs() <= SUPPORT_OFFSET_TOLERANCE_MM))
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

/// The cap height of a text as a share of its `ascent`. The ascent of Open Sans is 0.72 of its
/// em; any other font takes its capitals as high as the ascent.
fn cap_share(font: Option<&str>) -> f64 {
    const ASCENT: f64 = 0.72;
    const OPEN_SANS_CAPITALS: f64 = 1462.0 / 2048.0;
    if font.is_some_and(|font| font.starts_with("OpenSans-")) {
        OPEN_SANS_CAPITALS / ASCENT
    } else {
        1.0
    }
}

pub(super) fn geometry_with_frame(entity: &Value) -> Mapping<(SolvedGeometry, Option<ConicFrame>)> {
    if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchPoint-158") {
        return Ok((
            SolvedGeometry::Point {
                position: point(
                    coordinate(entity, "x")? * MM_PER_METRE,
                    coordinate(entity, "y")? * MM_PER_METRE,
                ),
            },
            None,
        ));
    }
    if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchTextEntity-1761") {
        use cadmpeg_core::text::NonBlankString;
        use cadmpeg_ir::design::dimension::Dimension;
        use cadmpeg_ir::design::ops::sketch::TextContent;
        use cadmpeg_ir::scalar::{Angle, Length};
        let content =
            NonBlankString::new(text_field(entity, "text")?).ok_or("the sketch text is blank")?;
        let font = text_field(entity, "fontName")
            .ok()
            .and_then(NonBlankString::new);
        let height = number(entity, "ascent")
            .ok()
            .filter(|ascent| *ascent > 0.0)
            .and_then(|ascent| {
                let share = cap_share(font.as_ref().map(NonBlankString::as_str));
                Length::new(ascent * MM_PER_METRE * share)
            })
            .map(Dimension::Literal);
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
        return Ok((
            SolvedGeometry::Text {
                anchor: point(
                    coordinate(entity, "baselineStartX")? * MM_PER_METRE,
                    coordinate(entity, "baselineStartY")? * MM_PER_METRE,
                ),
                content: TextContent {
                    font,
                    height,
                    angle,
                    ..TextContent::new(content)
                },
            },
            None,
        ));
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
            Ok((
                SolvedGeometry::Line {
                    start: point(
                        (x + start * dx) * MM_PER_METRE,
                        (y + start * dy) * MM_PER_METRE,
                    ),
                    end: point((x + end * dx) * MM_PER_METRE, (y + end * dy) * MM_PER_METRE),
                },
                None,
            ))
        }
        "BTCurveGeometryCircle-115" => {
            let center = point(
                coordinate(geometry, "xCenter")? * MM_PER_METRE,
                coordinate(geometry, "yCenter")? * MM_PER_METRE,
            );
            let radius = number(geometry, "radius")? * MM_PER_METRE;
            let clockwise = super::boolean_field(geometry, "clockwise")?;
            if entity.get("btType").and_then(Value::as_str) == Some("BTMSketchCurve-4") {
                let angle = if geometry.get("xDir").is_some() || geometry.get("yDir").is_some() {
                    let (x, y) = (coordinate(geometry, "xDir")?, coordinate(geometry, "yDir")?);
                    if x == 0.0 && y == 0.0 {
                        return Err("the conic axis has no resolved direction".into());
                    }
                    y.atan2(x)
                } else {
                    0.0
                };
                return Ok((
                    SolvedGeometry::Circle { center, radius },
                    Some(ConicFrame {
                        angle,
                        clockwise,
                        swapped: false,
                        open_side: false,
                    }),
                ));
            }
            let (x, y) = (coordinate(geometry, "xDir")?, coordinate(geometry, "yDir")?);
            if x == 0.0 && y == 0.0 {
                return Err("the conic axis has no resolved direction".into());
            }
            let direction = y.atan2(x);
            let sign = if clockwise { -1.0 } else { 1.0 };
            let a = direction + sign * coordinate(entity, "startParam")?;
            let b = direction + sign * coordinate(entity, "endParam")?;
            let (a, b) = if sign < 0.0 { (b, a) } else { (a, b) };
            Ok((
                SolvedGeometry::Arc {
                    center,
                    radius,
                    start_angle: a,
                    end_angle: b,
                },
                Some(ConicFrame {
                    angle: direction,
                    clockwise,
                    swapped: false,
                    open_side: false,
                }),
            ))
        }
        "BTCurveGeometryEllipse-1189" => {
            let x = coordinate(geometry, "xDir")?;
            let y = coordinate(geometry, "yDir")?;
            if x == 0.0 && y == 0.0 {
                return Err("the ellipse axis has no resolved direction".into());
            }
            let mut bounds = None;
            let clockwise = super::boolean_field(geometry, "clockwise")?;
            if entity.get("btType").and_then(Value::as_str) != Some("BTMSketchCurve-4") {
                if entity.get("btType").and_then(Value::as_str) != Some("BTMSketchCurveSegment-155")
                {
                    return Err("this elliptical sketch curve is not supported yet".into());
                }
                let start = coordinate(entity, "startParam")?;
                let end = coordinate(entity, "endParam")?;
                let (start, end) = if clockwise {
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
            let raw_major = number(geometry, "radius")? * MM_PER_METRE;
            let raw_minor = number(geometry, "minorRadius")? * MM_PER_METRE;
            let raw_angle = y.atan2(x);
            let swapped = raw_minor > raw_major;
            let axes = EllipseAxes {
                range: bounds,
                ..EllipseAxes::new(raw_angle, [raw_major, raw_minor])
            }
            .major_first();
            Ok((
                SolvedGeometry::Ellipse {
                    center: point(
                        coordinate(geometry, "xCenter")? * MM_PER_METRE,
                        coordinate(geometry, "yCenter")? * MM_PER_METRE,
                    ),
                    major_angle: axes.angle,
                    major_radius: axes.radii[0],
                    minor_radius: axes.radii[1],
                    bounds: axes.range,
                },
                Some(ConicFrame {
                    angle: raw_angle,
                    clockwise,
                    swapped,
                    open_side: side_clockwise(geometry).is_err(),
                }),
            ))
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
                    u.as_f64().ok_or("spline coordinate is missing")? * MM_PER_METRE,
                    v.as_f64().ok_or("spline coordinate is missing")? * MM_PER_METRE,
                ));
            }
            Ok((
                SolvedGeometry::Nurbs {
                    degree: geometry.get("degree").cloned().unwrap_or(Value::Null),
                    knots: knots.to_vec(),
                    points,
                },
                None,
            ))
        }
        "BTCurveGeometryInterpolatedSpline-116" => {
            Ok((interpolated::curve(entity, geometry)?, None))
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
                    query,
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
    let on_copied_plane = std::cell::Cell::new(false);
    let of_default = std::cell::Cell::new(false);
    let imprinted = matches!(
        super::features::enabled(feature, "disableImprinting"),
        Ok(false)
    );
    let face_edges = std::cell::RefCell::new(Ok(Vec::new()));
    let mut plane = frame(
        feature,
        &|face| {
            let support = inputs.sketched_face_frame(ordinal, feature, face)?;
            if imprinted {
                *face_edges.borrow_mut() = inputs
                    .load(ordinal, feature)
                    .and_then(|state| state.face_edges(face));
            }
            if feature.get("plane").is_some() {
                return Ok(support);
            }
            let Some(stored) = inputs.sketch_plane(native)? else {
                return Ok(support);
            };
            let attached = attachment_frame(&json!({"plane":stored}), &support);
            if !inputs.is_not_default() {
                return Ok(attached?);
            }
            let (frame, moved) = match attached {
                Ok(frame) => (frame, false),
                Err(reason) => (moved_frame(&stored, &support)?.ok_or(reason)?, true),
            };
            let outward = inputs.sketched_face_outward(ordinal, feature, face);
            let (frame, turned) = turned_frame(frame, outward)?;
            of_default.set(moved || turned);
            Ok(frame)
        },
        &|selected| {
            if let Some(frame) = copied_plane_frame(selected, feature, ordinal, inputs)? {
                on_copied_plane.set(true);
                return Ok(frame);
            }
            let frame = history.plane(selected)?;
            created_plane.set(true);
            Ok(frame.json())
        },
    )?;
    if of_default.get() {
        report.push_coded(
            native,
            crate::loss::OnshapeLossCode::SketchPlaneAssumed,
            "the stored sketch frame does not fit the sketched face, and the studio is stored in another configuration than its default one; the frame is moved along its normal onto the face and looks out of the material (ONSHAPE-080)",
        );
    }
    if on_copied_plane.get() {
        report.push_coded(
            native,
            crate::loss::OnshapeLossCode::SketchFaceProducerUnresolved,
            "the sketch lies on a mirrored construction plane; kept the stored sketch plane; placement does not follow edits of the mirror",
        );
    }
    if feature.get("plane").is_none() && created_plane.get() {
        let attachment = inputs.sketch_plane(native).and_then(|stored| {
            let stored = stored.ok_or("the sketch attachment matrix is missing")?;
            attachment_frame(&json!({"plane":stored}), &plane)
        });
        match attachment {
            Ok(stored) => plane = stored,
            Err(reason) => {
                inputs
                    .assumed_sketch_frames
                    .borrow_mut()
                    .insert(sketch_id.as_str().to_owned());
                report.push_coded(
                    native,
                    crate::loss::OnshapeLossCode::SketchPlaneAssumed,
                    format!("{reason}; assumed the support plane's in-plane frame"),
                );
            }
        }
    }
    if imprinted
        && matches!(
            plane_pick(queries(feature, "sketchPlane")?, &|native| history
                .plane(native)
                .is_ok())?,
            PlanePick::Cap
        )
    {
        *face_edges.borrow_mut() =
            Err("the cap face that the sketch lies on has no stored id".into());
    }
    let frame = SketchFrame::from_json(&plane)?;
    frame.value()?;
    let mut loci = BTreeMap::new();
    let mut ambiguous_loci = std::collections::BTreeSet::new();
    let mut entities = Vec::new();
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
                if ambiguous_loci.contains(endpoint) {
                    continue;
                }
                if loci.contains_key(endpoint) {
                    loci.remove(endpoint);
                    ambiguous_loci.insert(endpoint.to_owned());
                    report.push_coded(
                        native,
                        crate::loss::OnshapeLossCode::RecordMalformed,
                        format!(
                            "sketch endpoint id {endpoint} repeats; constraints naming it stay native"
                        ),
                    );
                    continue;
                }
                loci.insert(
                    endpoint.to_owned(),
                    Locus {
                        kind,
                        entity: entity_id.clone(),
                    },
                );
            }
        }
        let (geometry, conic) = match geometry_with_frame(entity) {
            Ok((geometry, conic)) => match geometry.admit() {
                Ok(()) => (geometry, conic),
                Err(reason) => {
                    report.push_coded(
                        native,
                        crate::loss::OnshapeLossCode::SketchGeometryNotSupported,
                        reason.clone(),
                    );
                    (record::native_geometry(&reason), None)
                }
            },
            Err(reason) => {
                report.push_coded(
                    native,
                    crate::loss::OnshapeLossCode::SketchGeometryNotSupported,
                    reason.clone(),
                );
                (record::native_geometry(&reason), None)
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
        if let SolvedGeometry::Text { content, .. } = &geometry {
            report.push_coded(native, crate::loss::OnshapeLossCode::SketchTextAssumed,
                "sketch text uses metres for ascent, ascent as cap height, the baseline vector as the text direction, and fontName as the font");
            let holds = |key| {
                entity.get(key).is_some_and(|value: &Value| {
                    !value.is_null() && value.as_array().is_none_or(|rows| !rows.is_empty())
                })
            };
            for (key, lost) in [
                (
                    "fontName",
                    content.font.is_none()
                        && (holds("fontName") || parameter(entity, "fontName").is_ok()),
                ),
                ("ascent", content.height.is_none() && holds("ascent")),
            ] {
                if lost {
                    report.push_coded(
                        native,
                        crate::loss::OnshapeLossCode::DesignParameterUnprojected,
                        format!(
                            "sketch text {native_entity} field {key} has no projected design field"
                        ),
                    );
                }
            }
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
                    conic: None,
                    geometry: SolvedGeometry::Line {
                        start: point(x * MM_PER_METRE, y * MM_PER_METRE),
                        end: point((x + dx) * MM_PER_METRE, (y + dy) * MM_PER_METRE),
                    },
                });
            }
        }
        entities.push(SolvedEntity {
            id: entity_id,
            construction: super::boolean_field(entity, "isConstruction")?,
            endpoint_refs,
            conic,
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
        feature,
        inputs,
        state: std::cell::OnceCell::new(),
        native,
        ordinal,
        history,
    };
    let outside = Outside::new(&scope, frame)?;
    for (index, constraint) in optional_rows(feature, "constraints")?.iter().enumerate() {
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
                if let Some(parameter) = stated.parameter {
                    staged.parameters.push(parameter);
                }
                sketch.carriers.extend(stated.carrier);
                sketch.relations.extend(stated.relations);
            }
            Err(reason) => {
                match native_row(constraint, native, &loci, &sketch) {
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
            }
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

struct DimensionScope<'a, 'b> {
    feature: &'a Value,
    inputs: &'a topology::Inputs<'b>,
    state: std::cell::OnceCell<Mapping<topology::State>>,
    native: &'a str,
    ordinal: usize,
    history: &'a History,
}

impl DimensionScope<'_, '_> {
    fn state(&self) -> Mapping<&topology::State> {
        self.state
            .get_or_init(|| self.inputs.load(self.ordinal, self.feature))
            .as_ref()
            .map_err(Clone::clone)
    }

    fn maker(&self, id: &str) -> Option<FeatureId> {
        let maker = |body: &String| {
            self.inputs
                .producer(self.ordinal, body, topology::OperandKind::Body)
                .ok()
        };
        let (first, rest) = self.state().ok()?.holders(id).split_first()?;
        let native = maker(first)?;
        rest.iter()
            .all(|body| maker(body).as_ref() == Some(&native))
            .then(|| FeatureId::mint(super::id("feature", &native)).ok())
            .flatten()
    }
}

fn stored_id(query: &Value) -> Mapping<&str> {
    let ids = optional_rows(query, "deterministicIds")?;
    match ids {
        [id] if !super::query::needs_deterministic_ids(query) => id
            .as_str()
            .ok_or_else(|| "a selected id is not a string".into()),
        _ => Err("the external reference does not name one stored part of the model".into()),
    }
}

fn solved_at(
    point: &Locus,
    at: [f64; 3],
    outside: &Outside<'_, '_, '_>,
    entities: &[SolvedEntity],
) -> Mapping<()> {
    let [u, v] = outside.at(at);
    let solved = locus_position(point, entities)?;
    if (solved.u - u).abs() > POINT_U_TOLERANCE || (solved.v - v).abs() > POINT_V_TOLERANCE {
        return Err(
            "the solved sketch does not hold the point at the model geometry the constraint names"
                .into(),
        );
    }
    Ok(())
}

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
        let [start, end] = entity
            .geometry
            .ends()?
            .ok_or("the sketch point's position is missing")?;
        return Ok(if locus.kind == LocusKind::Start {
            start
        } else {
            end
        });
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
fn is_line(id: &SketchEntityId, entities: &[SolvedEntity]) -> bool {
    entities
        .iter()
        .any(|e| e.id == *id && matches!(e.geometry, SolvedGeometry::Line { .. }))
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
pub(super) fn on_sketch_origin(origin: [f64; 2]) -> bool {
    origin[0].abs() <= POINT_U_TOLERANCE && origin[1].abs() <= POINT_V_TOLERANCE
}

pub(super) struct ConstraintOutput {
    pub entities: usize,
    pub constraints: usize,
    pub parameters: usize,
}

#[derive(Clone, Copy, PartialEq, Eq)]
enum ConstraintKind {
    Midpoint,
    Length,
    Distance,
    CenterlineDimension,
    Radius,
    Diameter,
    Angle,
    Horizontal,
    Vertical,
    Fix,
    Parallel,
    Perpendicular,
    Tangent,
    Equal,
    Concentric,
    Coincident,
    Mirror,
    Projected,
}

fn constraint_kind(constraint: &Value) -> Mapping<ConstraintKind> {
    use ConstraintKind as K;
    match text(constraint, "constraintType")? {
        "MIDPOINT" => Ok(K::Midpoint),
        "LENGTH" => Ok(K::Length),
        "DISTANCE" => Ok(K::Distance),
        "CENTERLINE_DIMENSION" => Ok(K::CenterlineDimension),
        "RADIUS" => Ok(K::Radius),
        "DIAMETER" => Ok(K::Diameter),
        "ANGLE" => Ok(K::Angle),
        "HORIZONTAL" => Ok(K::Horizontal),
        "VERTICAL" => Ok(K::Vertical),
        "FIX" => Ok(K::Fix),
        "PARALLEL" => Ok(K::Parallel),
        "PERPENDICULAR" => Ok(K::Perpendicular),
        "TANGENT" => Ok(K::Tangent),
        "EQUAL" => Ok(K::Equal),
        "CONCENTRIC" => Ok(K::Concentric),
        "COINCIDENT" => Ok(K::Coincident),
        "MIRROR" => Ok(K::Mirror),
        "PROJECTED" => Ok(K::Projected),
        kind => Err(format!("{kind} sketch constraints are not supported yet")),
    }
}

pub(super) fn constraint_output(constraint: &Value) -> Mapping<ConstraintOutput> {
    use ConstraintKind as K;
    let (entities, constraints, parameters) = match constraint_kind(constraint)? {
        K::Midpoint => (1, 3, 0),
        K::Length | K::Distance | K::CenterlineDimension | K::Radius | K::Diameter | K::Angle => {
            (0, 1, 1)
        }
        // A projected circle holds its centre and its radius.
        K::Projected => (0, 2, 0),
        _ => (0, 1, 0),
    };
    Ok(ConstraintOutput {
        entities,
        constraints,
        parameters,
    })
}

fn dimension_record(
    dimension: &Value,
    angular: bool,
    (constraint, index): (&str, usize),
    scope: &DimensionScope<'_, '_>,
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
    let ordinal = history
        .parameters
        .len()
        .checked_add(staged.parameters.len())
        .ok_or("the sketch dimension ordinal overflows")?;
    Ok(Parameter {
        id,
        owner: Some(owner),
        name: format!("dimension{ordinal}"),
        dimension: kind,
        value,
        definition: super::expression::definition(dimension, kind, history)?,
        kind: Kind::SketchDimension,
        row: Row::new(dimension, kind, scope.ordinal, index),
    })
}

fn constraint_row(
    (constraint, index): (&Value, usize),
    scope: &DimensionScope<'_, '_>,
    outside: &Outside<'_, '_, '_>,
    loci: &BTreeMap<String, Locus>,
    entities: &[SolvedEntity],
    staged: &Staged,
) -> Mapping<StatedConstraint> {
    let native = scope.native;
    let kind = constraint_kind(constraint)?;
    let native_kind = text(constraint, "constraintType")?;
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
    let aligned = || -> Mapping<(Locus, Option<Aligned>)> {
        let first = locus("localFirst")?;
        if parameter(constraint, "localSecond").is_ok() {
            return Ok((first, Some(Aligned::Locus(locus("localSecond")?))));
        }
        if parameter(constraint, "externalSecond").is_ok() {
            let [query] = queries(constraint, "externalSecond")? else {
                return Err("multiple external constraint references are not supported yet".into());
            };
            if !names_origin(query) {
                return Err("the external point of a horizontal or vertical constraint does not identify the sketch origin".into());
            }
            let origin = outside.aligned_origin(&first, entities, kind)?;
            return Ok((first, Some(Aligned::Outside(origin))));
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
        ConstraintKind::Horizontal => {
            let (of, with) = aligned()?;
            Relation::Horizontal { of, with }
        }
        ConstraintKind::Vertical => {
            let (of, with) = aligned()?;
            Relation::Vertical { of, with }
        }
        ConstraintKind::Fix => Relation::Fixed {
            of: entity("localFirst")?,
        },
        ConstraintKind::Parallel => Relation::Parallel {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        ConstraintKind::Perpendicular => Relation::Perpendicular {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        ConstraintKind::Tangent => Relation::Tangent {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        ConstraintKind::Equal => Relation::Equal {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        ConstraintKind::Concentric => Relation::Concentric {
            first: entity("localFirst")?,
            second: entity("localSecond")?,
        },
        ConstraintKind::Coincident
            if parameter(constraint, "externalSecond").is_ok()
                || parameter(constraint, "externalFirst").is_ok() =>
        {
            let (external, local) = if parameter(constraint, "externalSecond").is_ok() {
                ("externalSecond", "localFirst")
            } else {
                ("externalFirst", "localSecond")
            };
            let [query] = queries(constraint, external)? else {
                return Err("multiple external constraint references are not supported yet".into());
            };
            let place = locus(local)?;
            let vertex = stored_id(query)
                .ok()
                .and_then(|id| Some((id, scope.state().ok()?.vertex(id)?)));
            match vertex {
                Some((id, at)) if locus_position(&place, entities).is_ok() => {
                    solved_at(&place, at, outside, entities)?;
                    Relation::OnModelVertex {
                        point: place,
                        vertex: ModelVertex {
                            id: id.to_owned(),
                            at,
                        },
                        maker: scope.maker(id),
                    }
                }
                _ => Relation::Against(outside.coincident(query, place, entities)?),
            }
        }
        ConstraintKind::Projected => {
            let projection = outside.projection(constraint, locus("localFirst")?, entities)?;
            if let Some(size) = projection.size {
                relations.push(SolvedRelation {
                    id: SketchConstraintId::mint(format!("{}-size", cid.as_str()))
                        .map_err(|_| "the sketch constraint id is not an id")?,
                    constraint_type: native_kind.to_owned(),
                    relation: Relation::Against(size),
                    operands: operands(constraint, loci, None)?,
                });
            }
            Relation::Against(projection.place)
        }
        ConstraintKind::Coincident => Relation::Coincident {
            first: locus("localFirst")?,
            second: locus("localSecond")?,
        },
        ConstraintKind::Mirror if parameter(constraint, "externalMirror").is_ok() => {
            let (first, second) = (locus("localFirst")?, locus("localSecond")?);
            Relation::Against(outside.mirrored(constraint, first, second, entities)?)
        }
        ConstraintKind::Mirror => {
            let axis = entity("localMirror")?;
            if !is_line(&axis, entities) {
                return Err("a mirror constraint needs a line to mirror about".into());
            }
            let (first, second) = (locus("localFirst")?, locus("localSecond")?);
            if first == second {
                return Err("a mirror constraint needs two distinct operands".into());
            }
            let class = |locus: &Locus| match locus.kind {
                LocusKind::Entity => entities
                    .iter()
                    .find(|entity| entity.id == locus.entity)
                    .map(|entity| entity.geometry.kind()),
                _ => Some("point"),
            };
            if class(&first).is_none() || class(&first) != class(&second) {
                return Err("a sketch mirror pairs two points or two curves of one kind".into());
            }
            Relation::Symmetric {
                first,
                second,
                axis,
            }
        }
        ConstraintKind::Midpoint
            if parameter(constraint, "localMidpoint").is_err()
                && (parameter(constraint, "externalEntity1").is_ok()
                    || parameter(constraint, "externalEntity2").is_ok()) =>
        {
            let (external, local) = if parameter(constraint, "externalEntity1").is_ok() {
                ("externalEntity1", "localEntity2")
            } else {
                ("externalEntity2", "localEntity1")
            };
            let [query] = queries(constraint, external)? else {
                return Err("multiple external constraint references are not supported yet".into());
            };
            if !names_origin(query) {
                let point = locus(local)?;
                let edge = scope.state()?.straight_edge(stored_id(query)?).ok_or(
                    "the external reference of a midpoint is neither the sketch origin nor a straight edge of the model; this constraint is not supported yet",
                )?;
                solved_at(&point, edge.interior, outside, entities)?;
                relations.push(SolvedRelation {
                    id: cid,
                    constraint_type: native_kind.to_owned(),
                    relation: Relation::AtModelMidpoint {
                        point,
                        edge: edge.clone(),
                        maker: scope.maker(&edge.edge),
                    },
                    operands: operands(constraint, loci, None)?,
                });
                return Ok(StatedConstraint {
                    carrier,
                    relations,
                    parameter: None,
                });
            }
            let line = entity(local)?;
            if !is_line(&line, entities) {
                return Err("a midpoint carrier must be a line".into());
            }
            let end = |kind| {
                let entity = line.clone();
                locus_position(&Locus { kind, entity }, entities)
            };
            let (a, b) = (end(LocusKind::Start)?, end(LocusKind::End)?);
            let [u, v] = outside.at([0.0; 3]);
            if !on_sketch_origin([u, v]) {
                return Err("the model origin lies off the sketch origin".into());
            }
            if !on_sketch_origin([f64::midpoint(a.u, b.u), f64::midpoint(a.v, b.v)]) {
                return Err(
                    "the line centered on the origin is not centered in the solved sketch".into(),
                );
            }
            Relation::CenteredOnOrigin { line }
        }
        ConstraintKind::Midpoint => {
            if parameter(constraint, "localMidpoint").is_err() {
                let first = locus("localEntity1")?;
                let second = locus("localEntity2")?;
                let (point, line) = if locus_position(&first, entities).is_ok() {
                    (first, second)
                } else {
                    (second, first)
                };
                locus_position(&point, entities)?;
                if line.kind != LocusKind::Entity || !is_line(&line.entity, entities) {
                    return Err("a midpoint carrier must be a line".into());
                }
                relations.push(SolvedRelation {
                    id: cid,
                    constraint_type: native_kind.to_owned(),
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
                conic: None,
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
                    constraint_type: native_kind.to_owned(),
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
                        second: source,
                    },
                });
            }
            Relation::Midpoint {
                point,
                carrier: line,
            }
        }
        ConstraintKind::Length
        | ConstraintKind::Distance
        | ConstraintKind::CenterlineDimension
        | ConstraintKind::Radius
        | ConstraintKind::Diameter
        | ConstraintKind::Angle => {
            if super::boolean_field(constraint, "drivenDimension")? {
                return Err("driven sketch dimensions are not supported yet".into());
            }
            let external = outside.measured(native_kind, constraint, &locus)?;
            let key = match kind {
                ConstraintKind::Length | ConstraintKind::CenterlineDimension => "length",
                ConstraintKind::Distance => "distance",
                ConstraintKind::Radius => "radius",
                ConstraintKind::Diameter => "length",
                _ => "angle",
            };
            let row = parameter(constraint, key).or_else(|reason| {
                if matches!(kind, ConstraintKind::Distance | ConstraintKind::Radius) {
                    return parameter(constraint, "length");
                }
                if kind == ConstraintKind::Diameter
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
                kind == ConstraintKind::Angle,
                (text(constraint, "entityId")?, index),
                scope,
                staged,
            )?;
            let value = dimension.id.clone();
            let stated = dimension.value;
            parameter_record = Some(dimension);
            dimension_row = Some((
                row,
                Operand::Dimension {
                    value: value.clone(),
                    angular: kind == ConstraintKind::Angle,
                },
            ));
            match kind {
                _ if external.is_some() => {
                    let (operand, local, leads) =
                        external.ok_or("the external dimension operand is missing")?;
                    Relation::Against(outside::dimension(
                        native_kind,
                        constraint,
                        (operand, local, leads),
                        (value, stated),
                        entities,
                    )?)
                }
                ConstraintKind::Length => Relation::Length {
                    of: entity("localFirst")?,
                    value,
                },
                ConstraintKind::Distance => 'distance: {
                    let first = locus("localFirst")?;
                    let second = locus("localSecond")?;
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
                    if axis.is_none() {
                        for operand in [&first, &second] {
                            if operand.kind == LocusKind::Entity
                                && (parameter(constraint, "halfSpace0").is_ok()
                                    || parameter(constraint, "halfSpace1").is_ok())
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
                        first,
                        second,
                        value,
                        axis,
                    }
                }
                ConstraintKind::CenterlineDimension => {
                    if value_of(constraint, "direction").is_some_and(|along| along != "MINIMUM") {
                        return Err("a directed centerline dimension is not supported yet".into());
                    }
                    let (first, second) = (locus("localFirst")?, locus("localSecond")?);
                    let (point, line) = if locus_position(&first, entities).is_ok() {
                        (first, second)
                    } else {
                        (second, first)
                    };
                    if locus_position(&point, entities).is_err()
                        || line.kind != LocusKind::Entity
                        || !is_line(&line.entity, entities)
                    {
                        return Err("a centerline dimension needs one point and one line".into());
                    }
                    Relation::DistanceAcross {
                        point,
                        centerline: line.entity,
                        value,
                    }
                }
                ConstraintKind::Angle => Relation::Angle {
                    first: entity("localFirst")?,
                    second: entity("localSecond")?,
                    value,
                },
                ConstraintKind::Radius => Relation::Radius {
                    of: entity("localFirst")?,
                    value,
                },
                _ => Relation::Diameter {
                    of: entity("localFirst")?,
                    value,
                },
            }
        }
    };
    relations.push(SolvedRelation {
        id: cid,
        constraint_type: native_kind.to_owned(),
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
