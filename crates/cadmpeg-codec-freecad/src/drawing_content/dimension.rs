// SPDX-License-Identifier: Apache-2.0
//! Exact dimension measurements from persisted reference geometry.

use cadmpeg_core::decode::{DecodeContext, View};
use cadmpeg_core::CodecError;

use cadmpeg_ir::drawings::DrawingDefinition;
use cadmpeg_ir::ids::Identity;
use cadmpeg_ir::math::{Point3, Vector3};
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::FiniteReal;
use cadmpeg_ir::transform::Transform;
use cadmpeg_ir::units::FiniteVector;
use std::collections::{BTreeMap, BTreeSet};

use super::angle::EquallyFar;
use super::reference::saved_arc;
use super::{angle, property, Properties};
use crate::annotation::{dimension_type, enumeration_entry, enumeration_property, DimensionType};
use crate::brep::{
    parse_reference_payload, Tables, TextCurve, TextEdgeRepresentation, TextTShapeGeometry,
};
use crate::facts::attribute;
use crate::loss::FreecadLossCode;
use crate::native::{AnnotationRuntimeType, ObjectRecord};

/// The rounding that a saved rotation and its directions carry.
const PLACEMENT_TOLERANCE: f64 = 1.0e-12;

/// What a dimension's saved reference geometry states: the value the
/// dimension measures, its end anchors in the frame of its view, and the
/// vertex of an angle in that frame.
pub(crate) struct Measurement {
    pub(crate) value: Option<FiniteReal>,
    pub(crate) anchors: Vec<FiniteVector<2>>,
    pub(crate) apex: Option<FiniteVector<2>>,
    /// Why a part of this is left unstated, each reason for a loss note.
    unstated: Vec<&'static str>,
}

const NO_AXIS_DISTANCE: &str = "the view's Rotation is not zero or is not stated, so the saved \
     reference geometry states no horizontal or vertical distance";

const NO_TURNED_FRAME: &str = "the view is turned and ProgramVersion states no release from 1.0 \
     on, so the frame of its saved geometry is not established and no anchors are stated";

/// Measures the dimensions whose saved reference geometry is that of their
/// view's current sources, by object id.
pub(super) fn measure(
    ctx: &DecodeContext<'_>,
    ir: &cadmpeg_ir::CadIr,
    objects: &[ObjectRecord],
    properties: &Properties<'_>,
    entries: &BTreeMap<String, View<'_>>,
    program_version: Option<&str>,
    losses: &mut Vec<LossNote>,
) -> Result<BTreeMap<String, Measurement>, CodecError> {
    let mut measurements = BTreeMap::new();
    let dimensions = objects
        .iter()
        .filter(|object| {
            AnnotationRuntimeType::from_label(&object.type_name)
                .is_some_and(AnnotationRuntimeType::is_dimension)
        })
        .collect::<Vec<_>>();
    if dimensions.is_empty() {
        return Ok(measurements);
    }
    let since_1_0 = program_version
        .and_then(crate::design::freecad_program_version)
        .is_some_and(|program| program >= (1, 0));
    let measures = measure_views(ir, objects, properties, since_1_0)?;
    let sources = super::reference::Sources::new(
        &ir.geometry.curves,
        &ir.geometry.edges,
        &ir.geometry.vertices,
        &ir.geometry.points,
        &ir.geometry.surfaces,
        &ir.geometry.faces,
        ir.geometry
            .bodies
            .iter()
            .all(|body| body.transform.is_none()),
    );
    for object in dimensions {
        let owner = object.id().as_str();
        if property(properties, owner, "SavedGeometry")?
            .is_some_and(|saved| empty_cache(saved, entries))
        {
            continue;
        }
        if object.type_name != "TechDraw::DrawViewDimension" {
            losses.push(
                FreecadLossCode::DrawingDimensionGeometryNotTransferred.note(format!(
                    "{owner}: dimension family has no admitted measurement or reference anchors"
                )),
            );
            continue;
        }
        let owned = properties.get(owner).map_or(&[][..], Vec::as_slice);
        let kind = dimension_type(ctx, owned)?;
        match exact_reference(ctx, &measures, properties, owner, entries, &kind, &sources) {
            Ok(Some(Ok(measurement))) => {
                losses.extend(measurement.unstated.iter().map(|reason| {
                    FreecadLossCode::DrawingDimensionGeometryNotTransferred
                        .note(format!("{owner}: {reason}"))
                }));
                measurements.insert(owner.to_owned(), measurement);
            }
            Ok(Some(Err(EquallyFar))) => losses.push(
                FreecadLossCode::DrawingDimensionGeometryNotTransferred.note(format!(
                    "{owner}: the saved reference geometry states no value and no anchors: a \
                     segment's ends are equally far from where the lines meet, so either side \
                     of it could be the arm of the angle"
                )),
            ),
            Ok(None) => losses.push(
                FreecadLossCode::DrawingDimensionGeometryNotTransferred.note(format!(
                    "{owner}: the saved reference geometry states no value and no anchors"
                )),
            ),
            Err(CodecError::ResourceLimit(error)) => return Err(CodecError::ResourceLimit(error)),
            Err(error) => losses.push(
                FreecadLossCode::DrawingDimensionGeometryNotTransferred.note(format!(
                    "{owner}: saved reference geometry is invalid: {error}"
                )),
            ),
        }
    }
    Ok(measurements)
}

fn empty_cache(
    saved: &crate::native::PropertyRecord,
    entries: &BTreeMap<String, View<'_>>,
) -> bool {
    saved.type_name == "Part::PropertyTopoShapeList"
        && saved.side_entries().iter().all(|name| {
            entries
                .get(name.as_str())
                .and_then(|view| std::str::from_utf8(view.window()).ok())
                .and_then(|text| text.split_once("TShapes"))
                .is_some_and(|(_, tail)| tail.split_whitespace().eq(["0", "*"]))
        })
}

struct MeasureView {
    direction: cadmpeg_ir::units::NonzeroVector<3>,
    x_direction: cadmpeg_ir::units::NonzeroVector<3>,
    upright: bool,
    /// Whether the saved geometry is known to be in the frame of the view
    /// before its Rotation.
    frame_known: bool,
}

/// The `TechDraw::DrawViewPart` views by object.
fn measure_views(
    ir: &cadmpeg_ir::CadIr,
    objects: &[ObjectRecord],
    properties: &Properties<'_>,
    since_1_0: bool,
) -> Result<BTreeMap<String, MeasureView>, CodecError> {
    let parts = objects
        .iter()
        .filter(|object| object.type_name == "TechDraw::DrawViewPart")
        .map(|object| object.id().as_str())
        .collect::<BTreeSet<_>>();
    let mut views = BTreeMap::new();
    for drawing in &ir.model.drawings {
        let DrawingDefinition::View(view) = &drawing.definition else {
            continue;
        };
        let Some(object) = drawing.native_ref.as_ref().map(Identity::as_str) else {
            continue;
        };
        let (Some(direction), Some(x_direction)) = (view.direction, view.x_direction) else {
            continue;
        };
        if !parts.contains(object) {
            continue;
        }
        let rotation = property(properties, object, "Rotation")?
            .and_then(|property| attribute(property, "Float"))
            .and_then(|text| text.parse::<f64>().ok());
        let turn = rotation.map(|degrees| degrees.rem_euclid(360.0));
        views.insert(
            object.to_owned(),
            MeasureView {
                direction,
                x_direction,
                upright: turn == Some(0.0),
                frame_known: since_1_0 || turn.is_none_or(|turn| turn == 0.0),
            },
        );
    }
    Ok(views)
}

fn exact_reference(
    ctx: &DecodeContext<'_>,
    measures: &BTreeMap<String, MeasureView>,
    properties: &Properties<'_>,
    owner: &str,
    entries: &BTreeMap<String, cadmpeg_core::decode::View<'_>>,
    kind: &DimensionType,
    sources: &super::reference::Sources<'_>,
) -> Result<Option<Result<Measurement, EquallyFar>>, CodecError> {
    let owned = properties.get(owner).map_or(&[][..], Vec::as_slice);
    let measure = enumeration_property(ctx, owned, "MeasureType")?;
    if enumeration_entry(measure.as_ref(), &["True", "Projected"]) != Some("Projected") {
        return Ok(None);
    }
    let Some(reference) = property(properties, owner, "References2D")? else {
        return Ok(None);
    };
    let (element, required_references) = match kind {
        DimensionType::Angle => ("Edge", 2),
        DimensionType::Angle3Pt => ("Vertex", 3),
        _ => ("Edge", 1),
    };
    let Some(Some(link)) = reference.links().first() else {
        return Ok(None);
    };
    let mut count = 0_usize;
    let mut selectors = Vec::new();
    for target in reference.links() {
        let Some(target) = target else {
            return Ok(None);
        };
        if target.document().is_some() || target.object() != link.object() {
            return Ok(None);
        }
        if target.subelements().iter().any(|name| {
            name.strip_prefix(element)
                .is_none_or(|index| index.parse::<usize>().is_err())
        }) {
            return Ok(None);
        }
        let Some(total) = count.checked_add(target.subelements().len()) else {
            return Ok(None);
        };
        count = total;
        selectors.extend(target.subelements().iter().map(String::as_str));
    }
    if reference.type_name != "App::PropertyLinkSubList" || count != required_references {
        return Ok(None);
    }
    let Some(object) = link.object() else {
        return Ok(None);
    };
    let Some(view) = measures.get(object) else {
        return Ok(None);
    };
    if !is_false(properties, object, "Perspective")? {
        return Ok(None);
    }
    let Some(saved) = property(properties, owner, "SavedGeometry")? else {
        return Ok(None);
    };
    if saved.type_name != "Part::PropertyTopoShapeList" {
        return Ok(None);
    }
    let mut payloads = Vec::new();
    for name in saved.side_entries() {
        let Some(view) = entries.get(name) else {
            return Ok(None);
        };
        payloads.push(parse_reference_payload(name, *view)?);
    }
    let mut curves = Vec::new();
    let mut vertices = Vec::new();
    for payload in &payloads {
        let Some(tables) = Tables::from_shape(payload) else {
            return Ok(None);
        };
        let [root_use] = tables.roots else {
            return Ok(None);
        };
        // The saved geometry is in the frame of the view before its rotation.
        // A turned view states an edge in the turned frame, and the location
        // of its root turns it back.
        let placement = root_use.location.resolve(tables.locations)?;
        if !in_view_plane(&placement) {
            return Ok(None);
        }
        let root = tables.tshapes.resolve(root_use.shape)?;
        let representations = match &root.geometry {
            TextTShapeGeometry::Vertex { point, .. } => {
                let Some(point) = placement.apply_point(point.get()) else {
                    return Ok(None);
                };
                let point = point.get();
                if point.z != 0.0 {
                    return Ok(None);
                }
                vertices.push([point.x, point.y]);
                continue;
            }
            TextTShapeGeometry::Edge {
                degenerated: false,
                representations,
                ..
            } => representations,
            _ => return Ok(None),
        };
        let [TextEdgeRepresentation::Curve3d {
            curve,
            location: 0,
            parameter_range,
        }] = representations.as_slice()
        else {
            return Ok(None);
        };
        let Some(curve) = curve
            .checked_sub(1)
            .and_then(|index| tables.curves.get(index))
        else {
            return Ok(None);
        };
        let Some(curve) = placed(curve, &placement) else {
            return Ok(None);
        };
        curves.push((curve, *parameter_range));
    }
    let Some(source) = property(properties, object, "Source")? else {
        return Ok(None);
    };
    let Some(owners) = source
        .links()
        .iter()
        .map(|link| {
            link.as_ref()
                .filter(|link| link.document().is_none() && link.subelements().is_empty())
                .and_then(crate::native::LinkTarget::object)
        })
        .collect::<Option<Vec<_>>>()
    else {
        return Ok(None);
    };
    let Some(projection) = sources.project(&view.direction, &view.x_direction, &owners) else {
        return Ok(None);
    };
    let (found, other) = if element == "Vertex" {
        (vertices.len(), curves.len())
    } else {
        (curves.len(), vertices.len())
    };
    if found != selectors.len()
        || other != 0
        || curves
            .iter()
            .any(|(curve, range)| !projection.contains(curve, *range))
        || vertices.iter().any(|vertex| !projection.has_end(*vertex))
    {
        return Ok(None);
    }
    if *kind == DimensionType::Angle3Pt {
        let [first, apex, third] = vertices.as_slice() else {
            return Ok(None);
        };
        return Ok(angle::at_point([*first, *apex, *third])
            .map(angular)
            .map(|measurement| Ok(qualified(measurement, kind, view))));
    }
    let anchors = |points: [[f64; 2]; 2]| {
        points
            .map(flip)
            .into_iter()
            .collect::<Option<Vec<_>>>()
            .unwrap_or_default()
    };
    let measured = match (kind, curves.as_slice()) {
        (
            DimensionType::Distance | DimensionType::DistanceX | DimensionType::DistanceY,
            [(TextCurve::Line { origin, direction }, range)],
        ) => {
            let origin = origin.get();
            let direction = direction.get();
            if origin.z != 0.0 || direction.z != 0.0 {
                return Ok(None);
            }
            let points = segment(origin, direction, *range);
            let delta = [points[1][0] - points[0][0], points[1][1] - points[0][1]];
            let value = match kind {
                DimensionType::Distance => Some(delta[0].hypot(delta[1])),
                DimensionType::DistanceX if view.upright => Some(delta[0].abs()),
                DimensionType::DistanceY if view.upright => Some(delta[1].abs()),
                _ => None,
            };
            Some(Measurement {
                value: value.and_then(FiniteReal::new),
                anchors: anchors(points),
                apex: None,
                unstated: Vec::new(),
            })
        }
        (
            DimensionType::Radius | DimensionType::Diameter,
            [(
                TextCurve::Circle {
                    center,
                    axis,
                    ref_direction,
                    radius,
                },
                range,
            )],
        ) => {
            let center = center.get();
            let axis = axis.get();
            let direction = ref_direction.get();
            if center.z != 0.0
                || axis.x != 0.0
                || axis.y != 0.0
                || axis.z.abs() != 1.0
                || direction.z != 0.0
                || (direction.x.hypot(direction.y) - 1.0).abs() > PLACEMENT_TOLERANCE
                || radius.get() <= 0.0
            {
                return Ok(None);
            }
            let center = [center.x, center.y];
            let range = range.map(FiniteReal::get);
            let arc = saved_arc(
                center,
                radius.get(),
                axis.z,
                [direction.x, direction.y],
                range,
            );
            let toward = match &arc {
                Some(arc) => Some(arc.middle),
                None if range == [0.0, std::f64::consts::TAU] => Some([direction.x, direction.y]),
                None => None,
            };
            let ends = toward.map(|[x, y]| {
                let delta = [radius.get() * x, radius.get() * y];
                let first = if *kind == DimensionType::Diameter {
                    [center[0] - delta[0], center[1] - delta[1]]
                } else {
                    center
                };
                [first, [center[0] + delta[0], center[1] + delta[1]]]
            });
            let value = if *kind == DimensionType::Diameter {
                2.0 * radius.get()
            } else {
                radius.get()
            };
            Some(Measurement {
                value: FiniteReal::new(value),
                anchors: ends.map(anchors).unwrap_or_default(),
                apex: None,
                unstated: Vec::new(),
            })
        }
        (
            DimensionType::Angle,
            [(
                TextCurve::Line {
                    origin: first_origin,
                    direction: first,
                },
                first_range,
            ), (
                TextCurve::Line {
                    origin: second_origin,
                    direction: second,
                },
                second_range,
            )],
        ) => {
            let (first_origin, first) = (first_origin.get(), first.get());
            let (second_origin, second) = (second_origin.get(), second.get());
            if first_origin.z != 0.0 || first.z != 0.0 || second_origin.z != 0.0 || second.z != 0.0
            {
                return Ok(None);
            }
            match angle::between_lines(
                segment(first_origin, first, *first_range),
                segment(second_origin, second, *second_range),
            ) {
                Ok(angle) => angle.map(angular),
                Err(tie) => return Ok(Some(Err(tie))),
            }
        }
        _ => None,
    };
    Ok(measured.map(|measurement| Ok(qualified(measurement, kind, view))))
}

/// Takes from `measurement` what its view does not let it state.
fn qualified(
    mut measurement: Measurement,
    kind: &DimensionType,
    view: &MeasureView,
) -> Measurement {
    if matches!(kind, DimensionType::DistanceX | DimensionType::DistanceY) && !view.upright {
        measurement.unstated.push(NO_AXIS_DISTANCE);
    }
    if !view.frame_known && !measurement.anchors.is_empty() {
        measurement.anchors.clear();
        measurement.apex = None;
        measurement.unstated.push(NO_TURNED_FRAME);
    }
    measurement
}

/// Whether `placement` turns the view plane about its origin and keeps it.
fn in_view_plane(placement: &Transform) -> bool {
    let [across, up, out] = placement.affine_rows();
    out == [0.0, 0.0, 1.0, 0.0]
        && [across[2], across[3], up[2], up[3]] == [0.0; 4]
        && (across[0] - up[1]).abs() <= PLACEMENT_TOLERANCE
        && (across[1] + up[0]).abs() <= PLACEMENT_TOLERANCE
        && (across[0].hypot(up[0]) - 1.0).abs() <= PLACEMENT_TOLERANCE
}

/// A saved curve where `placement` puts it. A curve that stays in place keeps
/// its stored numbers.
fn placed(curve: &TextCurve, placement: &Transform) -> Option<TextCurve> {
    if *placement == Transform::identity() {
        return Some(curve.clone());
    }
    match curve {
        TextCurve::Line { origin, direction } => Some(TextCurve::Line {
            origin: placement.apply_point(origin.get())?,
            direction: placement.apply_vector(direction.get())?,
        }),
        TextCurve::Circle {
            center,
            axis,
            ref_direction,
            radius,
        } => Some(TextCurve::Circle {
            center: placement.apply_point(center.get())?,
            axis: placement.apply_vector(axis.get())?,
            ref_direction: placement.apply_vector(ref_direction.get())?,
            radius: *radius,
        }),
        _ => None,
    }
}

/// A saved point in the frame of its view, whose y axis is up.
fn flip([x, y]: [f64; 2]) -> Option<FiniteVector<2>> {
    FiniteVector::new([x, -y])
}

fn segment(origin: Point3, direction: Vector3, range: [FiniteReal; 2]) -> [[f64; 2]; 2] {
    range.map(|parameter| {
        [
            origin.x + direction.x * parameter.get(),
            origin.y + direction.y * parameter.get(),
        ]
    })
}

fn angular(angle: angle::Angle) -> Measurement {
    let anchors = angle
        .arms
        .map(flip)
        .into_iter()
        .collect::<Option<Vec<_>>>()
        .unwrap_or_default();
    Measurement {
        value: FiniteReal::new(angle.value),
        apex: flip(angle.apex).filter(|_| !anchors.is_empty()),
        anchors,
        unstated: Vec::new(),
    }
}

fn is_false(properties: &Properties<'_>, owner: &str, name: &str) -> Result<bool, CodecError> {
    let Some(property) = property(properties, owner, name)? else {
        return Ok(false);
    };
    let [value] = property.values() else {
        return Ok(false);
    };
    Ok(property.type_name == "App::PropertyBool"
        && value.tag == "Bool"
        && value.attributes.len() == 1
        && value
            .attributes
            .get("value")
            .is_some_and(|value| value == "false")
        && value
            .text
            .as_ref()
            .is_none_or(|text| text.trim().is_empty()))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn a_root_location_is_admitted_only_as_a_turn_about_the_view_axis() {
        let admitted = |rows| in_view_plane(&Transform::affine(rows).unwrap());
        let (sine, cosine) = 30.0_f64.to_radians().sin_cos();
        let turn = [
            [cosine, -sine, 0.0, 0.0],
            [sine, cosine, 0.0, 0.0],
            [0.0, 0.0, 1.0, 0.0],
        ];
        assert!(admitted(turn));
        // Reflected.
        assert!(!admitted([
            [1.0, 0.0, 0.0, 0.0],
            [0.0, -1.0, 0.0, 0.0],
            [0.0, 0.0, 1.0, 0.0],
        ]));
        // Tilted about X.
        assert!(!admitted([
            [1.0, 0.0, 0.0, 0.0],
            [0.0, cosine, -sine, 0.0],
            [0.0, sine, cosine, 0.0],
        ]));
        // Translated.
        let mut moved = turn;
        moved[0][3] = 1.0;
        assert!(!admitted(moved));
        // Scaled.
        assert!(!admitted([
            [2.0, 0.0, 0.0, 0.0],
            [0.0, 2.0, 0.0, 0.0],
            [0.0, 0.0, 1.0, 0.0],
        ]));
    }
}
