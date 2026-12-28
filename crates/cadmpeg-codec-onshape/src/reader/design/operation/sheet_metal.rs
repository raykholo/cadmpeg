// SPDX-License-Identifier: Apache-2.0
//! Stored sheet-metal construction controls.

use std::collections::BTreeMap;

use super::{bound, curve_profile, picks, signed_angle, source_profile, Context, Source};
use crate::loss::OnshapeLossCode;
use crate::reader::features;
use crate::reader::refusal::Reading;
use crate::reader::topology::{EdgeSample, InputState};
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ids::ParameterId;
use cadmpeg_ir::design::ops::sheet_metal::{
    BendAllowance, BendPosition, BendSet, BendSpec, Convert, ConvertFrom, CornerBreak, Flange,
    FlangeHeight, FlangeWidth, HeightDatum, Hem, HemForm, NormalSide, RadiusSide, Relief,
    ReliefShape, SheetMetal, SheetMetalKind, SheetMetalRule,
};
use cadmpeg_ir::scalar::{Angle, FiniteReal, NonNegativeLength, PositiveLength};

/// The sine of a bend angle at or below which the outer faces are parallel and do not meet.
const PARALLEL_FACES_SINE: f64 = 1e-9;
/// How far (mm) a bounding plane may cross beyond an end of the edge, an edge midpoint may leave
/// its chord, and how short the part of the edge between two bounds cannot be.
const BOUND_LENGTH_TOLERANCE: f64 = 1e-6;
/// The largest sine of the angle between an edge and its tangent, or the normal of a bound.
const BOUND_ALIGNMENT_TOLERANCE: f64 = 1e-9;

fn role(key: &str) -> Option<&'static str> {
    Some(match key {
        "thickness" => "Thickness",
        "radius" | "bendRadius" | "innerRadius" => "Radius",
        "kFactor" => "KFactor",
        "minimalClearance" => "MinimalClearance",
        "distance" | "width" => "Distance",
        "length" => "Length",
        "tipGap" => "Gap",
        "angle" | "bendAngle" => "Angle",
        _ => return None,
    })
}

fn assume_controls(source: &Source<'_>) {
    if source.kind() == Some("sheetMetalHem") && source.peek_tag("hemAlignment") == Some("OUTER") {
        source.assume(
            OnshapeLossCode::HemPlacementAssumed,
            "the file does not state how hemAlignment OUTER places the fold; it is read as starting at the selected edge",
        );
    }
    let keys: &[&str] = match source.kind() {
        Some("sheetMetalFlange") => &["isPartialFlange"],
        Some("sheetMetalCornerBreak") if source.peek_tag("blendType") == Some("FILLET") => {
            &["crossSection", "blendControlType", "isAsymmetric"]
        }
        _ => return,
    };
    if keys
        .iter()
        .any(|key| features::parameter(source.record, key).is_err())
    {
        source.assume(
            OnshapeLossCode::SheetMetalControlsAssumed,
            "absent sheet-metal controls are read as full-edge flanges or circular symmetric radius corner breaks",
        );
    }
}

/// The reading of a flange between two bounds that the stored data does not prove.
pub(in crate::reader::design) fn flange_bounds_assumed(
    kind: &SheetMetalKind,
) -> Option<&'static str> {
    matches!(
        kind,
        SheetMetalKind::Flange(Flange {
            width: Some(FlangeWidth::FromEnds { .. }),
            ..
        })
    )
    .then_some(
        "the partial flange is read as covering the edge between its two bounding planes; its setbacks are measured from the stored start and end points of the input edge and do not follow a later change of the edge or the planes (ONSHAPE-053)",
    )
}

/// The setbacks of a partial flange whose two bounds cross its one edge, or `None` for a flange
/// over the whole edge.
fn flange_width(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: Option<&InputState>,
    edges: &[&str],
) -> Reading<Option<FlangeWidth>> {
    if !source.flag("isPartialFlange")? {
        return Ok(None);
    }
    if !source.flag("hasSecondBound")? {
        return Err(
            "isPartialFlange: a single bound does not state which end of the edge the flange keeps"
                .into(),
        );
    }
    for key in ["firstBoundType", "secondBoundType"] {
        if source.tag(key) != Some("UP_TO_ENTITY") {
            return Err(format!(
                "isPartialFlange: {key} is not UP_TO_ENTITY, and the end of the edge that another bound measures from is unproven"
            )
            .into());
        }
    }
    // A switched-on control of a bound, such as an offset, would move the end of the flange.
    let moved = source
        .record
        .get("parameters")
        .and_then(serde_json::Value::as_array)
        .into_iter()
        .flatten()
        .filter(|row| row["value"] == true)
        .filter_map(|row| row["parameterId"].as_str())
        .find(|key| key.starts_with("firstBound") || key.starts_with("secondBound"));
    if let Some(key) = moved {
        return Err(format!("isPartialFlange: the bound control {key} is not read").into());
    }
    let [edge] = edges else {
        return Err("isPartialFlange: bounds of more than one edge are unresolved".into());
    };
    let edge = state
        .and_then(|state| state.samples.iter().find(|sample| sample.edge == *edge))
        .ok_or("isPartialFlange: the input state does not locate the selected edge")?;
    let planes = [
        bounding_plane(source, context, state, "firstBoundingEntity")?,
        bounding_plane(source, context, state, "secondBoundingEntity")?,
    ];
    let (first, second) = setbacks(edge, planes)?;
    // The two bounds are entities, so swapping their order does not move the flange.
    source.usage.account(&[
        "flipFlangeBounds",
        "firstBoundingEntity",
        "secondBoundingEntity",
    ]);
    let setback = |value| {
        NonNegativeLength::new(value)
            .map(|value| bound(None, value))
            .ok_or("isPartialFlange: a setback is not a length")
    };
    Ok(Some(FlangeWidth::FromEnds {
        first: Some(setback(first)?),
        second: Some(setback(second)?),
    }))
}

/// A point and the normal of the construction plane or planar input face that `key` selects.
fn bounding_plane(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: Option<&InputState>,
    key: &'static str,
) -> Reading<([f64; 3], [f64; 3])> {
    if let Some(native) = features::datum_plane(source.record, key)? {
        // Only a plane resolved before this flange is among its producers.
        if source
            .dependencies
            .get(key)
            .is_some_and(|producers| producers.contains_key(&native))
        {
            let frame = context.history.plane(&native)?;
            return Ok((frame.origin, frame.normal));
        }
    }
    let ids = picks::references(source, key)?;
    let face = match ids.as_slice() {
        [id] => state.and_then(|state| {
            state
                .faces
                .iter()
                .find(|face| face.face == *id && face.planar)
        }),
        _ => None,
    };
    face.map(|face| (face.origin, face.direction))
        .ok_or_else(|| {
            format!(
                "isPartialFlange: {key} is neither an earlier construction plane nor a planar face of the input state"
            )
            .into()
        })
}

/// How far the flange stays from the start and from the end of the straight `edge`, where each of
/// `planes`, a point and a normal, crosses the edge at a right angle.
fn setbacks(edge: &EdgeSample, planes: [([f64; 3], [f64; 3]); 2]) -> Reading<(f64, f64)> {
    let sub = |a: [f64; 3], b: [f64; 3]| [a[0] - b[0], a[1] - b[1], a[2] - b[2]];
    let dot = |a: [f64; 3], b: [f64; 3]| a[0] * b[0] + a[1] * b[1] + a[2] * b[2];
    let norm = |a: [f64; 3]| dot(a, a).sqrt();
    let parallel = |a: [f64; 3], b: [f64; 3]| {
        let cross = [
            a[1] * b[2] - a[2] * b[1],
            a[2] * b[0] - a[0] * b[2],
            a[0] * b[1] - a[1] * b[0],
        ];
        norm(cross) <= BOUND_ALIGNMENT_TOLERANCE * norm(a) * norm(b)
    };
    let chord = sub(edge.end, edge.start);
    let length = norm(chord);
    let middle = [0, 1, 2].map(|i| f64::midpoint(edge.start[i], edge.end[i]));
    if !(length > BOUND_LENGTH_TOLERANCE
        && norm(sub(edge.interior, middle)) <= BOUND_LENGTH_TOLERANCE
        && parallel(edge.tangent, chord))
    {
        return Err("isPartialFlange: the selected edge is not a straight line".into());
    }
    let along = chord.map(|value| value / length);
    let mut crossings = [0.0; 2];
    for (crossing, (origin, normal)) in crossings.iter_mut().zip(planes) {
        if !(norm(normal) > 0.0 && parallel(normal, along)) {
            return Err("isPartialFlange: a bound does not cross the edge at a right angle".into());
        }
        let at = dot(normal, sub(origin, edge.start)) / dot(normal, along);
        if !(-BOUND_LENGTH_TOLERANCE..=length + BOUND_LENGTH_TOLERANCE).contains(&at) {
            return Err("isPartialFlange: a bound crosses the line of the edge outside it".into());
        }
        *crossing = at.clamp(0.0, length);
    }
    let [a, b] = crossings;
    if (a - b).abs() <= BOUND_LENGTH_TOLERANCE {
        return Err("isPartialFlange: the two bounds leave no part of the edge".into());
    }
    Ok((a.min(b), length - a.max(b)))
}

/// The readings of a flange that place its faces and its height datum by assumption.
fn flange_placement_assumed(kind: &SheetMetalKind) -> impl Iterator<Item = &'static str> {
    let flange = match kind {
        SheetMetalKind::Flange(flange) => Some(flange),
        _ => None,
    };
    let face = match flange.and_then(|flange| flange.position.as_ref()) {
        Some(BendPosition::MaterialInside) => Some(
            "flangeAlignment OUTER is read as the outer face of the flange on the selected edge (ONSHAPE-4440)",
        ),
        Some(BendPosition::MaterialOutside) => Some(
            "flangeAlignment INNER is read as the inner face of the flange on the selected edge (ONSHAPE-4440)",
        ),
        _ => None,
    };
    let datum = flange
        .is_some_and(|flange| flange.height_datum.is_some())
        .then_some(
        "the distance of a flange is read from the intersection of the outer faces (ONSHAPE-4440)",
    );
    face.into_iter().chain(datum)
}

pub(super) fn project<'a>(
    source: &Source<'a>,
    context: &Context<'_, 'a>,
) -> Reading<FeatureOperation> {
    let positive = |key| {
        source
            .quantity(key, PositiveLength::new)
            .map(|v| bound(role(key).and_then(|role| context.owned(source, role)), v))
    };
    match source.kind() {
        Some("sheetMetalStart") => {
            source.required_flag("oppositeDirection")?;
            off_controls(source, context);
            if source.tag("process") == Some("EXTRUDE") {
                for key in [
                    "oppositeExtrudeDirection",
                    "symmetric",
                    "hasSecondDirection",
                ] {
                    source.required_flag(key)?;
                }
            }
        }
        Some("sheetMetalHem") if source.required_flag("oppositeDirection")? => {
            return Err("oppositeDirection hem placement is unresolved".into());
        }
        _ => {}
    }
    let shared = governing(source, context);
    let rule_id = shared.map(rule_id).transpose()?;
    let kind = match source.kind() {
        Some("sheetMetalStart") if source.tag("process") == Some("THICKEN") => {
            SheetMetalKind::Wall {
                profile: source_profile(source, "regions", context)?,
                thickness: Some(positive("thickness")?),
                side: Some(if source.flag("oppositeDirection")? {
                    NormalSide::Against
                } else {
                    NormalSide::Along
                }),
                rule: rule_id.clone(),
            }
        }
        Some("sheetMetalStart") if source.tag("process") == Some("EXTRUDE") => {
            SheetMetalKind::ContourFlange {
                profile: curve_profile(source, "sketchCurves", context)?,
                edges: None,
                width: None,
                extent: Some({
                    let reversed = source.flag("oppositeExtrudeDirection")?;
                    let end = match source.tag("endBound") {
                        Some("BLIND") => {
                            cadmpeg_ir::design::ops::shared::Limit::Amount(super::signed_length(
                                source,
                                "depth",
                                context.owned(source, "AlongDistance"),
                                false,
                            )?)
                        }
                        Some("THROUGH_ALL") => cadmpeg_ir::design::ops::shared::Limit::ThroughAll,
                        _ => return Err("sheet-metal extrusion bound remains native".into()),
                    };
                    let symmetric = source.flag("symmetric")?;
                    let second = (!symmetric && source.flag("hasSecondDirection")?).then(|| {
                        super::second_end(
                            source,
                            context.owned(source, "AgainstDistance"),
                            reversed,
                        )?
                        .filter(|limit| {
                            !matches!(limit, cadmpeg_ir::design::ops::shared::Limit::Next)
                        })
                        .ok_or_else(|| {
                            super::Refusal::from(
                                "sheet-metal second extrusion bound remains native",
                            )
                        })
                    });
                    let span = features::assemble_extrusion_span(end, symmetric, second)?;
                    if reversed {
                        span.turned()
                    } else {
                        span
                    }
                }),
                thickness: Some(cadmpeg_ir::design::options::Thickness::OneSide {
                    value: Some(positive("thickness")?),
                    side: Some(if source.flag("oppositeDirection")? {
                        cadmpeg_ir::design::options::WallSide::Inside
                    } else {
                        cadmpeg_ir::design::options::WallSide::Outside
                    }),
                }),
                bend: shared_bend(source, context.owned),
                vertex_bends: Vec::new(),
                rule: rule_id.clone(),
            }
        }
        Some("sheetMetalStart") if source.tag("process") == Some("CONVERT") => {
            SheetMetalKind::Convert(conversion(source, context, rule_id.clone())?)
        }
        Some("sheetMetalFlange") => {
            if source.tag("limitType") != Some("BLIND") {
                return Err(
                    "limitType: flange termination target and offset are unresolved".into(),
                );
            }
            if source.tag("angleControlType") != Some("BEND_ANGLE") {
                return Err("angleControlType: flange angle reference is unresolved".into());
            }
            let position = flange_position(source.tag("flangeAlignment"))?;
            let input = context.state(source);
            let ids = picks::references(source, "edges")?;
            let edges = picks::selection(picks::witnessed_picks(
                source,
                "edges",
                &ids,
                input.as_deref(),
                picks::WitnessKind::Edge,
            )?)?;
            let width = flange_width(source, context, input.as_deref(), &ids)?;
            let reverse = source.required_flag("oppositeDirection")?;
            let angle = signed_angle(source, "bendAngle", context.owned(source, "Angle"), reverse)?;

            let bend = source.quantity("bendAngle", Some)?;
            let height_datum =
                (bend.sin().abs() > PARALLEL_FACES_SINE).then_some(HeightDatum::OuterSharp);
            let radius = if source.required_flag("useDefaultRadius")? {
                Some(bound(
                    context.owned(
                        shared.ok_or("shared sheet-metal radius is unresolved")?,
                        "Radius",
                    ),
                    shared
                        .ok_or("shared sheet-metal radius is unresolved")?
                        .quantity_value("radius", NonNegativeLength::new)?,
                ))
            } else {
                Some(bound(
                    context.owned(source, "Radius"),
                    source.quantity("bendRadius", NonNegativeLength::new)?,
                ))
            };
            SheetMetalKind::Flange(Flange {
                height: Some(FlangeHeight::Distance(positive("distance")?)),
                angle: Some(angle),
                width,
                rule: rule_id.clone(),
                height_datum,
                position: Some(position),
                ..Flange::new(
                    edges,
                    BendSpec {
                        radius,
                        radius_side: Some(RadiusSide::Inside),
                        ..BendSpec::new()
                    },
                )
            })
        }
        Some("sheetMetalHem") => {
            let input = context.state(source);
            let ids = picks::references(source, "edges")?;
            let edges = picks::selection(picks::witnessed_picks(
                source,
                "edges",
                &ids,
                input.as_deref(),
                picks::WitnessKind::Edge,
            )?)?;
            let form = hem_form(source, shared, context)?;
            let position = hem_position(source.tag("hemAlignment"))?;
            SheetMetalKind::Hem(Hem {
                position: Some(position),
                rule: rule_id.clone(),
                ..Hem::new(edges, form)
            })
        }
        Some("sheetMetalCornerBreak") => corner_break(source, &positive)?,
        Some("sheetMetalUnfold") => unfold(source, context)?,
        Some("sheetMetalRefold") => SheetMetalKind::Refold {
            bends: Some(BendSet::Selected(picks::selected_in(
                source,
                "toRefold",
                context.state(source).as_deref(),
            )?)),
        },
        _ => {
            return Err("sheet-metal process or operation has no exact construction mapping".into())
        }
    };
    for reading in flange_placement_assumed(&kind) {
        source.assume(OnshapeLossCode::SheetMetalFlangePlacementAssumed, reading);
    }
    assume_controls(source);
    Ok(FeatureOperation::SheetMetal(Box::new(SheetMetal {
        native_options: source.unread(),
        ..SheetMetal::new(kind)
    })))
}

/// Account the controls of a sheet-metal start that store their off value. A
/// `clearance` formula stays reported, because its value can change.
fn off_controls(source: &Source<'_>, context: &Context<'_, '_>) {
    source
        .usage
        .ignore_false(&["bendsIncluded", "flipDirectionUp", "tangentPropagation"]);
    source.usage.ignore_empty_queries(&["bends"]);
    if source.quantities.get("clearance") == Some(&0.0)
        && context.owned(source, "Clearance").is_none()
    {
        source.usage.account(&["clearance"]);
    }
}

/// A corner break of the circular fillet or the equal-offset chamfer form.
fn corner_break(
    source: &Source<'_>,
    positive: &impl Fn(
        &'static str,
    ) -> Reading<cadmpeg_ir::design::dimension::Dimension<PositiveLength>>,
) -> Reading<SheetMetalKind> {
    if source.peek_flag("allowEdgeOverflow")? {
        return Err("allowEdgeOverflow has no corner-break form".into());
    }
    source.usage.account(&["allowEdgeOverflow", "keepEdges"]);
    source.tag("blendType");
    let (shape, size) = if source.quantity_active("radius") {
        if source
            .tag("crossSection")
            .is_some_and(|value| value != "CIRCULAR")
            || source
                .tag("blendControlType")
                .is_some_and(|value| value != "RADIUS")
        {
            return Err("a filleted corner break requires a circular radius form".into());
        }
        if source.flag("isAsymmetric")? {
            return Err("an asymmetric corner break has no corner-break form".into());
        }
        source.usage.account(&[
            "chamferMethod",
            "chamferType",
            "width",
            "width1",
            "width2",
            "angle",
            "filletWidth",
            "otherRadius",
            "flipAsymmetric",
            "oppositeDirection",
            "directionOverrides",
            "rho",
            "magnitude",
        ]);
        (CornerBreak::Round, positive("radius")?)
    } else if source.quantity_active("width") {
        if source.tag("chamferType") != Some("EQUAL_OFFSETS")
            || source.tag("chamferMethod") != Some("FACE_OFFSET")
        {
            return Err("a chamfered corner break requires equal face offsets".into());
        }
        source.usage.account(&[
            "crossSection",
            "blendControlType",
            "radius",
            "isAsymmetric",
            "filletWidth",
            "otherRadius",
            "flipAsymmetric",
            "oppositeDirection",
            "directionOverrides",
            "width1",
            "width2",
            "angle",
            "rho",
            "magnitude",
        ]);
        (CornerBreak::Chamfer, positive("width")?)
    } else {
        return Err("blendType is neither FILLET nor CHAMFER".into());
    };
    Ok(SheetMetalKind::BreakCorner {
        corners: picks::selected(source, "entities")?,
        size: Some(size),
        shape,
    })
}

fn unfold(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<SheetMetalKind> {
    if !source.required_flag("unfoldAll")? {
        return Err("unfoldAll is false; no stored parameter names the bends to unfold".into());
    }
    Ok(SheetMetalKind::Unfold {
        fixed: Some(picks::selected_in(
            source,
            "holdEntity",
            context.state(source).as_deref(),
        )?),
        bends: Some(BendSet::All),
    })
}

fn flange_position(value: Option<&str>) -> Reading<BendPosition> {
    match value {
        Some("INNER") => Ok(BendPosition::MaterialOutside),
        Some("OUTER") => Ok(BendPosition::MaterialInside),
        Some("BEND") => Ok(BendPosition::AtEdge),
        Some("MIDDLE") => Ok(BendPosition::TangentToSide),
        _ => Err("flangeAlignment has no exact bend placement".into()),
    }
}

fn hem_position(value: Option<&str>) -> Reading<BendPosition> {
    match value {
        Some("OUTER") => Ok(BendPosition::AtEdge),
        Some("IN_PLACE") => Ok(BendPosition::TangentToSide),
        _ => Err("hemAlignment has no exact fold placement".into()),
    }
}

fn hem_form(
    source: &Source<'_>,
    shared: Option<&Source<'_>>,
    context: &Context<'_, '_>,
) -> Reading<HemForm> {
    let positive = |key| {
        source
            .quantity(key, PositiveLength::new)
            .map(|v| bound(role(key).and_then(|role| context.owned(source, role)), v))
    };
    let form = match source.tag("hemType") {
        Some("ROLLED") => HemForm::Rolled {
            radius: Some(positive("innerRadius")?),
            angle: Some(bound(
                context.owned(source, "Angle"),
                source.quantity("angle", Angle::new)?,
            )),
        },
        Some("TEAR_DROP") => HemForm::Teardrop {
            radius: Some(positive("innerRadius")?),
            length: Some(positive("length")?),
            gap: Some(if source.required_flag("useMinimalGapForTipGap")? {
                minimal_gap(shared, context)?
            } else {
                positive("tipGap")?
            }),
        },
        Some("STRAIGHT") => {
            if source.required_flag("useMinimalGapForStraight")? {
                return Ok(HemForm::Open {
                    length: Some(positive("length")?),
                    length_basis: None,
                    gap: Some(minimal_gap(shared, context)?),
                });
            }
            if context.owned(source, "Radius").is_some() {
                return Err("explicit straight hem radius requires a scaled gap expression".into());
            }
            let radius = source.quantity("innerRadius", PositiveLength::new)?;
            HemForm::Open {
                length: Some(positive("length")?),
                length_basis: None,
                gap: Some(bound(
                    None,
                    PositiveLength::new(2.0 * radius.get()).ok_or("hem gap overflow")?,
                )),
            }
        }
        _ => return Err("hem type has no construction mapping".into()),
    };
    Ok(form)
}

fn rule_id(source: &Source<'_>) -> Reading<cadmpeg_ir::design::ids::SheetMetalRuleId> {
    cadmpeg_ir::design::ids::SheetMetalRuleId::mint(crate::reader::id(
        "sheet-metal-rule",
        &source.id,
    ))
    .map_err(|_| "invalid sheet-metal rule id".into())
}

fn governing<'c, 'a>(
    source: &'c Source<'a>,
    context: &'c Context<'_, 'a>,
) -> Option<&'c Source<'a>> {
    if source.kind() == Some("sheetMetalStart") {
        return Some(source);
    }
    let mut starts = context.sources.features.iter().filter(|candidate| {
        candidate.ordinal < source.ordinal
            && candidate.kind() == Some("sheetMetalStart")
            && candidate.suppressed != Some(true)
    });
    let first = starts.next()?;
    starts.next().is_none().then_some(first)
}

fn shared_bend(source: &Source<'_>, owned: &BTreeMap<(&str, &str), &ParameterId>) -> BendSpec {
    let param = |role| {
        owned
            .get(&(source.id.as_str(), role))
            .map(|id| (*id).clone())
    };
    BendSpec {
        radius: source
            .quantity("radius", NonNegativeLength::new)
            .ok()
            .map(|v| bound(param("Radius"), v)),
        radius_side: Some(RadiusSide::Inside),
        relief: match source.peek_tag("defaultBendReliefStyle") {
            Some("OBROUND") => {
                source.usage.account(&["defaultBendReliefStyle"]);
                Some(Relief {
                    shape: Some(ReliefShape::Obround),
                    ..Relief::new()
                })
            }
            _ => None,
        },
        ..BendSpec::new()
    }
}

pub(in crate::reader::design) fn rule(
    source: &Source<'_>,
    scope: cadmpeg_ir::ids::ProductDefinitionId,
    owned: &BTreeMap<(&str, &str), &ParameterId>,
) -> Reading<SheetMetalRule> {
    let param = |role| {
        owned
            .get(&(source.id.as_str(), role))
            .map(|id| (*id).clone())
    };
    let by_factor = match features::parameter(source.record, "bendCalculationType") {
        Ok(_) => source.peek_tag("bendCalculationType") == Some("K_FACTOR"),
        Err(_) => true,
    };
    if by_factor {
        source.usage.account(&["bendCalculationType"]);
    }
    Ok(SheetMetalRule {
        thickness: source
            .quantity("thickness", PositiveLength::new)
            .ok()
            .map(|v| bound(param("Thickness"), v)),
        allowance: by_factor
            .then(|| source.quantity("kFactor", FiniteReal::new).ok())
            .flatten()
            .map(|v| BendAllowance::KFactor(bound(param("KFactor"), v))),
        native_options: super::super::options::stored(
            source
                .record
                .get("parameters")
                .and_then(serde_json::Value::as_array)
                .into_iter()
                .flatten()
                .filter(|row| row["parameterId"] == "minimalClearance"),
        ),
        ..SheetMetalRule::new(rule_id(source)?, scope, shared_bend(source, owned))
    })
}

fn minimal_gap(
    shared: Option<&Source<'_>>,
    context: &Context<'_, '_>,
) -> Reading<cadmpeg_ir::design::dimension::Dimension<PositiveLength>> {
    let shared = shared.ok_or("shared minimal clearance is unresolved")?;
    Ok(bound(
        context.owned(shared, "MinimalClearance"),
        shared.quantity_value("minimalClearance", PositiveLength::new)?,
    ))
}

fn conversion(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    rule: Option<cadmpeg_ir::design::ids::SheetMetalRuleId>,
) -> Reading<Convert> {
    Ok(Convert {
        thickness: Some(bound(
            context.owned(source, "Thickness"),
            source.quantity("thickness", PositiveLength::new)?,
        )),
        rule,
        ..Convert::new(
            picks::selected(source, "parts")?,
            picks::selected_in(source, "faces", context.state(source).as_deref())?,
            ConvertFrom::ThinSolid,
            shared_bend(source, context.owned),
        )
    })
}

#[cfg(test)]
mod tests {
    use super::{flange_position, hem_position, BendPosition};
    #[test]
    fn flange_alignment_forms() {
        assert_eq!(
            flange_position(Some("INNER")).unwrap(),
            BendPosition::MaterialOutside
        );
        assert_eq!(
            flange_position(Some("OUTER")).unwrap(),
            BendPosition::MaterialInside
        );
        assert_eq!(flange_position(Some("BEND")).unwrap(), BendPosition::AtEdge);
        assert_eq!(
            flange_position(Some("MIDDLE")).unwrap(),
            BendPosition::TangentToSide
        );
    }

    #[test]
    fn hem_alignment_forms() {
        assert_eq!(hem_position(Some("OUTER")).unwrap(), BendPosition::AtEdge);
        assert_eq!(
            hem_position(Some("IN_PLACE")).unwrap(),
            BendPosition::TangentToSide
        );
        assert!(hem_position(Some("MIDDLE")).is_err());
        assert!(hem_position(None).is_err());
    }
}
