// SPDX-License-Identifier: Apache-2.0
#![cfg_attr(not(test), deny(clippy::arithmetic_side_effects))]

use cadmpeg_ir::design::ids::FeatureId;
use cadmpeg_ir::design::selection::{NativeOwner, OrderedSelection, PickTarget, Picked};
use cadmpeg_ir::scalar::Angle;

use super::{
    kinds, picks, Construction, ConstructionInput, Context, Datum, DatumElement, FeatureOperation,
    InputReference, InputRole, NativeOptions, PlaneValue, Read, Reading, Refusal, Relation,
    ScalarDimension, Source, Subject,
};
use crate::reader::design::options;
use crate::reader::planes::{self, Target};

const DISPLAY_EXTENT: [&str; 3] = ["size", "width", "height"];

pub(super) fn display_settings(source: &Source<'_>) -> NativeOptions {
    let rows = crate::reader::rows(source.record, "parameters").unwrap_or_default();
    let shown = rows.iter().filter(|row| {
        row["parameterId"]
            .as_str()
            .is_some_and(|key| DISPLAY_EXTENT.contains(&key))
    });
    let lost = options::unstated(shown.clone());
    for key in DISPLAY_EXTENT {
        if !lost.contains(&key) {
            source.usage.account(&[key]);
        }
    }
    options::stored(shown)
}

pub(super) fn project(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<FeatureOperation> {
    super::distinct_parameters(source.record)?;
    let kind = source.tag("cplaneType").unwrap_or("<missing>");
    let result = match helix_point(source, context) {
        Ok(Some(operation)) => Ok(operation),
        Ok(None) => construction(source, context, kind),
        Err(refusal) => Err(refusal),
    };
    result.map_err(|reason| Refusal::form(format!("cplaneType {kind}: {reason}")))
}

fn helix_point(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<Option<FeatureOperation>> {
    if source.tag("cplaneType") != Some("CURVE_POINT") {
        return Ok(None);
    }
    let Some(end) = planes::helix_end(source.record, source.ordinal, context.topology)? else {
        return Ok(None);
    };
    refuse_flips(source)?;
    let id = crate::reader::id("feature", &end.native);
    if !context.seeds.contains(&id) {
        return Err(Refusal::form(
            "the selected helix is not an earlier active feature",
        ));
    }
    let owner = NativeOwner::Feature(FeatureId::mint(id).map_err(|_| "invalid helix feature")?);
    let input = |id: &str, relation| -> Reading<ConstructionInput> {
        let pick = picks::native(id, Some(owner.clone()))?;
        Ok(related(relation, picks::selection(vec![pick])?))
    };
    let inputs = vec![
        input(&end.edge, Relation::Perpendicular)?,
        input(&end.vertex, Relation::Coincident)?,
    ];
    let resolved = plane_value(source)?;
    Ok(Some(datum(source, Construction::new(inputs, resolved))))
}

fn refuse_flips(source: &Source<'_>) -> Reading<()> {
    for flag in ["flipNormal", "flipAlignment"] {
        if source.flag(flag)? {
            return Err(format!("{flag} needs an oriented construction frame").into());
        }
    }
    Ok(())
}

fn related(relation: Relation, picks: OrderedSelection) -> ConstructionInput {
    ConstructionInput {
        role: Some(InputRole {
            subject: Subject::Whole,
            relation,
        }),
        reference: Some(InputReference::Picks(picks)),
        ..ConstructionInput::new()
    }
}

pub(super) fn datum(source: &Source<'_>, plane: Construction<kinds::Plane>) -> FeatureOperation {
    source
        .usage
        .account(&["cplaneType", "entities", "flipNormal", "flipAlignment"]);
    FeatureOperation::Datum(Box::new(Datum {
        source_settings: display_settings(source),
        ..Datum::new(DatumElement::Plane(plane))
    }))
}

fn construction(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    kind: &str,
) -> Reading<FeatureOperation> {
    refuse_flips(source)?;
    let references = context
        .topology
        .plane_references
        .borrow()
        .get(&source.ordinal)
        .cloned()
        .ok_or("the construction needs a source orientation or solution selector")??;
    let operands: Vec<_> = references.iter().map(|reference| reference.kind).collect();
    let mut inputs = Vec::new();
    let angle = if kind == "LINE_ANGLE" {
        let angle = source.quantity("angle", Angle::new)?;
        Some(ScalarDimension::Angle(super::bound(
            source.owned_parameter("Angle"),
            angle,
        )))
    } else {
        None
    };
    for (indices, relation) in roles(kind, &operands)? {
        let picked = indices
            .into_iter()
            .map(|index| target(source, context, &references[index].target))
            .collect::<picks::Mapping<Vec<_>>>()?;
        inputs.push(ConstructionInput {
            value: angle.clone().filter(|_| relation == Relation::Angle),
            ..related(relation, picks::selection(picked)?)
        });
    }
    Ok(datum(
        source,
        Construction::new(inputs, plane_value(source)?),
    ))
}

/// The plane that the history states for the feature.
fn plane_value(source: &Source<'_>) -> Reading<Option<PlaneValue>> {
    match &source.read {
        Read::Plane(plane) => Ok(Some(plane.support.plane()?)),
        _ => Ok(None),
    }
}

/// The pick of one selected reference.
fn target(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    target: &Target,
) -> picks::Mapping<Picked> {
    match target {
        Target::Principal(entity) => Ok(Picked::new(PickTarget::Principal {
            entity: *entity,
            container: None,
        })),
        Target::Datum(feature) => {
            if !context.seeds.contains(feature) {
                return Err("a selected construction plane is not an earlier active feature");
            }
            Ok(Picked::new(PickTarget::Datum {
                feature: FeatureId::mint(feature).map_err(|_| "invalid datum plane feature")?,
                part: None,
            }))
        }
        Target::Sketch {
            sketch,
            entity,
            native,
        } => {
            picks::stated_before(sketch.as_str(), context)?;
            match entity {
                Some(entity) if context.entities.contains_key(entity.as_str()) => {
                    Ok(Picked::new(PickTarget::SketchEntity(entity.clone())))
                }
                _ => picks::native(native, Some(NativeOwner::Sketch(sketch.clone()))),
            }
        }
        Target::Stored(id) => picks::native(
            id,
            source.producer("entities", id).map(NativeOwner::Feature),
        ),
    }
}

fn roles(kind: &str, operands: &[&str]) -> Reading<Vec<(Vec<usize>, Relation)>> {
    if kind == "THREE_POINT" && operands == ["point", "point", "point"] {
        return Ok(vec![
            (vec![0], Relation::Coincident),
            (vec![1], Relation::Coincident),
            (vec![2], Relation::Coincident),
        ]);
    }
    if kind == "MID_PLANE" && operands == ["plane", "plane"] {
        return Ok(vec![(vec![0, 1], Relation::Midway)]);
    }
    if kind == "LINE_ANGLE" {
        return match operands {
            ["line", "plane"] => Ok(vec![
                (vec![0], Relation::Coincident),
                (vec![1], Relation::Angle),
            ]),
            ["plane", "line"] => Ok(vec![
                (vec![0], Relation::Angle),
                (vec![1], Relation::Coincident),
            ]),
            _ => Err("the construction needs one line and one plane".into()),
        };
    }
    let support = match kind {
        "PLANE_POINT" => "plane",
        "LINE_POINT" => "line",
        "CURVE_POINT" => "curve",
        _ => return Err("the construction needs a source orientation or solution selector".into()),
    };
    if operands.len() != 2 {
        return Err("the construction needs one support and one point".into());
    }
    let index = operands
        .iter()
        .position(|operand| *operand == support || kind == "CURVE_POINT" && *operand == "line")
        .ok_or("the construction support kind is unresolved")?;
    let other = 1_usize
        .checked_sub(index)
        .ok_or("the construction point is unresolved")?;
    if operands[other] != "point" {
        return Err("the construction point is unresolved".into());
    }
    Ok(vec![
        (
            vec![index],
            if kind == "PLANE_POINT" {
                Relation::Parallel
            } else {
                Relation::Perpendicular
            },
        ),
        (vec![other], Relation::Coincident),
    ])
}
