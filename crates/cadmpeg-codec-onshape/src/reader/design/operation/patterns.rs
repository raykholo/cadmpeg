// SPDX-License-Identifier: Apache-2.0
//! Linear, circular, and curve Part Studio patterns.

use super::{
    axis_construction, bound, features, kinds, picks, selection, Angle, Construction, Context,
    Dimension, FeatureOperation, FiniteVector3, Length, PickTarget, Reading, Source, UnitVector3,
    Value,
};
use crate::reader::selection::Entities;
use crate::reader::topology::InputState;
use cadmpeg_ir::design::ops::body::{Pattern, PatternInstances, PatternMethod, PatternSeeds};
use cadmpeg_ir::design::ops::shared::{
    CircularLayout, InstanceOrientation, LinearLayout, LinearRun, PatternLayout, PatternRun,
    RunSides, Spacing,
};
use cadmpeg_ir::design::selection::{OrderedSelection, Picked};

/// The reading of a curve pattern's direction, which the source does not store.
pub(super) const PATH_DIRECTION: &str = "the curve pattern stores no path direction; the run is read from the free end of the first selected curve, or along that curve on a closed or one-curve path, and the instances move from the start of the path";

pub(super) fn project(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<FeatureOperation> {
    let seeds = seeds(source, context, || context.state(source))?;
    let layout = if source.kind() == Some("linearPattern") {
        let first = linear(source, context, false)?;
        let second = if source.flag("hasSecondDir")? {
            Some(linear(source, context, true)?)
        } else {
            None
        };
        PatternLayout::Linear(LinearLayout {
            seed_only: second.as_ref().map(|_| Dimension::Literal(false)),
            second,
            ..LinearLayout::new(first)
        })
    } else {
        let angle = source.quantity("angle", Angle::new)?;
        let equal = source.required_flag("equalSpace")?;
        let full_turn = equal && features::is_full_turn(angle.get());
        let drawn = features::sketch_axis(source.record, &context.topology.sketches.borrow());
        let axis = drawn.or_else(|_| {
            let state = features::load(context.topology, source.ordinal, source.record)?;
            if full_turn {
                state.full_turn_axis(source.record, "axis")
            } else {
                state.axis(source.record, "axis")
            }
        })?;
        source.usage.account(&["axis"]);
        source.usage.ignore_false(&["skipInstances"]);
        let count = count(source, "instanceCount")?;
        if source.flag("isCentered")? {
            return Err(super::Refusal::new(
                super::Cause::CenteredPattern,
                "centered pattern count and extent are unresolved",
            ));
        }
        let count = Some(bound(source.owned_parameter("Count"), count));
        let angle = Some(bound(source.owned_parameter("Angle"), angle));
        let spacing = if equal {
            Spacing::Span { count, span: angle }
        } else {
            Spacing::Pitch {
                count,
                pitch: angle,
            }
        };
        let in_sketch = axis.line.is_some();
        let mut axis = axis_construction(&axis)?;
        if !in_sketch {
            axis.inputs = inputs(source, "axis")?;
        }
        if source.flag("oppositeDirection")? {
            axis = axis.flipped(Dimension::Literal(true));
        }
        PatternLayout::Circular(CircularLayout {
            orientation: Some(InstanceOrientation::Follow),
            ..CircularLayout::new(axis, PatternRun::new(spacing, Some(RunSides::One)))
        })
    };
    Ok(pattern(seeds, layout))
}

fn seeds(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: impl Fn() -> Option<std::rc::Rc<InputState>>,
) -> Reading<PatternSeeds> {
    let kind = source
        .tag("patternType")
        .ok_or_else(|| absent("patternType"))?;
    let seeds = match kind {
        "PART" if source.kind() == Some("curvePattern") => curve_bodies(source)?,
        "PART" => {
            match source.tag("operationType").ok_or_else(|| absent("operationType"))? {
                    "NEW" => {},
                    "ADD" if empty_merge_scope(source) => {
                        source.usage.account(&["defaultScope", "booleanScope"]);
                    }
                    "ADD" => return Err("PART ADD requires a merge scope that PatternSeeds::Bodies cannot state".into()),
                    "REMOVE" => return Err("PART REMOVE requires a cut that PatternSeeds::Bodies cannot state".into()),
                    "INTERSECT" => return Err("PART INTERSECT requires an intersection that PatternSeeds::Bodies cannot state".into()),
                    _ => return Err("unknown part pattern operationType".into()),
            }
            PatternSeeds::Bodies {
                bodies: picks::selected(source, "entities")?,
                join: Some(false),
            }
        }
        "FACE" => {
            let key = if crate::reader::rows(source.record, "parameters")?
                .iter()
                .any(|row| row.get("parameterId").and_then(Value::as_str) == Some("faces"))
            {
                "faces"
            } else {
                "entities"
            };
            PatternSeeds::Faces(picks::selected_in(source, key, state().as_deref())?)
        }
        "FEATURE" => {
            let seeds = feature_seeds(source, context)?;
            if crate::reader::rows(source.record, "parameters")?
                .iter()
                .any(|row| {
                    row.get("parameterId").and_then(Value::as_str) == Some("fullFeaturePattern")
                })
                && source.peek_flag("fullFeaturePattern")?
            {
                source.usage.account(&["fullFeaturePattern"]);
            }
            seeds
        }
        _ => return Err("unknown patternType".into()),
    };
    account_unused_seeds(source, kind);
    Ok(seeds)
}

/// Accounts for the rows that only another `patternType` than `kind` reads.
pub(super) fn account_unused_seeds(source: &Source<'_>, kind: &str) {
    source.usage.account(match kind {
        "PART" => &["faces", "instanceFunction"],
        "FACE" => &["entities", "instanceFunction"],
        _ => &["entities", "faces"],
    });
    if kind != "FEATURE" {
        source.usage.ignore_false(&["fullFeaturePattern"]);
    }
    if source.tag("operationType").is_none_or(|tag| tag == "NEW") {
        source.usage.account(&["operationType", "defaultScope"]);
        if kind == "PART" {
            source.usage.account(&["booleanScope"]);
        } else {
            source.usage.ignore_empty_queries(&["booleanScope"]);
        }
    }
}

/// The seed bodies of a curve pattern. `join` states a merge of each copy with
/// its seed, so an ADD reads where its scope is the one seed body or no body.
fn curve_bodies(source: &Source<'_>) -> Reading<PatternSeeds> {
    let join = match source
        .tag("operationType")
        .ok_or_else(|| absent("operationType"))?
    {
        "NEW" => {
            source.usage.account(&["defaultScope", "booleanScope"]);
            false
        }
        "ADD" if empty_merge_scope(source) => {
            source.usage.account(&["defaultScope", "booleanScope"]);
            false
        }
        "ADD" if merge_scope_is_the_seed(source)? => {
            source.usage.account(&["defaultScope", "booleanScope"]);
            true
        }
        "ADD" => {
            return Err(
                "PART ADD requires a merge scope that PatternSeeds::Bodies cannot state".into(),
            )
        }
        "REMOVE" => {
            return Err("PART REMOVE requires a cut that PatternSeeds::Bodies cannot state".into())
        }
        "INTERSECT" => {
            return Err(
                "PART INTERSECT requires an intersection that PatternSeeds::Bodies cannot state"
                    .into(),
            )
        }
        _ => return Err("unknown part pattern operationType".into()),
    };
    Ok(PatternSeeds::Bodies {
        bodies: picks::selected(source, "entities")?,
        join: Some(join),
    })
}

/// Whether the one seed body is the whole stated merge scope.
fn merge_scope_is_the_seed(source: &Source<'_>) -> Reading<bool> {
    let explicit = features::parameter(source.record, "defaultScope")
        .is_ok_and(|row| row.get("value").and_then(Value::as_bool) == Some(false));
    let unread = features::parameter(source.record, "booleanScope")
        .is_ok_and(crate::reader::query::has_unresolved_ids);
    if !explicit || unread || features::parameter(source.record, "booleanScope").is_err() {
        return Ok(false);
    }
    let seeds = picks::ids(source, "entities")?;
    let scope = picks::ids(source, "booleanScope")?;
    Ok(seeds.len() == 1 && seeds == scope)
}

/// A curve pattern: instances at arc-length steps along a path, turning with it.
pub(super) fn curve(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<FeatureOperation> {
    let loaded = std::cell::OnceCell::new();
    let state = || loaded.get_or_init(|| context.state(source)).clone();
    let seeds = seeds(source, context, state)?;
    let path = curve_path(source, context, state)?;
    let distance = match source
        .tag("spacingType")
        .ok_or_else(|| absent("spacingType"))?
    {
        "DISTANCE" => source.quantity("distance", |value| {
            (value > 0.0).then(|| Length::new(value)).flatten()
        })?,
        other => return Err(format!("curve pattern spacingType {other} is not read").into()),
    };
    let orientation = match source
        .tag("orientationType")
        .ok_or_else(|| absent("orientationType"))?
    {
        "DEFAULT" => InstanceOrientation::Follow,
        other => return Err(format!("curve pattern orientationType {other} is not read").into()),
    };
    if features::parameter(source.record, "skipInstances").is_ok()
        && source.flag("skipInstances")?
    {
        return Err("skipped curve pattern instances are not read".into());
    }
    source.usage.account(&["skippedInstances"]);
    source.usage.ignore_false(&["fullFeaturePattern"]);
    source.usage.ignore_empty_queries(&["faces", "lockedFaces"]);
    let count = count(source, "instanceCount")?;
    Ok(pattern(
        seeds,
        PatternLayout::Path {
            path,
            run: PatternRun::new(
                Spacing::Pitch {
                    count: Some(bound(source.owned_parameter("Count"), count)),
                    pitch: Some(bound(source.owned_parameter("Distance"), distance)),
                },
                Some(RunSides::One),
            ),
            orientation: Some(orientation),
        },
    ))
}

/// The path of a curve pattern in path order: sketch curves, or edges of the
/// state before the feature.
fn curve_path(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: impl Fn() -> Option<std::rc::Rc<InputState>>,
) -> Reading<OrderedSelection> {
    let queries = features::queries(source.record, "edges")?;
    let sketched = queries.iter().any(|query| {
        crate::reader::query::resolved_leaves(query).is_ok_and(|leaves| {
            leaves
                .iter()
                .any(|leaf| leaf.get("queryType").and_then(Value::as_str) == Some("SKETCH_ENTITY"))
        })
    });
    if sketched {
        let sketches = context.topology.sketches.borrow();
        let selected = features::sketch_path_entities(queries, &sketches)?;
        let path = Entities {
            entities: crate::reader::sweep::pattern_path(&selected.entities, &sketches)?,
            sketch: selected.sketch,
        };
        source.usage.account(&["edges"]);
        return Ok(picks::path(&path, context)?);
    }
    if crate::reader::query::has_unresolved_ids(features::parameter(source.record, "edges")?) {
        return Err("a path edge query states no deterministic id".into());
    }
    let ids = picks::ids(source, "edges")?;
    if ids.is_empty() {
        return Err("the pattern path selects no edge".into());
    }
    let state = state().ok_or("the pattern path has no stored input state")?;
    let ends = ids
        .iter()
        .map(|id| {
            state
                .samples
                .iter()
                .find(|sample| sample.edge == *id)
                .map(|sample| [sample.start, sample.end])
                .ok_or_else(|| format!("path edge {id} has no stored sample before the pattern"))
        })
        .collect::<Result<Vec<_>, _>>()?;
    let order = if ids.len() == 1 {
        vec![0]
    } else {
        crate::reader::sweep::chain_order(&ends)?
            .ok_or("the path edges do not form one open or closed chain")?
    };
    let ordered = order.into_iter().map(|at| ids[at]).collect::<Vec<_>>();
    Ok(picks::selection(picks::witnessed_picks(
        source,
        "edges",
        &ordered,
        Some(&state),
        picks::WitnessKind::Edge,
    )?)?)
}

fn pattern(seeds: PatternSeeds, layout: PatternLayout) -> FeatureOperation {
    FeatureOperation::Pattern(Box::new(Pattern::new(
        seeds,
        layout,
        PatternInstances::Implicit(Vec::new()),
    )))
}

fn absent(key: &str) -> super::Refusal {
    super::Refusal::new(super::Cause::Absent, format!("{key} is absent"))
}

fn empty_merge_scope(source: &Source<'_>) -> bool {
    features::parameter(source.record, "defaultScope")
        .is_ok_and(|row| row.get("value").and_then(Value::as_bool) == Some(false))
        && features::parameter(source.record, "booleanScope").is_ok_and(|row| {
            row.get("queries")
                .and_then(Value::as_array)
                .is_some_and(Vec::is_empty)
        })
}

fn count(source: &Source<'_>, key: &'static str) -> Reading<u32> {
    source.quantity(key, |n| {
        (n >= 1.0 && n.fract() == 0.0)
            .then(|| cadmpeg_core::convert::truncate_f64_to_u32(n))
            .flatten()
    })
}

fn linear(source: &Source<'_>, context: &Context<'_, '_>, second: bool) -> Reading<LinearRun> {
    let (direction, distance, instances, opposite, centered) = if second {
        (
            "directionTwo",
            "distanceTwo",
            "instanceCountTwo",
            "oppositeDirectionTwo",
            "isCenteredTwo",
        )
    } else {
        (
            if crate::reader::rows(source.record, "parameters")?
                .iter()
                .any(|row| row.get("parameterId").and_then(Value::as_str) == Some("directionOne"))
            {
                "directionOne"
            } else {
                "direction"
            },
            "distance",
            "instanceCount",
            "oppositeDirection",
            "isCentered",
        )
    };
    let resolved = linear_direction(source, context, direction)?;
    source.usage.account(&[direction]);
    // `picks::selected` does not read these queries as their default plane.
    let named = default_plane(source, direction)?;
    let inputs = match named {
        Some(name) => vec![picks::principal_plane_input(name)?],
        None => inputs(source, direction)?,
    };
    // The Onshape Front plane has the normal -Y, and `XzPlane` has +Y.
    let against = named == Some("Front");
    let resolved = if against {
        resolved.reversed()
    } else {
        resolved
    };
    let mut direction = Construction::<kinds::Direction>::new(inputs, Some(resolved));
    if source.flag(opposite)? != against {
        direction = direction.flipped(Dimension::Literal(true));
    }
    if source.flag(centered)? {
        return Err(super::Refusal::new(
            super::Cause::CenteredPattern,
            "centered pattern count and extent are unresolved",
        ));
    }
    let pitch = source.quantity(distance, Length::new)?;
    let count = count(source, instances)?;
    Ok(LinearRun {
        direction,
        run: PatternRun::new(
            Spacing::Pitch {
                count: Some(bound(
                    source.owned_parameter(if second { "SecondCount" } else { "Count" }),
                    count,
                )),
                pitch: Some(bound(
                    source.owned_parameter(if second { "SecondDistance" } else { "Distance" }),
                    pitch,
                )),
            },
            Some(RunSides::One),
        ),
    })
}

/// The default plane that the one query under `key` names by a plain `qCreatedBy`
/// or by a `dummyQuery` of its `planeOp`.
fn default_plane(source: &Source<'_>, key: &str) -> Reading<Option<&'static str>> {
    let [query] = features::queries(source.record, key)? else {
        return Ok(None);
    };
    let operation = query
        .get("queryString")
        .and_then(Value::as_str)
        .and_then(crate::reader::sketch::dummy_plane_operation);
    Ok(crate::reader::sketch::created_plane(query).or_else(|| {
        ["Top", "Front", "Right"]
            .into_iter()
            .find(|name| operation.as_deref() == Some(*name))
    }))
}

fn linear_direction(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    key: &'static str,
) -> Reading<UnitVector3> {
    let plane = crate::reader::sketch::plane_frame(
        features::queries(source.record, key)?,
        &|_| Err("pattern plane face has no resolved normal".into()),
        &|id| context.earlier_plane(source, id),
    );
    let direction = if let Ok(plane) = plane {
        plane.normal
    } else {
        features::load(context.topology, source.ordinal, source.record)?
            .axis(source.record, key)
            .map_err(|refusal| {
                super::Refusal::new(
                    refusal.cause,
                    format!(
                        "{key} pick does not resolve to a direction: {}",
                        refusal.reason
                    ),
                )
            })?
            .direction
    };
    FiniteVector3::new(direction.into())
        .and_then(UnitVector3::normalized_nonzero)
        .ok_or_else(|| "pattern direction is degenerate".into())
}

fn inputs(source: &Source<'_>, key: &'static str) -> Reading<Vec<super::ConstructionInput>> {
    Ok(vec![super::ConstructionInput {
        reference: Some(super::InputReference::Picks(picks::selected(source, key)?)),
        ..super::ConstructionInput::new()
    }])
}

pub(super) fn feature_seeds(
    source: &Source<'_>,
    context: &Context<'_, '_>,
) -> Reading<PatternSeeds> {
    let parameter = features::parameter(source.record, "instanceFunction")?;
    let ids = crate::reader::rows(parameter, "featureIds")?;
    let mut selected = Vec::new();
    for id in ids {
        let native = id
            .as_str()
            .ok_or("instanceFunction has a non-string feature id")?;
        let id = cadmpeg_ir::design::ids::FeatureId::mint(crate::reader::id("feature", native))
            .map_err(|_| "instanceFunction has an invalid feature id")?;
        if !context.seeds.contains(id.as_str()) {
            return Err(format!(
                "instanceFunction seed {native} is outside the preceding timeline"
            )
            .into());
        }
        selected.push(Picked::new(PickTarget::FeatureResult(id)));
    }
    source.usage.account(&["instanceFunction"]);
    let method = if source.flag("reapplyFeatures")? {
        return Err(
            "reapplyFeatures requires an instance evaluation order that is not stated".into(),
        );
    } else {
        PatternMethod::Identical
    };
    Ok(PatternSeeds::Features {
        features: selection(selected)?,
        method: Some(method),
    })
}
