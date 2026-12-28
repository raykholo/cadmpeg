// SPDX-License-Identifier: Apache-2.0
//! Linear, circular, and curve Part Studio patterns.

use super::{
    axis_construction, bound, features, pick, picks, selection, Angle, BTreeMap, Construction,
    Context, FeatureOperation, FiniteVector3, Length, NativeOptions, PickTarget, Reading, Source,
    UnitVector3, Value, FULL_TURN_TOLERANCE_RAD,
};
use crate::reader::selection::Entities;
use crate::reader::topology::InputState;
use cadmpeg_ir::design::ops::body::{Pattern, PatternInstances, PatternMethod, PatternSeeds};
use cadmpeg_ir::design::ops::shared::{
    CircularLayout, InstanceOrientation, LinearLayout, LinearRun, PatternLayout, PatternRun,
    RunSides, Spacing,
};
use cadmpeg_ir::design::selection::OrderedSelection;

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
            first,
            second,
            seed_only: None,
        })
    } else {
        let angle = source.quantity("angle", Angle::new)?;
        features::parameter(source.record, "equalSpace")
            .map_err(|_| super::Refusal::form("equalSpace is absent"))?;
        let equal = source.flag("equalSpace")?;
        let full_turn =
            equal && (angle.get().abs() - std::f64::consts::TAU).abs() <= FULL_TURN_TOLERANCE_RAD;
        let state = features::load(context.topology, source.ordinal, source.record)?;
        let axis = if full_turn {
            state.full_turn_axis(source.record, "axis")?
        } else {
            state.axis(source.record, "axis")?
        };
        source.usage.account(&["axis"]);
        source.usage.ignore_false(&["skipInstances"]);
        let count = count(source, "instanceCount")?;
        let centered = source.flag("isCentered")?;
        if centered {
            return Err(super::Refusal::form(
                "centered pattern count and extent are unresolved",
            ));
        }
        let spacing = if full_turn {
            Spacing::Fit {
                count: Some(bound(context.owned(source, "Count"), count)),
            }
        } else if equal {
            Spacing::Span {
                count: Some(bound(context.owned(source, "Count"), count)),
                span: Some(bound(context.owned(source, "Angle"), angle)),
            }
        } else {
            Spacing::Pitch {
                count: Some(bound(context.owned(source, "Count"), count)),
                pitch: Some(bound(context.owned(source, "Angle"), angle)),
            }
        };
        PatternLayout::Circular(CircularLayout {
            axis: {
                let mut construction = axis_construction(&axis)?;
                construction.inputs = inputs(source, "axis", "oppositeDirection")?;
                if source.flag("oppositeDirection")? {
                    if let Some(axis) = &mut construction.resolved {
                        axis.direction = axis.direction.negated();
                    }
                }
                construction
            },
            angular: run(spacing, centered),
            radial: None,
            orientation: Some(InstanceOrientation::Follow),
        })
    };
    Ok(pattern(seeds, layout))
}

fn seeds(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    state: impl Fn() -> Option<std::rc::Rc<InputState>>,
) -> Reading<PatternSeeds> {
    Ok(
        match source
            .tag("patternType")
            .ok_or_else(|| super::Refusal::form("patternType is absent"))?
        {
            "PART" if source.kind() == Some("curvePattern") => curve_bodies(source)?,
            "PART" => {
                match source.tag("operationType").ok_or_else(|| super::Refusal::form("operationType is absent"))? {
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
        },
    )
}

/// The seed bodies of a curve pattern. `join` states a merge of each copy with
/// its seed, so an ADD reads where its scope is the one seed body or no body.
fn curve_bodies(source: &Source<'_>) -> Reading<PatternSeeds> {
    let join = match source
        .tag("operationType")
        .ok_or_else(|| super::Refusal::form("operationType is absent"))?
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
        .ok_or_else(|| super::Refusal::form("spacingType is absent"))?
    {
        "DISTANCE" => source.quantity("distance", |value| {
            (value > 0.0).then(|| Length::new(value)).flatten()
        })?,
        other => return Err(format!("curve pattern spacingType {other} is not read").into()),
    };
    let orientation = match source
        .tag("orientationType")
        .ok_or_else(|| super::Refusal::form("orientationType is absent"))?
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
            run: run(
                Spacing::Pitch {
                    count: Some(bound(context.owned(source, "Count"), count)),
                    pitch: Some(bound(context.owned(source, "Distance"), distance)),
                },
                false,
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
            .order
    };
    let ordered = order.into_iter().map(|at| ids[at]).collect::<Vec<_>>();
    Ok(picks::selection(picks::edge_picks(
        source,
        "edges",
        &ordered,
        Some(&state),
    )?)?)
}

fn pattern(seeds: PatternSeeds, layout: PatternLayout) -> FeatureOperation {
    FeatureOperation::Pattern(Box::new(Pattern {
        seeds,
        layout,
        instances: PatternInstances::Implicit(Vec::new()),
        native_options: NativeOptions::new(),
        source_settings: NativeOptions::new(),
    }))
}

/// Whether the feature states that no body is in its merge scope, so that an
/// ADD merges nothing and the instances stay separate bodies.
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

fn run<Q>(spacing: Spacing<Q>, _centered: bool) -> PatternRun<Q> {
    PatternRun {
        spacing,
        sides: Some(RunSides::One),
        seed: None,
        increments: Vec::new(),
    }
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
    let reference = linear_direction(source, context, direction)?;
    let resolved = if source.flag(opposite)? {
        reference.negated()
    } else {
        reference
    };
    source.usage.account(&[direction]);
    // `picks::selected` does not read a plain `qCreatedBy` query as its default plane.
    let inputs = match created_plane(source, direction)? {
        // The Onshape Front plane has the normal -Y, and `XzPlane` has +Y.
        Some(name) => vec![picks::principal_plane_input(
            name,
            source.flag(opposite)? != (name == "Front"),
        )?],
        None => inputs(source, direction, opposite)?,
    };
    if source.flag(centered)? {
        return Err(super::Refusal::form(
            "centered pattern count and extent are unresolved",
        ));
    }
    let direction = Construction {
        inputs,
        after: Vec::new(),
        solution: None,
        mode: None,
        resolved: Some(resolved),
        resolved_in: BTreeMap::new(),
    };
    let pitch = source.quantity(distance, Length::new)?;
    let count = count(source, instances)?;
    Ok(LinearRun {
        direction,
        run: run(
            Spacing::Pitch {
                count: Some(bound(
                    context.owned(source, if second { "SecondCount" } else { "Count" }),
                    count,
                )),
                pitch: Some(bound(
                    context.owned(source, if second { "SecondDistance" } else { "Distance" }),
                    pitch,
                )),
            },
            source.flag(centered)?,
        ),
    })
}

/// The default plane that the one plain `qCreatedBy` query under `key` names.
fn created_plane(source: &Source<'_>, key: &str) -> Reading<Option<&'static str>> {
    let [query] = features::queries(source.record, key)? else {
        return Ok(None);
    };
    Ok(crate::reader::sketch::created_default_plane(query))
}

fn linear_direction(
    source: &Source<'_>,
    context: &Context<'_, '_>,
    key: &'static str,
) -> Reading<UnitVector3> {
    let queries = match created_plane(source, key)? {
        Some(name) => cadmpeg_core::json!([{"featureId":name}]),
        None => features::queries(source.record, key)?.into(),
    };
    let support = cadmpeg_core::json!({"parameters":[{
        "parameterId":"sketchPlane", "queries":queries
    }]});
    let plane = crate::reader::sketch::frame(
        &support,
        &|_| Err("pattern plane face has no resolved normal".into()),
        &|_| Err("pattern datum plane has no resolved normal".into()),
    );
    let direction = if let Ok(plane) = plane {
        crate::reader::sketch::SketchFrame::from_json(&plane)?.normal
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

fn inputs(
    source: &Source<'_>,
    key: &'static str,
    opposite: &'static str,
) -> Reading<Vec<super::ConstructionInput>> {
    Ok(vec![super::ConstructionInput {
        role: None,
        reference: Some(super::InputReference::Picks(picks::selected(source, key)?)),
        value: None,
        reversed: Some(source.flag(opposite)?),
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
        selected.push(pick(PickTarget::FeatureResult(id)));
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
