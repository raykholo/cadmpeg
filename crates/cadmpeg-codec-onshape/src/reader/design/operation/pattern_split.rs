// SPDX-License-Identifier: Apache-2.0
use super::*;
use cadmpeg_ir::design::ops::body::{
    DeleteFaces, Heal, Kept, Pattern, PatternInstances, PatternSeeds, Split, SplitMethod,
    SplitMode, SplitTool, ToolExtension,
};
use cadmpeg_ir::design::ops::shared::{
    CircularLayout, InstanceOrientation, PatternLayout, PatternRun, RunSides, Spacing,
};

fn controls(source: &Source<'_>, allowed: &[&str]) -> Reading<()> {
    for row in crate::reader::rows(source.record, "parameters")? {
        let key = crate::reader::text(row, "parameterId")?;
        if let Some(queries) = row.get("queries").and_then(Value::as_array) {
            if queries
                .iter()
                .any(crate::reader::query::needs_deterministic_ids)
            {
                return Err(
                    format!("{key}: the complete deterministic selection is unresolved").into(),
                );
            }
        }
        if !allowed.contains(&key) {
            return Err(format!(
                "{}: parameter {key} has no exact design mapping",
                source.kind().unwrap_or("feature")
            )
            .into());
        }
    }
    Ok(())
}

pub(super) fn project(source: &Source<'_>, context: &Context<'_, '_>) -> Reading<FeatureOperation> {
    match source.kind() {
        Some("deleteFace") => {
            controls(source, &["deleteFaceType", "entities", "includeFillet"])?;
            if source.flag("includeFillet")? {
                return Err("deleteFace: adjacent fillet expansion is unresolved".into());
            }
            let heal = match source.tag("deleteFaceType") {
                Some("HEAL") => Heal::Extend,
                Some("LEAVE_OPEN") => Heal::Open,
                Some("CAP") => Heal::Fill { tangent: None },
                _ => return Err("deleteFace: gap closure mode is unresolved".into()),
            };
            Ok(FeatureOperation::DeleteFaces(Box::new(DeleteFaces {
                faces: picks::selected(source, "entities")?,
                heal: Some(heal),
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
            })))
        }
        Some("split" | "splitPart") => {
            controls(
                source,
                &[
                    "splitType",
                    "targets",
                    "tool",
                    "keepTools",
                    "extendToCompletion",
                ],
            )?;
            if source.tag("splitType") != Some("PART") {
                return Err("split: only body intersection by a retained tool is resolved".into());
            }
            if !source.flag("keepTools")? {
                return Err("split: consuming the split tool has no exact split operation".into());
            }
            Ok(FeatureOperation::Split(Box::new(Split {
                mode: SplitMode::ByTools {
                    targets: Some(picks::selected(source, "targets")?),
                    tools: SplitTool::Geometry {
                        tools: picks::selected(source, "tool")?,
                        extend: Some(if source.flag("extendToCompletion")? {
                            ToolExtension::Extended { method: None }
                        } else {
                            ToolExtension::Off
                        }),
                    },
                    method: Some(SplitMethod::Intersect),
                    kept: Some(Kept::All { form: None }),
                },
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
            })))
        }
        Some("circularPattern") => {
            controls(
                source,
                &[
                    "patternType",
                    "entities",
                    "axis",
                    "angle",
                    "instanceCount",
                    "equalSpace",
                    "oppositeDirection",
                ],
            )?;
            if source.tag("patternType") != Some("FACE") {
                return Err(
                    "circularPattern: feature regeneration and body merge modes are unresolved"
                        .into(),
                );
            }
            let count = source.quantity("instanceCount", |n| {
                (n >= 2.0 && n <= u32::MAX as f64 && n.fract() == 0.0).then_some(n as u32)
            })?;
            let mut angle = source.quantity("angle", Angle::new)?.get();
            if source.flag("oppositeDirection")? {
                angle = -angle;
            }
            let angle = Angle::new(angle).ok_or("circularPattern: angle is not finite")?;
            let equal_space = if crate::reader::rows(source.record, "parameters")?
                .iter()
                .any(|row| row.get("parameterId").and_then(Value::as_str) == Some("equalSpace"))
            {
                source.flag("equalSpace")?
            } else {
                true
            };
            let spacing = if equal_space {
                if (angle.get().abs() - std::f64::consts::TAU).abs() <= FULL_TURN_TOLERANCE_RAD {
                    Spacing::Pitch {
                        count: Some(Dimension::Literal(count)),
                        pitch: Some(Dimension::Literal(
                            Angle::new(angle.get() / f64::from(count))
                                .ok_or("pattern pitch is not finite")?,
                        )),
                    }
                } else {
                    Spacing::Span {
                        count: Some(Dimension::Literal(count)),
                        span: Some(Dimension::Literal(angle)),
                    }
                }
            } else {
                Spacing::Pitch {
                    count: Some(Dimension::Literal(count)),
                    pitch: Some(Dimension::Literal(angle)),
                }
            };
            let axis = features::load(context.topology, source.ordinal, source.record)?
                .axis(source.record, "axis")?;
            source.usage.account(&["axis"]);
            Ok(FeatureOperation::Pattern(Box::new(Pattern {
                seeds: PatternSeeds::Faces(picks::selected(source, "entities")?),
                layout: PatternLayout::Circular(CircularLayout {
                    axis: axis_construction(&axis)?,
                    angular: PatternRun {
                        spacing,
                        sides: Some(RunSides::One),
                        seed: None,
                        increments: Vec::new(),
                    },
                    radial: None,
                    orientation: Some(InstanceOrientation::Follow),
                }),
                instances: PatternInstances::Implicit(Vec::new()),
                native_options: NativeOptions::new(),
                source_settings: NativeOptions::new(),
            })))
        }
        _ => Err("feature type is unresolved".into()),
    }
}
