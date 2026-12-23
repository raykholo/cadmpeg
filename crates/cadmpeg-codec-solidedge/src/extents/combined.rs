// SPDX-License-Identifier: Apache-2.0
//! The profiles of one protrusion or cutout that bound its regions together
//! (`docs/formats/solidedge.md` §5.3), stated as one sketch.

use std::collections::{BTreeMap, BTreeSet};

use cadmpeg_ir::design::construction::FrameValue;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::ids::{FeatureId, SketchEntityId, SketchId};
use cadmpeg_ir::design::names::CodecName;
use cadmpeg_ir::design::ops::sketch::{
    EntityDefinition, Planar, PlanarCurve, Sketch, SketchEntity,
};
use cadmpeg_ir::design::options::{NativeOption, NativeOptions};
use cadmpeg_ir::design::regions::{Arrangement, Face};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::math::{Point2, Vector3};
use cadmpeg_ir::scalar::{Angle, PositiveLength};
use cadmpeg_ir::units::FinitePoint2;

use super::{model_point, sketch_frame};

/// The native option that lists the profile objects of a combined sketch.
const PROFILES_KEY: &str = "combined-profiles";
/// Largest sine of the angle between the normals of two frames on one plane.
const EPS_PARALLEL_SINE: f64 = 1e-9;
/// Largest distance, in millimetres, of a frame origin from the plane of
/// another frame on one plane.
const EPS_COPLANAR_MM: f64 = 1e-5;
/// The function whose combination rule §5.3 settles.
const SETTLED_FUNCTION: &str = "JMCutoutFunction";
/// Most nested loops of a run for which §5.3 settles the combination rule.
const SETTLED_LEVELS: usize = 3;

/// One sketch that holds the curves of all profiles of a feature.
pub(super) struct Combined {
    /// The sketch of the first profile, which keeps its identity and frame.
    pub(super) sketch: SketchId,
    /// The sketches of the other profiles.
    others: BTreeSet<SketchId>,
    /// The curves of all profiles in the frame of the first.
    entities: BTreeMap<SketchEntityId, SketchEntity<Planar>>,
    native_options: NativeOptions,
}

/// The combined sketch of `profiles`, whose sketches are `sketches` in the
/// same order. `None` where the regions of each profile do not depend on
/// another profile, or the curves do not decide the regions.
pub(super) fn read(
    ir: &CadIr,
    owner: &FeatureId,
    profiles: &[u32],
    sketches: &[SketchId],
) -> Option<Combined> {
    if sketches.len() < 2 || sketches.len() != profiles.len() {
        return None;
    }
    if !ir
        .design
        .features
        .iter()
        .any(|feature| &feature.id == owner && feature.unstated.is_none())
    {
        return None;
    }
    let records = sketches
        .iter()
        .map(|id| {
            ir.design
                .sketches
                .iter()
                .find(|sketch| &sketch.id == id && &sketch.owner == owner)
        })
        .collect::<Option<Vec<_>>>()?;
    let sketch = sketches.first()?;
    let (entities, profile_of) = curves(ir, sketches)?;
    if !bound_together(&entities, sketch, &profile_of, profiles.len()) {
        return None;
    }
    Some(Combined {
        sketch: sketch.clone(),
        others: sketches.iter().skip(1).cloned().collect(),
        entities: entities
            .into_iter()
            .map(|entity| (entity.id.clone(), entity))
            .collect(),
        native_options: native_options(profiles, &records)?,
    })
}

/// Whether §5.3 settles how the profiles of a feature with `function`
/// combine. `sketches` are the sketches of all `stored` profiles of the run.
pub(super) fn settled(ir: &CadIr, function: &str, stored: usize, sketches: &[SketchId]) -> bool {
    if function != SETTLED_FUNCTION || sketches.len() < 2 || sketches.len() != stored {
        return false;
    }
    let (Some(sketch), Some((entities, profile_of))) = (sketches.first(), curves(ir, sketches))
    else {
        return false;
    };
    match loops(&entities, sketch, &profile_of) {
        Some(loops) => one_loop_each(&loops, stored) && levels(&loops) <= SETTLED_LEVELS,
        None => stored == 2 && two_that_cross(&entities, sketch, &profile_of),
    }
}

/// The curves of `sketches` in the frame of the first sketch, and the position
/// of the profile that holds each curve. `None` where the sketches do not lie
/// on one plane or a curve decides no region.
fn curves(
    ir: &CadIr,
    sketches: &[SketchId],
) -> Option<(Vec<SketchEntity<Planar>>, BTreeMap<SketchEntityId, usize>)> {
    let sketch = sketches.first()?;
    let base = sketch_frame(ir, sketch)?;
    let mut entities = Vec::new();
    let mut profile_of = BTreeMap::new();
    for (index, id) in sketches.iter().enumerate() {
        let frame = sketch_frame(ir, id)?;
        if !same_plane(&base, &frame) {
            return None;
        }
        for entity in ir
            .design
            .sketch_entities
            .iter()
            .filter(|entity| &entity.sketch == id)
        {
            let EntityDefinition::Free(curve) = &entity.definition else {
                return None;
            };
            profile_of.insert(entity.id.clone(), index);
            entities.push(SketchEntity {
                sketch: sketch.clone(),
                definition: EntityDefinition::Free(in_frame(curve, &frame, &base)?),
                ..entity.clone()
            });
        }
    }
    Some((entities, profile_of))
}

impl Combined {
    /// Replace the sketches of the profiles with the combined sketch.
    pub(super) fn state(mut self, ir: &mut CadIr) {
        for entity in &mut ir.design.sketch_entities {
            if let Some(moved) = self.entities.remove(&entity.id) {
                *entity = moved;
            }
        }
        ir.design
            .sketches
            .retain(|sketch| !self.others.contains(&sketch.id));
        if let Some(sketch) = ir
            .design
            .sketches
            .iter_mut()
            .find(|sketch| sketch.id == self.sketch)
        {
            sketch.native_options = self.native_options;
        }
    }
}

/// The native options of the first sketch, the list of the profile objects,
/// and the native options of each other sketch with the position of its
/// profile in the list, counted from 1, after the name.
fn native_options(profiles: &[u32], sketches: &[&Sketch]) -> Option<NativeOptions> {
    let codec = cadmpeg_ir::codec_id!("solidedge");
    let mut options = sketches.first()?.native_options.clone();
    for (index, sketch) in sketches.iter().enumerate().skip(1) {
        for (key, value) in &sketch.native_options {
            let (_, name) = key.as_str().split_once(':')?;
            options.insert(
                CodecName::new(&codec, &format!("{name}-{}", index + 1))?,
                value.clone(),
            );
        }
    }
    options.insert(
        CodecName::new(&codec, PROFILES_KEY)?,
        NativeOption::List(
            profiles
                .iter()
                .map(|id| NativeOption::Integer(Dimension::Literal(i64::from(*id))))
                .collect(),
        ),
    );
    Some(options)
}

/// Whether two frames lie on one plane with one normal direction.
fn same_plane(base: &FrameValue, other: &FrameValue) -> bool {
    let (normal, turned) = (Vector3::from(base.z_axis), Vector3::from(other.z_axis));
    let (from, to) = (base.origin.get(), other.origin.get());
    let between = Vector3::new(to.x - from.x, to.y - from.y, to.z - from.z);
    normal.dot(turned) > 0.0
        && normal.cross(turned).norm() <= EPS_PARALLEL_SINE
        && normal.dot(between).abs() <= EPS_COPLANAR_MM
}

/// `curve` of the frame `from` in the coordinates of the frame `to`, which
/// lies on the same plane. `None` for a curve that decides no region.
fn in_frame(curve: &PlanarCurve, from: &FrameValue, to: &FrameValue) -> Option<PlanarCurve> {
    let (x, y) = (Vector3::from(to.x_axis), Vector3::from(to.y_axis));
    let origin = to.origin.get();
    let same = from == to;
    let moved = |point: &FinitePoint2| {
        if same {
            return Some(*point);
        }
        let at = point.get();
        let model = model_point(from, at.u, at.v);
        let local = Vector3::new(model.x - origin.x, model.y - origin.y, model.z - origin.z);
        FinitePoint2::new(Point2 {
            u: local.dot(x),
            v: local.dot(y),
        })
    };
    let turned = |angle: &Angle| {
        if same {
            return Some(*angle);
        }
        let axis = Vector3::from(from.x_axis);
        Angle::new(angle.get() + axis.dot(y).atan2(axis.dot(x)))
    };
    Some(match curve {
        PlanarCurve::Point(point) => PlanarCurve::Point(moved(point)?),
        PlanarCurve::Line { start, end } => PlanarCurve::Line {
            start: moved(start)?,
            end: moved(end)?,
        },
        PlanarCurve::Circle { center, radius } => PlanarCurve::Circle {
            center: moved(center)?,
            radius: *radius,
        },
        PlanarCurve::Arc {
            center,
            radius,
            start,
            end,
        } => PlanarCurve::Arc {
            center: moved(center)?,
            radius: *radius,
            start: turned(start)?,
            end: turned(end)?,
        },
        _ => return None,
    })
}

/// One closed loop of the curves of a run.
struct Loop {
    /// The profiles whose curves the loop holds. Empty for the loop that
    /// surrounds the run.
    profiles: BTreeSet<usize>,
    /// The smallest loop around this one.
    parent: Option<usize>,
}

/// Whether profiles of the run close a loop together, or one lies completely
/// inside another, and no curves cross or touch otherwise.
fn bound_together(
    entities: &[SketchEntity<Planar>],
    sketch: &SketchId,
    profile_of: &BTreeMap<SketchEntityId, usize>,
    profiles: usize,
) -> bool {
    let Some(loops) = loops(entities, sketch, profile_of) else {
        return false;
    };
    // Profiles that close a loop together are one outline.
    let mut outline = (0..profiles).collect::<Vec<_>>();
    let mut together = false;
    for entry in loops.iter().filter(|entry| entry.profiles.len() > 1) {
        together = true;
        let joined = entry
            .profiles
            .iter()
            .map(|profile| outline[*profile])
            .collect::<BTreeSet<_>>();
        if let Some(first) = joined.first() {
            for at in &mut outline {
                if joined.contains(at) {
                    *at = *first;
                }
            }
        }
    }
    let outline_of = |entry: &Loop| entry.profiles.first().map(|profile| outline[*profile]);
    // The loop count of each outline, and how many of its loops lie inside
    // each other outline.
    let mut count = BTreeMap::<usize, usize>::new();
    let mut inside = BTreeMap::<(usize, usize), usize>::new();
    for entry in &loops {
        let Some(own) = outline_of(entry) else {
            continue;
        };
        *count.entry(own).or_default() += 1;
        let mut around = BTreeSet::<usize>::new();
        let mut parent = entry.parent;
        while let Some(at) = parent {
            around.extend(outline_of(&loops[at]));
            parent = loops[at].parent;
        }
        around.remove(&own);
        for outer in around {
            *inside.entry((own, outer)).or_default() += 1;
        }
    }
    (together || !inside.is_empty())
        && inside
            .iter()
            .all(|((own, _), contained)| count.get(own) == Some(contained))
}

/// Whether each of `profiles` profiles closes exactly one loop alone.
fn one_loop_each(loops: &[Loop], profiles: usize) -> bool {
    let mut closed = BTreeSet::new();
    loops
        .iter()
        .filter(|entry| !entry.profiles.is_empty())
        .all(|entry| entry.profiles.len() == 1 && closed.insert(&entry.profiles))
        && closed.len() == profiles
}

/// The largest number of loops of the run that lie one inside the other.
fn levels(loops: &[Loop]) -> usize {
    loops
        .iter()
        .map(|entry| {
            std::iter::successors(Some(entry), |at| at.parent.map(|parent| &loops[parent]))
                .filter(|at| !at.profiles.is_empty())
                .count()
        })
        .max()
        .unwrap_or(0)
}

/// Whether two profiles close one loop each and the loops cross at two points
/// and meet nowhere else.
fn two_that_cross(
    entities: &[SketchEntity<Planar>],
    sketch: &SketchId,
    profile_of: &BTreeMap<SketchEntityId, usize>,
) -> bool {
    let closes_alone = |profile: usize| {
        let own = entities
            .iter()
            .filter(|entity| profile_of.get(&entity.id) == Some(&profile))
            .cloned()
            .collect::<Vec<_>>();
        loops(&own, sketch, profile_of).is_some_and(|loops| one_loop_each(&loops, 1))
    };
    if !closes_alone(0) || !closes_alone(1) {
        return false;
    }
    let Some((faces, _)) = surrounded_faces(entities, sketch) else {
        return false;
    };
    // The faces on the two sides of each piece of a curve.
    let mut sides = BTreeMap::<(&SketchEntityId, u32), Vec<usize>>::new();
    let mut around = None;
    for (index, face) in faces.iter().enumerate() {
        if face.pinched || !face.open.is_empty() {
            return false;
        }
        for part in face.outer.iter().chain(face.holes.iter().flatten()) {
            if part.doubled {
                return false;
            }
            if profile_of.contains_key(&part.entity) {
                let piece = part.fragment.as_ref().map_or(0, |fragment| fragment.index);
                sides.entry((&part.entity, piece)).or_default().push(index);
            } else {
                around = Some(index);
            }
        }
    }
    let Some(around) = around else {
        return false;
    };
    // Which of the two loops hold each face. A curve of a loop separates a
    // face inside the loop from a face outside it.
    let mut held = vec![None; faces.len()];
    held[around] = Some([false; 2]);
    let mut pending = vec![(around, [false; 2])];
    while let Some((at, here)) = pending.pop() {
        for ((entity, _), pair) in &sides {
            let (Some(profile), &[left, right]) = (profile_of.get(*entity), pair.as_slice()) else {
                return false;
            };
            let other = if at == left {
                right
            } else if at == right {
                left
            } else {
                continue;
            };
            if held[other].is_none() {
                let mut there = here;
                there[*profile] = !there[*profile];
                held[other] = Some(there);
                pending.push((other, there));
            }
        }
    }
    // Two loops that meet at `n` points make `n` + 2 faces. One face of each
    // kind thus means two meeting points, and a crossing at both.
    held.sort_unstable();
    held == [[false, false], [false, true], [true, false], [true, true]].map(Some)
}

/// The loops that the curves close into. `None` where curves cross or touch,
/// or a curve closes no loop.
fn loops(
    entities: &[SketchEntity<Planar>],
    sketch: &SketchId,
    profile_of: &BTreeMap<SketchEntityId, usize>,
) -> Option<Vec<Loop>> {
    let (faces, curves) = surrounded_faces(entities, sketch)?;
    let mut loop_of = BTreeMap::new();
    let mut loops = Vec::new();
    for (index, face) in faces.iter().enumerate() {
        if face.pinched || !face.open.is_empty() {
            return None;
        }
        let mut profiles = BTreeSet::<usize>::new();
        for part in &face.outer {
            if part.fragment.is_some()
                || part.doubled
                || loop_of.insert(&part.entity, index).is_some()
            {
                return None;
            }
            profiles.extend(profile_of.get(&part.entity));
        }
        loops.push(Loop {
            profiles,
            parent: None,
        });
    }
    if loop_of.len() != curves {
        return None;
    }
    for (index, face) in faces.iter().enumerate() {
        for part in face.holes.iter().flatten() {
            loops[*loop_of.get(&part.entity)?].parent = Some(index);
        }
    }
    Some(loops)
}

/// The faces of `entities` inside a circle around them, and the number of
/// curves with that circle. The circle makes loops that touch from outside a
/// pinched hole of its face.
fn surrounded_faces(
    entities: &[SketchEntity<Planar>],
    sketch: &SketchId,
) -> Option<(Vec<Face>, usize)> {
    let mut curves = entities
        .iter()
        .filter(|entity| {
            !matches!(
                entity.definition,
                EntityDefinition::Free(PlanarCurve::Point(_))
            )
        })
        .cloned()
        .collect::<Vec<_>>();
    curves.push(surrounding(&curves)?);
    let arrangement = Arrangement::new(&curves, sketch).ok()?;
    let faces = arrangement.faces().ok()?.faces().to_vec();
    Some((faces, curves.len()))
}

/// A circle about the sketch origin that no curve of `curves` reaches.
fn surrounding(curves: &[SketchEntity<Planar>]) -> Option<SketchEntity<Planar>> {
    let from_origin = |point: &FinitePoint2| point.get().u.hypot(point.get().v);
    let mut reach = 0.0_f64;
    for entity in curves {
        let EntityDefinition::Free(curve) = &entity.definition else {
            return None;
        };
        reach = reach.max(match curve {
            PlanarCurve::Line { start, end } => from_origin(start).max(from_origin(end)),
            PlanarCurve::Circle { center, radius } | PlanarCurve::Arc { center, radius, .. } => {
                from_origin(center) + radius.get()
            }
            _ => return None,
        });
    }
    Some(SketchEntity {
        id: SketchEntityId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "sketch_surrounding"),
            0_u32,
        ),
        definition: EntityDefinition::Free(PlanarCurve::Circle {
            center: FinitePoint2::new(Point2 { u: 0.0, v: 0.0 })?,
            radius: PositiveLength::new(2.0 * reach + 1.0)?,
        }),
        ..curves.first()?.clone()
    })
}

#[cfg(test)]
mod tests;
