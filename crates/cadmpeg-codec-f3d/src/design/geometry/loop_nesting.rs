// SPDX-License-Identifier: Apache-2.0
//! Divide whole-loop regions into the atomic regions of the sketch's loop
//! nesting.

use super::{
    profile_boundary, CodecError, DecodeContext, ProfileBoundary, ProfileEntities,
    ProfileGeometryWork,
};
use crate::design::profiles::SketchProfileRegion;

/// The atomic whole-loop regions that cover `regions`, when a region holds a
/// sketch loop that its hole list does not account for.
///
/// An atomic region is a loop minus the loops directly inside it. A
/// whole-loop region covers each loop that is its exterior loop or lies
/// inside it, except a hole loop and the loops inside a hole loop. Every hole
/// lies inside its exterior loop, and every two loops that a divided region
/// relates lie one inside the other or apart. `None` when every region is
/// already atomic or when the loop boundaries do not decide the division.
pub(in crate::design) fn atomic_loop_regions(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
    regions: &[SketchProfileRegion],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<Vec<SketchProfileRegion>>, CodecError> {
    if !regions
        .iter()
        .any(|region| matches!(region, SketchProfileRegion::Loops { .. }))
    {
        return Ok(None);
    }
    let mut boundaries = Vec::new();
    let sources = ProfileEntities::new(entities);
    for profile in &sketch.profiles {
        let Some(boundary) = profile_boundary(profile, &sources, tolerance, work, ctx)? else {
            return Ok(None);
        };
        boundaries.push(boundary);
    }
    let nesting = LoopNesting::new(&boundaries);
    let mut divided = false;
    let mut atomic = Vec::new();
    for region in regions {
        let SketchProfileRegion::Loops { loops } = region else {
            push_distinct(&mut atomic, region.clone());
            continue;
        };
        let Some(outer) = index(loops.outer(), boundaries.len()) else {
            return Ok(None);
        };
        let mut holes = Vec::new();
        for hole in loops.holes() {
            let Some(hole) = index(*hole, boundaries.len()) else {
                return Ok(None);
            };
            if !nesting.inside(outer, hole) {
                return Ok(None);
            }
            holes.push(hole);
        }
        let covered = (0..boundaries.len())
            .filter(|candidate| *candidate == outer || nesting.inside(outer, *candidate))
            .filter(|candidate| {
                !holes
                    .iter()
                    .any(|hole| candidate == hole || nesting.inside(*hole, *candidate))
            })
            .collect::<Vec<_>>();
        let atomic_region = covered == [outer] && {
            let mut children = nesting.children(outer);
            let mut listed = holes.clone();
            children.sort_unstable();
            listed.sort_unstable();
            children == listed
        };
        if atomic_region {
            push_distinct(&mut atomic, region.clone());
            continue;
        }
        let related = (0..boundaries.len())
            .filter(|candidate| *candidate == outer || nesting.inside(outer, *candidate))
            .collect::<Vec<_>>();
        if !nesting.nested_or_apart(outer, &related, &boundaries) {
            return Ok(None);
        }
        for face in covered {
            let Ok(face_index) = u32::try_from(face) else {
                return Ok(None);
            };
            let mut children = Vec::new();
            for child in nesting.children(face) {
                let Ok(child) = u32::try_from(child) else {
                    return Ok(None);
                };
                children.push(child);
            }
            let Ok(face_region) = SketchProfileRegion::loops(face_index, children) else {
                return Ok(None);
            };
            push_distinct(&mut atomic, face_region);
        }
        divided = true;
    }
    Ok(divided.then_some(atomic))
}

/// The region that the loops `named` bound together, when one of them is the
/// exterior loop and all others are its holes.
///
/// `None` unless exactly one named loop holds every other one and no other
/// named loop holds another. Also `None` when the region holds a loop that is
/// not named, or when the loop boundaries do not decide the nesting.
pub(in crate::design) fn named_loop_region(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
    named: &[u32],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<SketchProfileRegion>, CodecError> {
    if named.len() < 2 {
        return Ok(None);
    }
    let mut boundaries = Vec::new();
    let sources = ProfileEntities::new(entities);
    for profile in &sketch.profiles {
        let Some(boundary) = profile_boundary(profile, &sources, tolerance, work, ctx)? else {
            return Ok(None);
        };
        boundaries.push(boundary);
    }
    let Some(loops) = named
        .iter()
        .map(|profile| index(*profile, boundaries.len()))
        .collect::<Option<Vec<_>>>()
    else {
        return Ok(None);
    };
    let nesting = LoopNesting::new(&boundaries);
    let Some(outer) = loops.iter().copied().find(|outer| {
        loops
            .iter()
            .all(|other| other == outer || nesting.inside(*outer, *other))
    }) else {
        return Ok(None);
    };
    let holes = loops
        .iter()
        .copied()
        .filter(|hole| *hole != outer)
        .collect::<Vec<_>>();
    let decided = holes.iter().all(|hole| {
        (0..boundaries.len())
            .all(|other| *hole == other || nesting.relate(&boundaries, *hole, other))
            && holes.iter().all(|other| !nesting.inside(*hole, *other))
    }) && (0..boundaries.len())
        .all(|other| outer == other || nesting.relate(&boundaries, outer, other));
    let unnamed = (0..boundaries.len()).any(|inner| {
        nesting.inside(outer, inner)
            && !holes
                .iter()
                .any(|hole| *hole == inner || nesting.inside(*hole, inner))
    });
    if !decided || unnamed {
        return Ok(None);
    }
    let Ok(outer) = u32::try_from(outer) else {
        return Ok(None);
    };
    let Ok(holes) = holes
        .into_iter()
        .map(u32::try_from)
        .collect::<Result<Vec<_>, _>>()
    else {
        return Ok(None);
    };
    Ok(SketchProfileRegion::loops(outer, holes).ok())
}

fn index(profile: u32, len: usize) -> Option<usize> {
    usize::try_from(profile).ok().filter(|index| *index < len)
}

fn push_distinct(regions: &mut Vec<SketchProfileRegion>, region: SketchProfileRegion) {
    if !regions.contains(&region) {
        regions.push(region);
    }
}

/// Strict containment between the sketch's loops.
struct LoopNesting {
    contains: Vec<Vec<bool>>,
}

impl LoopNesting {
    fn new(boundaries: &[ProfileBoundary]) -> Self {
        let contains = boundaries
            .iter()
            .enumerate()
            .map(|(outer_index, outer)| {
                boundaries
                    .iter()
                    .enumerate()
                    .map(|(inner_index, inner)| {
                        outer_index != inner_index && outer.strictly_contains(inner)
                    })
                    .collect()
            })
            .collect();
        Self { contains }
    }

    /// Whether loop `inner` lies inside loop `outer`.
    fn inside(&self, outer: usize, inner: usize) -> bool {
        self.contains[outer][inner]
    }

    /// The loops directly inside `outer`.
    fn children(&self, outer: usize) -> Vec<usize> {
        super::immediate_containment_children(outer, &self.contains)
    }

    /// Whether one of two loops contains the other, or they provably lie apart.
    fn relate(&self, boundaries: &[ProfileBoundary], left: usize, right: usize) -> bool {
        self.contains[left][right]
            || self.contains[right][left]
            || boundaries[left].is_provably_disjoint(&boundaries[right])
    }

    /// Whether every loop relates to `outer`, and every two of the `related`
    /// loops relate to each other, by containment or by lying apart.
    fn nested_or_apart(
        &self,
        outer: usize,
        related: &[usize],
        boundaries: &[ProfileBoundary],
    ) -> bool {
        let relates = |left, right| self.relate(boundaries, left, right);
        (0..boundaries.len()).all(|other| other == outer || relates(outer, other))
            && related.iter().enumerate().all(|(position, left)| {
                related[position + 1..]
                    .iter()
                    .all(|right| relates(*left, *right))
            })
    }
}

#[cfg(test)]
mod tests;
