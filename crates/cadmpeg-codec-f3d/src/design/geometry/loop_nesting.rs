// SPDX-License-Identifier: Apache-2.0
//! Divide whole-loop regions into the atomic regions of the sketch's loop
//! nesting.

use super::{
    nested_or_apart, profile_boundary, strict_nesting, CodecError, DecodeContext, ProfileEntities,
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
    let nesting = strict_nesting(&boundaries);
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
            if !nesting.contains(outer, hole) {
                return Ok(None);
            }
            holes.push(hole);
        }
        let related = (0..boundaries.len())
            .filter(|candidate| *candidate == outer || nesting.contains(outer, *candidate))
            .collect::<Vec<_>>();
        let covered = related
            .iter()
            .copied()
            .filter(|candidate| {
                !holes
                    .iter()
                    .any(|hole| candidate == hole || nesting.contains(*hole, *candidate))
            })
            .collect::<Vec<_>>();
        let atomic_region = covered == [outer] && {
            holes.sort_unstable();
            holes == nesting.inside(outer)
        };
        if atomic_region {
            push_distinct(&mut atomic, region.clone());
            continue;
        }
        let clear = |left, right| nested_or_apart(&nesting, &boundaries, left, right);
        let decided = (0..boundaries.len()).all(|other| other == outer || clear(outer, other))
            && related.iter().enumerate().all(|(position, left)| {
                related[position + 1..]
                    .iter()
                    .all(|right| clear(*left, *right))
            });
        if !decided {
            return Ok(None);
        }
        for face in covered {
            let Ok(face_index) = u32::try_from(face) else {
                return Ok(None);
            };
            let mut children = Vec::new();
            for child in nesting.inside(face) {
                let Ok(child) = u32::try_from(*child) else {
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

/// The regions that the loops `named` bound together, when at least one of them
/// is a hole.
///
/// Each named loop is a boundary of the selected area, so the area lies on one
/// side of it only: a loop inside an even number of the named loops is an
/// exterior loop, and the named loops directly inside it are its holes. `None`
/// when no named loop lies inside another one, when a region holds a loop that
/// is not named, or when the loop boundaries do not decide the nesting.
pub(in crate::design) fn named_loop_regions(
    sketch: &crate::design::sketches::Sketch,
    entities: &[crate::design::sketches::SketchEntity],
    named: &[u32],
    tolerance: f64,
    work: &ProfileGeometryWork,
    ctx: &DecodeContext<'_>,
) -> Result<Option<Vec<SketchProfileRegion>>, CodecError> {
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
    let Some(named) = named
        .iter()
        .map(|profile| index(*profile, boundaries.len()))
        .collect::<Option<Vec<_>>>()
    else {
        return Ok(None);
    };
    let nesting = strict_nesting(&boundaries);
    let decided = named.iter().all(|left| {
        (0..boundaries.len())
            .all(|right| *left == right || nested_or_apart(&nesting, &boundaries, *left, right))
    });
    if !decided {
        return Ok(None);
    }
    let depth = |inner: usize| {
        named
            .iter()
            .filter(|outer| nesting.contains(**outer, inner))
            .count()
    };
    let mut regions = Vec::new();
    for outer in named.iter().copied() {
        let level = depth(outer);
        if level % 2 != 0 {
            continue;
        }
        let holes = named
            .iter()
            .copied()
            .filter(|hole| nesting.contains(outer, *hole) && depth(*hole) == level + 1)
            .collect::<Vec<_>>();
        let unnamed = (0..boundaries.len()).any(|inner| {
            nesting.contains(outer, inner)
                && !holes
                    .iter()
                    .any(|hole| *hole == inner || nesting.contains(*hole, inner))
        });
        if unnamed {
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
        let Ok(region) = SketchProfileRegion::loops(outer, holes) else {
            return Ok(None);
        };
        regions.push(region);
    }
    Ok((regions.len() < named.len()).then_some(regions))
}

fn index(profile: u32, len: usize) -> Option<usize> {
    usize::try_from(profile).ok().filter(|index| *index < len)
}

fn push_distinct(regions: &mut Vec<SketchProfileRegion>, region: SketchProfileRegion) {
    if !regions.contains(&region) {
        regions.push(region);
    }
}

#[cfg(test)]
mod tests;
