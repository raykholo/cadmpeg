// SPDX-License-Identifier: Apache-2.0

use super::*;
use crate::design::profiles::{SketchProfileBoundaryUse, SketchProfileRegion};
use crate::design::sketches::{Sketch, SketchEntity};

pub(in crate::design) fn matching_region(
    sketch: &Sketch,
    members: &[(bool, Vec<(SketchEntityUse, [u32; 2])>)],
    entities: &[SketchEntity],
) -> Option<SketchProfileRegion> {
    let tolerance = sketch.profile_tolerance?;
    let work = ProfileGeometryWork::new();
    let mut selected = None;
    for region in &sketch.regions {
        let SketchProfileRegion::Trimmed {
            outer_boundary,
            hole_boundaries,
        } = region
        else {
            continue;
        };
        let mut outer = false;
        let mut holes = HashSet::new();
        let mut matches = true;
        for (hole, members) in members {
            if *hole {
                let mut found = None;
                for (index, boundary) in hole_boundaries.iter().enumerate() {
                    if holds(boundary, members, entities, tolerance, &work)? {
                        if found.replace(index).is_some() {
                            return None;
                        }
                    }
                }
                matches &= found.is_some_and(|index| holes.insert(index));
            } else {
                if outer {
                    return None;
                }
                outer = true;
                matches &= holds(outer_boundary, members, entities, tolerance, &work)?;
            }
        }
        if matches && outer && holes.len() == hole_boundaries.len() {
            if selected.replace(region.clone()).is_some() {
                return None;
            }
        }
    }
    selected
}

fn holds(
    boundary: &[SketchProfileBoundaryUse],
    members: &[(SketchEntityUse, [u32; 2])],
    entities: &[SketchEntity],
    tolerance: f64,
    work: &ProfileGeometryWork,
) -> Option<bool> {
    let fragments = boundary
        .iter()
        .map(|usage| ArrangementFragment {
            crossing_join: false,
            curve: SketchEntityUse {
                entity: usage.entity.clone(),
                reversed: usage.reversed,
            },
            coincident: Vec::new(),
            range: Some(usage.parameter_range.endpoints()),
            joint_curves: Vec::new(),
        })
        .collect();
    let ring = ArrangementRing {
        boundary: boundary.to_vec(),
        fragments,
    };
    if counted_incidence::ring_holds(&ring, members, entities, tolerance, work).ok()? {
        return Some(true);
    }
    let mut joined = Vec::<ArrangementFragment>::new();
    for fragment in ring.fragments {
        match joined.last_mut() {
            Some(previous) if previous.curve == fragment.curve => {
                previous.range = ArrangementFragment::joined_range(
                    previous.range,
                    fragment.range,
                    fragment.curve.reversed,
                );
            }
            _ => joined.push(fragment),
        }
    }
    if joined.len() > 1 && joined.first()?.curve == joined.last()?.curve {
        let last = joined.pop()?;
        joined[0].range = ArrangementFragment::joined_range(
            last.range,
            joined[0].range,
            joined[0].curve.reversed,
        );
    }
    let joined = ArrangementRing {
        boundary: ring.boundary,
        fragments: joined,
    };
    counted_incidence::ring_holds(&joined, members, entities, tolerance, work).ok()
}

#[cfg(test)]
mod tests;
