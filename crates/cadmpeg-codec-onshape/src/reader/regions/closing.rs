// SPDX-License-Identifier: Apache-2.0
//! The region that the listed edges border, where they close no ring by themselves.
//!
//! The sketch curves split where they meet. The edges of the body face that carries the sketch
//! close the region where the sketch curves leave it open.

use super::construction::{Net, MEET};
use super::{Edge, Mapping, Recovery, SolvedSketch, TrimmedRegion, BUDGET_LOSS};

/// Two readings of one region are the same where their areas differ by no more than this part of
/// the area.
const EPS_SAME_AREA: f64 = 1e-9;

/// The face of `net` that borders every edge of `listed`; none where no face does.
fn bordered(net: &Net, listed: &[Edge]) -> Mapping<Option<usize>> {
    let faces: Vec<usize> = listed
        .iter()
        .map(|edge| net.bordering(edge))
        .reduce(|known, more| &known & &more)
        .unwrap_or_default()
        .into_iter()
        .collect();
    match faces.as_slice() {
        [] => Ok(None),
        [face] => Ok(Some(*face)),
        _ => Err("more than one region borders the listed edges on the stated sides".into()),
    }
}

/// Why no region of `net` borders `listed`.
fn gap(net: &Net, listed: &[Edge], recovery: &mut Recovery) -> Mapping<String> {
    let [listed] = listed else {
        return Ok("no region borders every listed edge on its stated side".to_owned());
    };
    let open = if net.bounds(listed) {
        None
    } else {
        net.open_end(listed, recovery)?
    };
    Ok(match open {
        Some(([u, v], distance)) => format!(
            "the boundary has a gap of {distance:.6} mm between the open curve end at ({u:.6}, {v:.6}) and the nearest other curve, and the sketch tolerance is {MEET} mm"
        ),
        None => "no bounded region lies on the stated side of the listed edge".to_owned(),
    })
}

/// The one region that borders each part `listed` of a sketch curve on its stated side.
pub(super) fn region(
    solved: &SolvedSketch,
    listed: &[Edge],
    recovery: &mut Recovery,
) -> Mapping<TrimmedRegion> {
    let drawn = Net::new(solved, &[], recovery)?;
    let found = bordered(&drawn, listed)?;
    let edges = match &solved.face {
        Ok(edges) if edges.is_empty() => {
            return match found {
                Some(face) => drawn.region(face, recovery),
                None => Err(gap(&drawn, listed, recovery)?),
            };
        }
        Ok(edges) => Net::new(solved, edges, recovery),
        Err(reason) => Err(reason.clone()),
    };
    let faced = match (found, edges) {
        (_, Ok(net)) => net,
        (_, Err(reason)) if reason == BUDGET_LOSS => return Err(reason),
        // The sketch curves alone close the region.
        (Some(face), Err(_)) => return drawn.region(face, recovery),
        (None, Err(reason)) => {
            let gap = gap(&drawn, listed, recovery)?;
            return Err(format!(
                "{gap}; the edges of the sketched face are not used: {reason}"
            ));
        }
    };
    let Some(face) = found else {
        return match bordered(&faced, listed)? {
            Some(face) => faced.region(face, recovery),
            None => Err(gap(&faced, listed, recovery)?),
        };
    };
    let area = drawn.face_area(face)?;
    let whole = match bordered(&faced, listed) {
        Ok(Some(face)) => (faced.face_area(face)? - area).abs() <= EPS_SAME_AREA * area,
        _ => false,
    };
    if !whole {
        return Err(
            "the edges of the sketched face divide the region that the sketch curves close".into(),
        );
    }
    drawn.region(face, recovery)
}
