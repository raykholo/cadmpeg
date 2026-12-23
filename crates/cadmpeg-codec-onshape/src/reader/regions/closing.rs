// SPDX-License-Identifier: Apache-2.0
//! The region that one listed edge borders, where the listed edge closes no source loop by
//! itself.
//!
//! The sketch curves split where they meet. The edges of the body face that carries the sketch
//! close the region where the sketch curves leave it open.

use super::arrangement::{Net, MEET};
use super::{Edge, Mapping, Recovery, SolvedSketch, TrimmedRegion, BUDGET_LOSS};

/// Two readings of one region are the same where their areas differ by no more than this part of
/// the area.
const EPS_SAME_AREA: f64 = 1e-9;

/// The region that a listed edge borders.
pub(super) struct Closed {
    pub(super) region: TrimmedRegion,
    /// Why the edges of the sketched face are unread, so that they could divide the region.
    pub(super) face_unread: Option<String>,
}

/// The face of `net` that borders `listed`; none where no face does.
fn bordered(net: &Net, listed: &Edge) -> Mapping<Option<usize>> {
    let faces: Vec<usize> = net.bordering(listed).into_iter().collect();
    match faces.as_slice() {
        [] => Ok(None),
        [face] => Ok(Some(*face)),
        _ => Err("more than one region borders the listed edge on the stated side".into()),
    }
}

/// Why no region of `net` borders `listed`.
fn gap(net: &Net, listed: &Edge, recovery: &mut Recovery) -> Mapping<String> {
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

/// The one region that borders the part `listed` of a sketch curve on its stated side.
pub(super) fn region(
    solved: &SolvedSketch,
    listed: &Edge,
    recovery: &mut Recovery,
) -> Mapping<Closed> {
    let whole = |region| Closed {
        region,
        face_unread: None,
    };
    let drawn = Net::new(solved, &[], recovery)?;
    let found = bordered(&drawn, listed)?;
    let edges = match &solved.face {
        Ok(edges) if edges.is_empty() => {
            return match found {
                Some(face) => drawn.region(face, recovery).map(whole),
                None => Err(gap(&drawn, listed, recovery)?),
            };
        }
        Ok(edges) => Net::new(solved, edges, recovery),
        Err(reason) => Err(reason.clone()),
    };
    let faced = match (found, edges) {
        (_, Ok(net)) => net,
        (_, Err(reason)) if reason == BUDGET_LOSS => return Err(reason),
        (Some(face), Err(reason)) => {
            return Ok(Closed {
                region: drawn.region(face, recovery)?,
                face_unread: Some(reason),
            });
        }
        (None, Err(reason)) => {
            let gap = gap(&drawn, listed, recovery)?;
            return Err(format!(
                "{gap}; the edges of the sketched face are not used: {reason}"
            ));
        }
    };
    let Some(face) = found else {
        return match bordered(&faced, listed)? {
            Some(face) => faced.region(face, recovery).map(whole),
            None => Err(gap(&faced, listed, recovery)?),
        };
    };
    let area = drawn.face_area(face)?;
    let undivided = match bordered(&faced, listed) {
        Ok(Some(face)) => (faced.face_area(face)? - area).abs() <= EPS_SAME_AREA * area,
        _ => false,
    };
    if !undivided {
        return Err(
            "the edges of the sketched face divide the region that the sketch curves close".into(),
        );
    }
    drawn.region(face, recovery).map(whole)
}
