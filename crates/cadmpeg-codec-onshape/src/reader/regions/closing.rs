// SPDX-License-Identifier: Apache-2.0
//! The region that one listed edge borders, where the listed edge closes no source loop by
//! itself.
//!
//! The sketch curves split where they meet. The edges of the body face that carries the sketch
//! close the region where the sketch curves leave it open.

use super::construction::{Net, MEET};
use super::{Edge, Mapping, Recovery, SolvedSketch, TrimmedRegion, BUDGET_LOSS};

/// Two readings of one region are the same where their areas differ by no more than this part of
/// the area.
const EPS_SAME_AREA: f64 = 1e-9;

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

/// Refuses a region of `area` that an edge of the sketched face divides or can divide.
/// `find` gives the faces that the same pick names in the net with the face edges.
pub(super) fn undivided(
    solved: &SolvedSketch,
    area: f64,
    find: impl FnOnce(&Net, &mut Recovery) -> Mapping<Vec<usize>>,
    recovery: &mut Recovery,
) -> Mapping<()> {
    all_undivided(solved, vec![area], find, recovery)
}

/// Refuses the regions of `areas` when an edge of the sketched face divides or can divide one.
/// `find` gives the faces that the same pick names in the net with the face edges.
pub(super) fn all_undivided(
    solved: &SolvedSketch,
    mut areas: Vec<f64>,
    find: impl FnOnce(&Net, &mut Recovery) -> Mapping<Vec<usize>>,
    recovery: &mut Recovery,
) -> Mapping<()> {
    let faced = match &solved.face {
        Ok(edges) if edges.is_empty() => return Ok(()),
        Ok(edges) => Net::of(solved, edges, recovery).and_then(|net| {
            net.require_clear_ends(recovery)?;
            Ok(net)
        }),
        Err(reason) => Err(reason.clone()),
    }
    .map_err(|reason| {
        if reason == BUDGET_LOSS {
            reason
        } else {
            format!(
                "the edges of the sketched face can divide the region and are not used: {reason}"
            )
        }
    })?;
    let mut found = find(&faced, recovery)?
        .into_iter()
        .map(|face| faced.face_area(face))
        .collect::<Mapping<Vec<_>>>()?;
    found.sort_by(f64::total_cmp);
    areas.sort_by(f64::total_cmp);
    let whole = found.len() == areas.len()
        && found
            .iter()
            .zip(&areas)
            .all(|(found, area)| (found - area).abs() <= EPS_SAME_AREA * area);
    if whole {
        Ok(())
    } else {
        Err("the edges of the sketched face divide the region that the sketch curves close".into())
    }
}

/// The one region that borders every part of `listed` on its stated side. None where the sketch
/// has curves that the arrangement does not hold.
pub(super) fn common(
    solved: &SolvedSketch,
    listed: &[Edge],
    recovery: &mut Recovery,
) -> Mapping<Option<TrimmedRegion>> {
    let net = match Net::of(solved, &[], recovery) {
        Ok(net) => net,
        Err(reason) if reason == BUDGET_LOSS => return Err(reason),
        Err(_) => return Ok(None),
    };
    let beside_all = |net: &Net| {
        listed
            .iter()
            .map(|edge| net.bordering(edge))
            .reduce(|all, faces| all.intersection(&faces).copied().collect())
            .unwrap_or_default()
    };
    let faces: Vec<usize> = beside_all(&net).into_iter().collect();
    let [face] = faces.as_slice() else {
        return Err("the listed edges do not border one common region".into());
    };
    net.require_clear_ends(recovery)?;
    undivided(
        solved,
        net.face_area(*face)?,
        |faced, _| Ok(beside_all(faced).into_iter().collect()),
        recovery,
    )?;
    net.region(*face, recovery).map(Some)
}

/// The one region that borders the part `listed` of a sketch curve on its stated side.
pub(super) fn region(
    solved: &SolvedSketch,
    listed: &Edge,
    recovery: &mut Recovery,
) -> Mapping<TrimmedRegion> {
    let drawn = Net::of(solved, &[], recovery)?;
    let found = bordered(&drawn, listed)?;
    if let Some(face) = found {
        drawn.require_clear_ends(recovery)?;
        undivided(
            solved,
            drawn.face_area(face)?,
            |faced, _| Ok(faced.bordering(listed).into_iter().collect()),
            recovery,
        )?;
        return drawn.region(face, recovery);
    }
    let edges = match &solved.face {
        Ok(edges) if edges.is_empty() => return Err(gap(&drawn, listed, recovery)?),
        Ok(edges) => Net::of(solved, edges, recovery),
        Err(reason) => Err(reason.clone()),
    };
    let faced = match edges {
        Ok(net) => net,
        Err(reason) if reason == BUDGET_LOSS => return Err(reason),
        Err(reason) => {
            let gap = gap(&drawn, listed, recovery)?;
            return Err(format!(
                "{gap}; the edges of the sketched face are not used: {reason}"
            ));
        }
    };
    match bordered(&faced, listed)? {
        Some(face) => {
            faced.require_clear_ends(recovery)?;
            faced.region(face, recovery)
        }
        None => Err(gap(&faced, listed, recovery)?),
    }
}
