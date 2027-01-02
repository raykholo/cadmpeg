// SPDX-License-Identifier: Apache-2.0
//! The region that one listed edge borders, where the listed edge closes no source loop by
//! itself.
//!
//! The sketch curves split where they meet. The edges of the body face that carries the sketch
//! close the region where the sketch curves leave it open.

use std::rc::Rc;

use super::construction::{Net, MEET};
use super::{
    Edge, Mapping, Point2, Recovery, SolvedEntity, SolvedGeometry, SolvedSketch, TrimmedRegion,
    BUDGET_LOSS,
};

/// Two readings of one region are the same where their areas differ by no more than this part of
/// the area.
pub(super) const EPS_SAME_AREA: f64 = 1e-9;

const DIVIDED: &str =
    "the edges of the sketched face divide the region that the sketch curves close";

/// Whether `curve` is a line that covers one edge of the sketched face and runs the other way.
pub(super) fn runs_against_face_edge(solved: &SolvedSketch, curve: &SolvedEntity) -> bool {
    let SolvedGeometry::Line { start, end } = &curve.geometry else {
        return false;
    };
    let meet = |a: &Point2, b: &Point2| (a.u - b.u).hypot(a.v - b.v) <= MEET;
    solved.face.as_ref().is_ok_and(|edges| {
        edges.iter().any(|edge| {
            matches!(&edge.curve.geometry, SolvedGeometry::Line { start: from, end: to }
                if meet(start, to) && meet(end, from))
        })
    })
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

/// The arrangement of `solved` with the edges of the sketched face. None where the face has none.
pub(super) fn with_face(
    solved: &SolvedSketch,
    recovery: &mut Recovery,
) -> Mapping<Option<Rc<Net>>> {
    match &solved.face {
        Ok(edges) if edges.is_empty() => return Ok(None),
        Ok(edges) => Net::of(solved, edges, recovery).and_then(|net| {
            net.require_clear_ends(recovery)?;
            Ok(Some(net))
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
    })
}

/// Whether the faces `found` of `net` have the areas `areas`.
fn same_areas(net: &Net, found: &[usize], mut areas: Vec<f64>) -> Mapping<bool> {
    let mut found = found
        .iter()
        .map(|face| net.face_area(*face))
        .collect::<Mapping<Vec<_>>>()?;
    found.sort_by(f64::total_cmp);
    areas.sort_by(f64::total_cmp);
    Ok(found.len() == areas.len()
        && found
            .iter()
            .zip(&areas)
            .all(|(found, area)| (found - area).abs() <= EPS_SAME_AREA * area))
}

/// Refuses the regions of `areas` when an edge of the sketched face divides or can divide one.
/// `find` gives the faces that the same pick names in the net with the face edges.
pub(super) fn all_undivided(
    solved: &SolvedSketch,
    areas: Vec<f64>,
    find: impl FnOnce(&Net, &mut Recovery) -> Mapping<Vec<usize>>,
    recovery: &mut Recovery,
) -> Mapping<()> {
    let Some(faced) = with_face(solved, recovery)? else {
        return Ok(());
    };
    let found = find(&faced, recovery)?;
    if same_areas(&faced, &found, areas)? {
        Ok(())
    } else {
        Err(DIVIDED.into())
    }
}

/// The one part that borders `listed`, where the edges of the sketched face divide a region of
/// `area`. None where they do not divide it.
fn part(
    solved: &SolvedSketch,
    area: f64,
    listed: &[Edge],
    recovery: &mut Recovery,
) -> Mapping<Option<TrimmedRegion>> {
    match one_part(solved, area, |net, _| Ok(beside_all(net, listed)), recovery)? {
        Some((faced, face)) => faced.region(face, recovery).map(Some),
        None => Ok(None),
    }
}

/// The one part, in the arrangement with the edges of the sketched face, of a region of `area`
/// that these edges divide. `find` gives the faces that the pick names there. None where the
/// edges do not divide the region.
pub(super) fn one_part(
    solved: &SolvedSketch,
    area: f64,
    find: impl FnOnce(&Net, &mut Recovery) -> Mapping<Vec<usize>>,
    recovery: &mut Recovery,
) -> Mapping<Option<(Rc<Net>, usize)>> {
    let Some(faced) = with_face(solved, recovery)? else {
        return Ok(None);
    };
    let found = find(&faced, recovery)?;
    if same_areas(&faced, &found, vec![area])? {
        return Ok(None);
    }
    match found.as_slice() {
        [face] => Ok(Some((faced, *face))),
        _ => Err(DIVIDED.into()),
    }
}

/// The faces of `net` that border every part of `listed` on its stated side.
fn beside_all(net: &Net, listed: &[Edge]) -> Vec<usize> {
    listed
        .iter()
        .map(|edge| net.bordering(edge))
        .reduce(|all, faces| all.intersection(&faces).copied().collect())
        .unwrap_or_default()
        .into_iter()
        .collect()
}

/// What the edges of the sketched face do to a region that the source loops gave.
pub(super) enum Imprint {
    /// They do not divide it.
    Whole,
    /// They divide it, and the pick names this part.
    Part(TrimmedRegion),
    /// The arrangement does not hold each curve and face edge, so it does not show this.
    Unchecked,
}

/// The part that borders `listed` of a region that the source loops gave, where the edges of the
/// sketched face divide that region. Refuses where an edge of the face has no reading.
pub(super) fn imprinted(
    solved: &SolvedSketch,
    listed: &[Edge],
    recovery: &mut Recovery,
) -> Mapping<Imprint> {
    match &solved.face {
        Ok(edges) if edges.is_empty() => return Ok(Imprint::Whole),
        Ok(_) => {}
        Err(_) => {
            with_face(solved, recovery)?;
        }
    }
    let within = |reason: String| {
        if reason == BUDGET_LOSS {
            Err(reason)
        } else {
            Ok(Imprint::Unchecked)
        }
    };
    let drawn = match Net::of(solved, &[], recovery) {
        Ok(net) => net,
        Err(reason) => return within(reason),
    };
    let [face] = beside_all(&drawn, listed)[..] else {
        return Ok(Imprint::Unchecked);
    };
    if let Err(reason) = with_face(solved, recovery) {
        return within(reason);
    }
    Ok(
        match part(solved, drawn.face_area(face)?, listed, recovery)? {
            Some(part) => Imprint::Part(part),
            None => Imprint::Whole,
        },
    )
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
    let faces = beside_all(&net, listed);
    let [face] = faces.as_slice() else {
        return Err("the listed edges do not border one common region".into());
    };
    net.require_clear_ends(recovery)?;
    if let Some(part) = part(solved, net.face_area(*face)?, listed, recovery)? {
        return Ok(Some(part));
    }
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
        let listed = std::slice::from_ref(listed);
        if let Some(part) = part(solved, drawn.face_area(face)?, listed, recovery)? {
            return Ok(part);
        }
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
