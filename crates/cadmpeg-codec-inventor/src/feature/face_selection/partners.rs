// SPDX-License-Identifier: Apache-2.0
//! Shell input faces inferred from offset partners in the result state.

use super::*;
use crate::feature::history_views::ResultStates;
use cadmpeg_ir::geometry::analytic::PlaneSurface;
use cadmpeg_ir::geometry::{InlineSurface, SolvedSurfaceGeometry};

#[derive(Clone)]
struct Sample {
    surface: InlineSurface,
    reversed: bool,
}

fn sample(face: &Record, records: &HashMap<i64, Option<&Record>>) -> Result<Sample, &'static str> {
    match classify_surface(face, records) {
        Surface::Plane => (),
        Surface::Cone { sine, .. } if sine.abs() <= EPS_CYLINDER_SINE => (),
        _ => return Err("unsupported-surface"),
    }
    let surface = surface_record(face, records).ok_or("unread-surface")?;
    let mut surface = surface.clone();
    if super::super::edge_selection::history_section(&surface.name) {
        if let Some(Token::Ident(kind)) = surface.tokens.first() {
            surface.name = kind.clone();
        }
    }
    let reversed = match face.chunk(8) {
        Some(Token::True) => true,
        Some(Token::False) => false,
        _ => return Err("unread-sense"),
    };
    let (geometry, inward) =
        cadmpeg_asm::brep::geometry::decode_surface(&surface).ok_or("unsupported-surface")?;
    let reversed = reversed ^ inward;
    let surface = match geometry {
        SolvedSurfaceGeometry::Plane(plane) => {
            let normal = *plane.frame().axis().as_raw() * if reversed { -1.0 } else { 1.0 };
            InlineSurface::Plane(
                PlaneSurface::try_new(
                    *plane.origin().as_raw(),
                    normal,
                    *plane.frame().reference().as_raw(),
                )
                .map_err(|_| "unread-plane")?,
            )
        }
        SolvedSurfaceGeometry::Cylinder(cylinder) => InlineSurface::Cylinder(cylinder),
        _ => return Err("unsupported-surface"),
    };
    Ok(Sample { surface, reversed })
}

fn partners(a: &Sample, b: &Sample, offset: f64) -> bool {
    match (&a.surface, &b.surface) {
        (InlineSurface::Plane(a), InlineSurface::Plane(b)) => {
            let n = a.frame().axis().as_raw();
            let m = b.frame().axis().as_raw();
            (n.dot(*m) + 1.0).abs() <= EPS_CONE_RATIO
                && ((*b.origin().as_raw() - *a.origin().as_raw()).dot(*n) - offset).abs()
                    <= EPS_THREAD_DIAMETER_MM
        }
        (InlineSurface::Cylinder(x), InlineSurface::Cylinder(y)) => {
            let axis = x.frame().axis().as_raw();
            let delta = *y.origin().as_raw() - *x.origin().as_raw();
            a.reversed != b.reversed
                && (axis.dot(*y.frame().axis().as_raw()).abs() - 1.0).abs() <= EPS_CONE_RATIO
                && (delta - *axis * delta.dot(*axis)).norm() <= EPS_THREAD_DIAMETER_MM
                && (y.radius().get()
                    - x.radius().get()
                    - offset * if a.reversed { -1.0 } else { 1.0 })
                .abs()
                    <= EPS_THREAD_DIAMETER_MM
        }
        _ => false,
    }
}

fn removed(
    input: &[Sample],
    output: &[Sample],
    count: usize,
    offset: f64,
) -> Result<Vec<InlineSurface>, &'static str> {
    if !offset.is_finite() || offset == 0.0 {
        return Err("non-positive-thickness");
    }
    let budget =
        cadmpeg_core::decode::WorkBudget::new(crate::feature::history_states::MAX_STATE_SCAN_WORK);
    let mut result = Vec::new();
    for face in input {
        if !budget.charge_by(cadmpeg_core::decode::work_units(output.len())) {
            return Err("work-budget");
        }
        match output
            .iter()
            .filter(|other| partners(face, other, offset))
            .count()
        {
            0 => result.push(face.surface.clone()),
            1 => (),
            _ => return Err("multiple-partners"),
        }
    }
    if result.len() != count {
        return Err("unequal-counts");
    }
    Ok(result)
}

fn single_body(count: usize) -> Result<(), &'static str> {
    if count == 1 {
        Ok(())
    } else {
        Err("multiple-bodies")
    }
}

fn missing_selectors(stored: bool) -> Result<(), &'static str> {
    if stored {
        Err("stored-selector-not-joined")
    } else {
        Ok(())
    }
}

fn states(
    closed: &crate::feature::history_states::Closed<'_>,
    ordinal: u32,
) -> Result<(Vec<Sample>, Vec<Sample>), &'static str> {
    let input = ordinal.checked_sub(1).ok_or("unbound-input-state")?;
    for state in [input, ordinal] {
        single_body(
            closed
                .index
                .states
                .get(state as usize)
                .ok_or("unbound-state")?
                .body_keys
                .len(),
        )?;
    }
    let archive = closed.archive().ok_or("unread-archive")?;
    let budget =
        cadmpeg_core::decode::WorkBudget::new(crate::feature::history_states::MAX_STATE_SCAN_WORK);
    let mut visited = 0;
    let mut found = HashMap::new();
    let mut failure = None;
    let complete = cadmpeg_asm::history::walk_entity_versions(
        &closed.views,
        closed.active_count,
        &closed.archived_ids,
        |_, versions| {
            let state = closed.views.len().checked_sub(visited + 1);
            visited += 1;
            if failure.is_some() {
                return;
            }
            if !budget.charge_by(cadmpeg_core::decode::work_units(versions.len())) {
                failure = Some("work-budget");
                return;
            }
            if state != Some(input as usize) && state != Some(ordinal as usize) {
                return;
            }
            let records = versions
                .iter()
                .map(|(slot, revision)| (*slot, archive.get(revision)))
                .collect::<HashMap<_, _>>();
            let mut live = records
                .iter()
                .filter_map(|(slot, r)| Some((*slot, (*r)?)))
                .collect::<Vec<_>>();
            live.sort_by_key(|(slot, _)| *slot);
            let samples = live
                .into_iter()
                .filter(|(_, r)| is_face(r))
                .map(|(_, r)| sample(r, &records))
                .collect::<Result<Vec<_>, _>>();
            match samples {
                Ok(samples) => {
                    found.insert(state, samples);
                }
                Err(reason) => failure = Some(reason),
            }
        },
    );
    if let Some(reason) = failure {
        return Err(reason);
    }
    if !complete {
        return Err("unclosed-history");
    }
    Ok((
        found
            .remove(&Some(input as usize))
            .ok_or("unread-input-state")?,
        found
            .remove(&Some(ordinal as usize))
            .ok_or("unread-output-state")?,
    ))
}

pub(crate) fn project(
    ctx: &DecodeContext<'_>,
    nodes: &[Node],
    operations: &mut Operations,
    inventory: &crate::feature::FeatureInventory,
    states_read: Option<&dyn ResultStates>,
) -> Result<(), CodecError> {
    for node in nodes {
        let Some(Operation::Shell {
            removed: operand,
            thickness,
            direction,
            overrides,
        }) = operations.get_mut(&node.record)
        else {
            continue;
        };
        let FaceRead::Native(native) = operand else {
            continue;
        };
        let Some(feature) = inventory.features.iter().find(|f| f.id() == node.record) else {
            continue;
        };
        let token = feature.identity.segment_token.as_str();
        let Some(collection) = inventory.properties.iter().find(|p| p.id() == *native) else {
            continue;
        };
        let listed = selection_sources(collection, |reference| {
            inventory.properties.iter().find(|p| {
                p.identity.segment_token == token
                    && Some(p.identity.record_ordinal) == reference.record_ordinal()
            })
        });
        let Some(listed) = listed.filter(|v| !v.is_empty()) else {
            continue;
        };
        let stored = listed.iter().any(|(_, selector)| {
            inventory
                .edge_inputs
                .segment_sources
                .contains(&(token.to_owned(), *selector))
        });
        let outcome = (|| {
            missing_selectors(stored)?;
            if !overrides.is_empty() {
                return Err("thickness-overrides");
            }
            let offset = match direction {
                Some(0) => -thickness.get(),
                Some(1) => thickness.get(),
                _ => return Err("unread-side"),
            };
            let closed = states_read
                .and_then(|s| s.chain())
                .ok_or("unbound-history")?;
            let ordinal = *closed
                .index
                .first
                .get(&feature.header.source_index)
                .ok_or("unbound-feature")?;
            let (input, output) = states(closed, ordinal)?;
            removed(&input, &output, listed.len(), offset)
        })();
        let note = match outcome {
            Ok(samples) => {
                ctx.charge_entities(
                    cadmpeg_core::decode::u64_from_index(samples.len()),
                    "infer Shell removed faces",
                )?;
                let faces = listed
                    .iter()
                    .zip(samples)
                    .map(|((_, selector), sample)| {
                        Ok(InputFace {
                            id: face_id(token, *selector)?,
                            selector: *selector,
                            sample: Some(sample),
                        })
                    })
                    .collect::<Result<Vec<_>, CodecError>>()?;
                *operand = FaceRead::Historical {
                    faces,
                    unresolved: Vec::new(),
                    native: native.clone(),
                };
                crate::loss::InventorLossCode::FeatureShellPartnersAssumed.note(format!("{}: input faces without offset partners are assumed removed; selectors in list order are paired with faces in state record order.", feature.id()))
            }
            Err(reason) => crate::loss::InventorLossCode::FeatureShellPartnersRefused
                .note(format!("{}: {reason}", feature.id())),
        };
        inventory.edge_inputs.shell_notes.borrow_mut().push(note);
    }
    Ok(())
}

pub(crate) fn losses(
    inventory: &crate::feature::FeatureInventory,
) -> Vec<cadmpeg_ir::report::loss::LossNote> {
    inventory.edge_inputs.shell_notes.borrow().clone()
}

#[cfg(test)]
mod tests {
    #[test]
    fn existing_selector_cannot_use_inference() {
        assert_eq!(
            super::missing_selectors(true),
            Err("stored-selector-not-joined")
        );
        assert_eq!(super::missing_selectors(false), Ok(()));
    }
    #[test]
    fn multiple_or_empty_bodies_refuse() {
        for count in [0, 2, 3] {
            assert_eq!(super::single_body(count), Err("multiple-bodies"));
        }
        assert_eq!(super::single_body(1), Ok(()));
    }
    use super::*;
    use cadmpeg_ir::geometry::analytic::CylinderSurface;
    use cadmpeg_ir::math::{Point3, Vector3};

    fn plane(z: f64, sign: f64) -> Sample {
        Sample {
            surface: InlineSurface::Plane(
                PlaneSurface::try_new(
                    Point3::new(0., 0., z),
                    Vector3::new(0., 0., sign),
                    Vector3::new(1., 0., 0.),
                )
                .unwrap(),
            ),
            reversed: sign < 0.,
        }
    }
    fn cylinder(radius: f64, reversed: bool) -> Sample {
        Sample {
            surface: InlineSurface::Cylinder(
                CylinderSurface::try_new(
                    Point3::new(0., 0., 0.),
                    Vector3::new(0., 0., 1.),
                    Vector3::new(1., 0., 0.),
                    radius,
                )
                .unwrap(),
            ),
            reversed,
        }
    }
    #[test]
    fn plane_removed_and_kept_faces() {
        let input = [plane(0., 1.), plane(8., 1.)];
        let found = removed(&input, &[plane(-2., -1.)], 1, -2.).unwrap();
        assert_eq!(found, vec![input[1].surface.clone()]);
    }
    #[test]
    fn multiple_removed_faces_keep_input_order() {
        let input = [plane(8., -1.), plane(0., 1.), plane(16., 1.)];
        assert_eq!(
            removed(&input, &[plane(-2., -1.)], 2, -2.).unwrap(),
            vec![input[0].surface.clone(), input[2].surface.clone()]
        );
    }
    #[test]
    fn cylinder_partners_use_radial_side_and_opposite_sense() {
        assert!(partners(&cylinder(8., false), &cylinder(6., true), -2.));
        assert!(partners(&cylinder(8., false), &cylinder(10., true), 2.));
        assert!(!partners(&cylinder(8., false), &cylinder(6., false), -2.));
    }
    #[test]
    fn unequal_counts_refuse() {
        assert_eq!(
            removed(&[plane(0., 1.)], &[], 2, -2.),
            Err("unequal-counts")
        );
    }
    #[test]
    fn ambiguous_partners_refuse() {
        assert_eq!(
            removed(
                &[plane(0., 1.)],
                &[plane(-2., -1.), plane(-2., -1.)],
                0,
                -2.
            ),
            Err("multiple-partners")
        );
    }
    #[test]
    fn nonpositive_or_nonfinite_thickness_refuses() {
        for offset in [0., f64::NAN, f64::INFINITY] {
            assert_eq!(removed(&[], &[], 0, offset), Err("non-positive-thickness"));
        }
    }
    #[test]
    fn unsupported_surface_refuses() {
        let face = Record {
            index: 0,
            name: "face".into(),
            tokens: vec![
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(-1),
                Token::Ref(1),
                Token::False,
            ]
            .into(),
            offset: 0,
            len: 0,
        };
        let surface = Record {
            index: 1,
            name: "sphere".into(),
            tokens: vec![Token::Position([0., 0., 0.]), Token::Double(2.)].into(),
            offset: 0,
            len: 0,
        };
        assert_eq!(
            sample(&face, &HashMap::from([(1, Some(&surface))])).err(),
            Some("unsupported-surface")
        );
    }
}
