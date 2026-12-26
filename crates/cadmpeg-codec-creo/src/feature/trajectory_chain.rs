// SPDX-License-Identifier: Apache-2.0
//! The curve chain that a trajectory sweep definition stores with a copy of the
//! chain spline.

use crate::feature::definitions::FeatureDefinition;
use crate::psb::{complete_compact_int, Cursor};
use crate::surface::fillet::{read_points, read_scalars, MAX_FILLET_SPLINE_POINTS};

const LABEL: &[u8] = b"data(subft_crvedge_chn)\0";
const SPLINE_TYPE: u32 = 12;
const END_TANGENT_CONDITION: u32 = 0;

/// The interpolation spline of a stored chain, in the model length unit.
#[derive(Debug, Clone, PartialEq)]
pub(crate) struct ChainSpline {
    pub(crate) points: Vec<[f64; 3]>,
    /// The derivatives at the two ends with respect to the parameter.
    pub(crate) end_tangents: [[f64; 3]; 2],
    /// One strictly increasing parameter for each point.
    pub(crate) parameters: Vec<f64>,
}

pub(crate) fn holds_chain(body: &[u8]) -> bool {
    cadmpeg_core::bytes::find(body, LABEL).is_some()
}

/// The spline copy of the one curve chain that the definition body stores.
pub(crate) fn chain_spline(body: &[u8]) -> Option<ChainSpline> {
    let mut labels = cadmpeg_core::bytes::find_iter(body, LABEL);
    let label = labels.next()?;
    labels.next().is_none().then_some(())?;
    let mut cursor = Cursor::at(body, label.checked_add(LABEL.len())?);
    let expect = |cursor: &mut Cursor<'_>, bytes: &[u8]| cursor.take_slice_if(bytes).then_some(());
    let compact = |cursor: &mut Cursor<'_>| cursor.take_with(complete_compact_int);

    expect(&mut cursor, b"\xe3\xe0\x01chain_idx\0")?;
    compact(&mut cursor)?;
    expect(
        &mut cursor,
        b"\xe0\x00backup_ents(spline)\0\xe3\xe0\x01id\0",
    )?;
    compact(&mut cursor)?;
    expect(&mut cursor, b"\xe0\x01type\0")?;
    (compact(&mut cursor)? == SPLINE_TYPE).then_some(())?;
    expect(&mut cursor, b"\xe0\x00gen_info\0\xe2\xe0\x01flip\0")?;
    cursor.take_slice_if(b"\xf1");
    compact(&mut cursor)?;
    expect(&mut cursor, b"\xe0\x01tan_cond\0")?;
    (compact(&mut cursor)? == END_TANGENT_CONDITION).then_some(())?;

    expect(&mut cursor, b"\xe0\x02i_pnts\0\xf9")?;
    let count = usize::try_from(compact(&mut cursor)?).ok()?;
    (2..=MAX_FILLET_SPLINE_POINTS)
        .contains(&count)
        .then_some(())?;
    expect(&mut cursor, b"\x03")?;
    let points = cursor.take_with(|data, at| read_points(data, at, count))?;
    expect(&mut cursor, b"\xe0\x02end_tangts\0\xf9\x02\x03")?;
    // Each end is a triple of its own: a scalar run does not cross from one to
    // the other.
    let mut end = || {
        cursor
            .take_with(|data, at| read_points(data, at, 1))?
            .first()
            .copied()
    };
    let end_tangents = [end()?, end()?];
    expect(&mut cursor, b"\xe0\x02params\0\xf8")?;
    (usize::try_from(compact(&mut cursor)?).ok()? == count).then_some(())?;
    let parameters = cursor.take_with(|data, at| read_scalars(data, at, count))?;
    parameters
        .windows(2)
        .all(|pair| matches!(pair, [low, high] if low < high))
        .then_some(())?;
    expect(&mut cursor, b"\xe0\x01attributes\0")?;
    Some(ChainSpline {
        points,
        end_tangents,
        parameters,
    })
}

/// Whether the definition holds the stored chain of a sweep and draws no
/// entity. It describes the path, so it is not a section of its feature.
pub(crate) fn is_trajectory_chain(definition: &FeatureDefinition) -> bool {
    definition.segments.is_none()
        && definition.trim_entities.is_none()
        && holds_chain(&definition.body)
}

/// Whether the definition is a trajectory chain with no drawn or saved entity
/// and no dimension, which states no sketch.
pub(crate) fn is_empty_trajectory_chain(definition: &FeatureDefinition) -> bool {
    is_trajectory_chain(definition)
        && definition.dimensions.is_none()
        && definition
            .saved_section
            .as_ref()
            .is_none_or(|section| section.entities.is_empty())
}

#[cfg(test)]
mod tests {
    use super::{chain_spline, is_empty_trajectory_chain, is_trajectory_chain};
    use crate::feature::definitions::{
        FeatureDefinition, FeatureSavedCircle, FeatureSavedEntity, FeatureSavedSection,
    };
    use crate::test_support::{blank_definition, chain_payload};

    #[test]
    fn the_chain_backup_states_its_spline() {
        let spline = chain_spline(&chain_payload()).expect("complete chain record");
        assert_eq!(spline.points, [[0.0; 3], [20.0, 0.0, 0.0]]);
        assert_eq!(spline.end_tangents, [[1.0, 0.0, 0.0]; 2]);
        assert_eq!(spline.parameters, [0.0, 20.0]);
        assert_eq!(chain_spline(b"no records"), None);
    }

    #[test]
    fn another_chain_layout_is_unread() {
        let replace = |from: &[u8], to: &[u8]| {
            let mut payload = chain_payload();
            let at = cadmpeg_core::bytes::find(&payload, from).expect("field");
            payload.splice(at..at + from.len(), to.iter().copied());
            payload
        };
        let mut truncated = chain_payload();
        truncated.pop();
        for (label, payload) in [
            ("another entity", replace(b"(spline)", b"(splinf)")),
            ("another type", replace(b"type\0\x0c", b"type\0\x0d")),
            (
                "another end condition",
                replace(b"tan_cond\0\x00", b"tan_cond\0\x03"),
            ),
            (
                "another parameter count",
                replace(b"\xf8\x02\x18", b"\xf8\x03\x18"),
            ),
            ("two chains", [chain_payload(), chain_payload()].concat()),
            ("truncated", truncated),
        ] {
            assert_eq!(chain_spline(&payload), None, "{label}");
        }
    }

    #[test]
    fn only_an_empty_trajectory_chain_states_no_sketch() {
        let holding = |body| FeatureDefinition {
            body,
            ..blank_definition(917, Some(7))
        };
        assert!(is_empty_trajectory_chain(&holding(chain_payload())));
        assert!(!is_empty_trajectory_chain(&holding(Vec::new())));
        let drawn = FeatureDefinition {
            saved_section: Some(FeatureSavedSection {
                entities: vec![FeatureSavedEntity::Circle(FeatureSavedCircle {
                    entity_id: 2,
                    center: [None; 3],
                    radius: None,
                    body: Vec::new(),
                    offset: 0,
                })],
                offset: 0,
            }),
            ..holding(chain_payload())
        };
        assert!(is_trajectory_chain(&drawn));
        assert!(!is_empty_trajectory_chain(&drawn));
    }
}
