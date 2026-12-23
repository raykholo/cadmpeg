// SPDX-License-Identifier: Apache-2.0
//! Construction surface operations.

use crate::extents::{
    double_slot, is, measure_slot, named, slot, MM_PER_M, SIDE_AGAINST, SIDE_ALONG,
};
use crate::features::{construction_span, feature_id, Kind, Listed};
use crate::layout::construction_offset_slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::dressup::{Offset, OffsetResult, OffsetSet};
use cadmpeg_ir::design::options::{Boolean, SheetOutput, Solidify};
use cadmpeg_ir::design::selection::NativeSelections;
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::topology::Unstated;
use std::collections::BTreeMap;

/// The function of an offset copy of faces.
pub(crate) const OFFSET_FUNCTION: &str = "JMOffsetSurfaceAssocFunc";

/// The listed constructions that are not suppressed.
pub(crate) fn active(listed: &[Listed]) -> impl Iterator<Item = &Listed> {
    listed.iter().filter(|entry| {
        matches!(entry.kind, Kind::Construction(_)) && entry.suppressed != Some(true)
    })
}

/// Whether the body entries leave no construction body without a listed
/// feature: no entry states a construction body, or each active construction
/// has one entry.
pub(crate) fn states_each_body(listed: &[Listed], entries: usize) -> bool {
    entries == 0 || entries == active(listed).count()
}

/// An offset whose operands read, and what its losses state.
struct ReadOffset {
    operation: FeatureOperation,
    /// Whether every selected face states its carrier.
    faces_read: bool,
    /// Why the offset direction does not read.
    side_unread: Option<String>,
}

/// The sign of the distance along the outward face normals that a side value
/// states.
fn side_sign(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<f64, String> {
    let side = double_slot(
        cluster,
        types,
        object,
        end,
        construction_offset_slots::SIDE,
        "offset side",
    )?;
    if is(side, SIDE_ALONG) {
        Ok(1.0)
    } else if is(side, SIDE_AGAINST) {
        Ok(-1.0)
    } else {
        Err(format!("the offset side {side} is not 1 or 2"))
    }
}

fn read_offset(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<ReadOffset, String> {
    let distance = measure_slot(
        cluster,
        types,
        object,
        end,
        construction_offset_slots::DISTANCE,
        "surface offset distance",
    )?;
    let (sign, side_unread) = match side_sign(cluster, types, object, end) {
        Ok(sign) => (sign, None),
        Err(reason) => (1.0, Some(reason)),
    };
    // A zero offset copies the faces in place and has no sign.
    let signed = if distance == 0.0 {
        0.0
    } else {
        sign * distance
    };
    let distance = Some(Dimension::Literal(
        Length::new(signed * MM_PER_M).ok_or("the offset distance is out of range")?,
    ));
    let proxy = slot(object, end, construction_offset_slots::FACES)?;
    let (proxy_object, proxy_class) = named(cluster, types, proxy, "offset faces")?;
    if proxy_class != "CLSID_JMTopologyProxy" {
        return Err("the offset faces object is not a topology proxy".into());
    }
    let (mut faces, faces_read) = crate::proxy::face_selection(&proxy_object);
    faces.native = Some(
        NativeSelections::try_from(vec![format!("solidedge:proxy:{proxy:#x}")])
            .map_err(|_| "the offset selection is invalid")?,
    );
    Ok(ReadOffset {
        operation: FeatureOperation::Offset(Box::new(Offset {
            sets: vec![OffsetSet { faces, distance }],
            result: OffsetResult::Copy(SheetOutput {
                solid: Some(Solidify::IfClosed),
                boolean: Some(Boolean::NewBody),
            }),
            join: None,
            face_meeting: None,
            native_options: BTreeMap::new(),
            source_settings: BTreeMap::new(),
        })),
        faces_read,
        side_unread,
    })
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in listed {
        let Kind::Construction(function) = &entry.kind else {
            continue;
        };
        if let Some(suppressed) = entry.suppressed {
            losses.push(
                SolidEdgeLossCode::FeatureConstructionStateAssumed.note(format!(
                "feature object {:#x}: the suppressed state {suppressed} of the construction is \
                 read from the state-word bit of a part function",
                entry.object
            )),
            );
        }
        if function.as_deref() != Some(OFFSET_FUNCTION) {
            continue;
        }
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = construction_span(&object) else {
            continue;
        };
        let Some(feature) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
        else {
            continue;
        };
        let read = match read_offset(cluster, types, &object, end) {
            Ok(read) => read,
            Err(reason) => {
                feature.unstated = Some(Unstated::Members);
                losses.push(
                    SolidEdgeLossCode::FeatureConstructionOffsetUnread
                        .note(format!("feature object {:#x}: {reason}", entry.object)),
                );
                continue;
            }
        };
        feature.definition.operation = read.operation;
        if !read.faces_read {
            feature.unstated = Some(Unstated::Members);
            losses.push(SolidEdgeLossCode::FeatureSelectionUnread.note(format!(
                "feature object {:#x}: the faces that the offset selects are not all read: a record states no plane, cylinder or spline surface, or the record count differs from the stored count",
                entry.object
            )));
        }
        let direction = read.side_unread.map_or_else(
            || "side 1 is read against the outward face normals and side 2 along them".to_owned(),
            |reason| format!("{reason}, so the offset is stated along the outward face normals"),
        );
        losses.push(
            SolidEdgeLossCode::FeatureConstructionOffsetAssumed.note(format!(
                "feature object {:#x}: the offset is read as a copy of the selected faces into a \
             construction body, which is a solid where the faces enclose a volume; {direction}",
                entry.object
            )),
        );
    }
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]
    use super::*;
    use crate::psm::SpaceMap;
    use crate::test_support::{cluster_and_map, type_table, Object as Stored};

    /// An offset by 25 mm whose slots start 8 bytes after the frame start.
    fn objects(side: f64) -> Vec<Stored> {
        let mut body = vec![0; 128];
        for (at, id) in [(68, 3_u32), (96, 5), (124, 4)] {
            body[at..at + 4].copy_from_slice(&id.to_le_bytes());
        }
        let mut dimension = vec![0; 182];
        dimension[116..120].copy_from_slice(&1_u32.to_le_bytes());
        dimension[120..124].copy_from_slice(&3_u32.to_le_bytes());
        dimension[170..174].copy_from_slice(&3_u32.to_le_bytes());
        dimension[174..182].copy_from_slice(&0.025_f64.to_le_bytes());
        [
            (1, 0, body),
            (3, 1, vec![]),
            (4, 2, dimension),
            (5, 3, side.to_le_bytes().to_vec()),
        ]
        .into_iter()
        .map(|(id, form, body)| Stored {
            id,
            form,
            flags: 0,
            body,
        })
        .collect()
    }

    fn read(objects: &[Stored]) -> Result<ReadOffset, String> {
        let (bytes, map) = cluster_and_map(objects);
        let map = SpaceMap::parse(&map).unwrap();
        let cluster = Cluster::parse(&bytes, &map).unwrap();
        let types = TypeTable::parse(&type_table(
            &[
                "CLSID_JMConstruction",
                "CLSID_JMTopologyProxy",
                "CLSID_JDim",
                "Double Value Object",
            ],
            &[],
        ))
        .unwrap();
        read_offset(&cluster, &types, &cluster.object(1).unwrap(), 8)
    }

    fn distance(read: &ReadOffset) -> Dimension<Length> {
        let FeatureOperation::Offset(offset) = &read.operation else {
            panic!("offset")
        };
        offset.sets[0].distance.clone().unwrap()
    }

    #[test]
    fn the_side_value_gives_the_sign_of_the_distance() {
        for (side, expected) in [(1.0, -25.0), (2.0, 25.0)] {
            let read = read(&objects(side)).unwrap();
            assert_eq!(
                distance(&read),
                Dimension::Literal(Length::new(expected).unwrap())
            );
            assert_eq!(read.side_unread, None);
        }
    }

    #[test]
    fn a_zero_distance_has_no_sign() {
        let mut data = objects(1.0);
        data[2].body[174..182].fill(0);
        let Dimension::Literal(length) = distance(&read(&data).unwrap()) else {
            panic!("literal")
        };
        assert!(length.get() == 0.0 && length.get().is_sign_positive());
    }

    #[test]
    fn an_unread_side_keeps_the_distance_and_states_the_reason() {
        let mut empty = objects(1.0);
        empty[0].body[96..100].fill(0);
        for data in [objects(3.0), empty] {
            let read = read(&data).unwrap();
            assert_eq!(
                distance(&read),
                Dimension::Literal(Length::new(25.0).unwrap())
            );
            assert!(read.side_unread.is_some());
        }
    }

    #[test]
    fn the_offset_makes_a_body_of_its_own() {
        let FeatureOperation::Offset(offset) = read(&objects(1.0)).unwrap().operation else {
            panic!("offset")
        };
        assert_eq!(
            offset.result,
            OffsetResult::Copy(SheetOutput {
                solid: Some(Solidify::IfClosed),
                boolean: Some(Boolean::NewBody),
            })
        );
        assert!(offset.sets[0].faces.native.is_some());
    }

    #[test]
    fn an_entry_without_an_active_construction_is_not_accounted_for() {
        let listed = [Some(false), None, Some(true)].map(|suppressed| Listed {
            object: 1,
            kind: Kind::Construction(None),
            suppressed,
        });
        let accounted = [0, 1, 2, 3].map(|entries| states_each_body(&listed, entries));
        assert_eq!(accounted, [true, false, true, false]);
    }

    #[test]
    fn offset_rejects_wrong_classes_and_truncated_slots() {
        for target in [1, 2] {
            let mut data = objects(1.0);
            data[target].form = 0;
            assert!(read(&data).is_err());
        }
        for slot in [68, 124] {
            let mut data = objects(1.0);
            data[0].body.truncate(slot + 3);
            assert!(read(&data).is_err());
        }
        let mut data = objects(1.0);
        data[2].body.truncate(181);
        assert!(read(&data).is_err());
        let mut data = objects(1.0);
        data[2].body[174..182].copy_from_slice(&f64::NAN.to_le_bytes());
        assert!(read(&data).is_err());
    }
}
