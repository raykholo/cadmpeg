// SPDX-License-Identifier: Apache-2.0
//! Construction surface operations.

use crate::body_records::ConstructionBody;
use crate::extents::{measure_slot, named, slot, MM_PER_M};
use crate::features::{counted_name_end, feature_id, Kind, Listed};
use crate::layout::construction_offset_slots;
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::dressup::{Offset, OffsetResult, OffsetSet};
use cadmpeg_ir::design::options::{NativeOption, SheetOutput};
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::{
    Anchor, Members, NativeSelections, PickTarget, Picked, Picks, Selection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Length;
use std::collections::{BTreeMap, BTreeSet};

/// The native option of an offset that states the bodies it made.
const RESULT_BODY: &str = "result_body";

/// The listed construction objects.
fn constructions(listed: &[Listed]) -> impl Iterator<Item = &Listed> {
    listed.iter().filter(
        |entry| matches!(&entry.kind, Kind::Other(class) if class == "CLSID_JMConstruction"),
    )
}

fn function_end(bytes: &[u8]) -> Option<usize> {
    counted_name_end(bytes, b"JMOffsetSurfaceAssocFunc\0")
}

fn read_offset(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<(FeatureOperation, bool), String> {
    let distance = measure_slot(
        cluster,
        types,
        object,
        end,
        construction_offset_slots::DISTANCE,
        "surface offset distance",
    )?;
    let distance = Some(Dimension::Literal(
        Length::new(distance * MM_PER_M).ok_or("the offset distance is out of range")?,
    ));
    let source = slot(object, end, construction_offset_slots::SOURCE)?;
    let (_, source_class) = named(cluster, types, source, "offset source")?;
    if !matches!(source_class, "CLSID_JMPart" | "CLSID_JMConstruction") {
        return Err("the offset source has an unsupported class".into());
    }
    let proxy = slot(object, end, construction_offset_slots::FACES)?;
    let (proxy_object, proxy_class) = named(cluster, types, proxy, "offset faces")?;
    if proxy_class != "CLSID_JMTopologyProxy" {
        return Err("the offset faces object is not a topology proxy".into());
    }
    let native = Some(
        NativeSelections::try_from(vec![format!(
            "solidedge:feature:{source:#x}/proxy:{proxy:#x}"
        )])
        .map_err(|_| "the offset selection is invalid")?,
    );
    let (mut faces, complete) = crate::proxy::face_selection(&proxy_object);
    faces.native = native;
    let operation = FeatureOperation::Offset(Box::new(Offset {
        sets: vec![OffsetSet { faces, distance }],
        result: OffsetResult::Copy(SheetOutput {
            solid: None,
            boolean: None,
        }),
        join: None,
        face_meeting: None,
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    }));
    Ok((operation, complete))
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in constructions(listed) {
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some(end) = function_end(object.bytes) else {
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
        feature.unstated = Some(cadmpeg_ir::topology::Unstated::Members);
        let complete = match read_offset(cluster, types, &object, end) {
            Ok((operation, complete)) => {
                feature.definition.operation = operation;
                complete
            }
            Err(reason) => {
                losses.push(
                    SolidEdgeLossCode::FeatureConstructionOffsetUnread
                        .note(format!("feature object {:#x}: {reason}", entry.object)),
                );
                continue;
            }
        };
        let unresolved = if complete {
            feature.unstated = None;
            "the output closure is"
        } else {
            losses.push(SolidEdgeLossCode::FeatureSelectionUnread.note(format!(
                "feature object {:#x}: the faces that the offset selects are not all read: a record states no plane, cylinder or spline surface, or the record count differs from the stored count",
                entry.object
            )));
            "face membership and output closure are"
        };
        losses.push(SolidEdgeLossCode::FeatureConstructionOffsetAssumed.note(format!("feature object {:#x}: the counted offset-surface function is read as a copy offset; the dimension is read along the selected surface normals; {unresolved} not resolved", entry.object)));
    }
}

/// The saved bodies that a body identifier can name.
pub(crate) struct SavedBodies<'a> {
    /// The bodies by identifier. `None` where the document states no current
    /// state that holds them.
    pub(crate) keys: Option<&'a BTreeMap<u32, BodyId>>,
    /// Whether the saved bodies are the state after the last listed feature.
    pub(crate) at_end: bool,
}

/// The bodies that the construction `object` made: the bodies whose records
/// name it as their creator, and those whose records name their creator by
/// text and list it alone (§12.3).
fn result_bodies(object: u32, records: &[ConstructionBody]) -> BTreeSet<u32> {
    records
        .iter()
        .filter(|record| {
            record.creator.map_or_else(
                || record.features.len() == 1 && record.features.contains(&object),
                |creator| creator == object,
            )
        })
        .map(|record| record.body)
        .collect()
}

fn body_pick(body: u32, saved: &SavedBodies<'_>) -> Picked {
    Picked {
        target: PickTarget::Native { within: None },
        context: None,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("solidedge"),
            value: NativeNameValue::Integers(vec![i64::from(body)]),
        }),
        domain: None,
        witness: None,
        resolved: saved
            .keys
            .and_then(|keys| keys.get(&body))
            .map(|id| vec![EntityRef::Body(id.clone())]),
        resolution: None,
    }
}

/// State the bodies that each offset made, from the construction body records.
pub(crate) fn state_result_bodies(
    listed: &[Listed],
    records: &[ConstructionBody],
    saved: &SavedBodies<'_>,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for entry in constructions(listed).filter(|entry| entry.suppressed != Some(true)) {
        let Some(FeatureOperation::Offset(offset)) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
            .map(|feature| &mut feature.definition.operation)
        else {
            continue;
        };
        for record in records.iter().filter(|record| {
            record.creator.is_none()
                && record.features.len() > 1
                && record.features.contains(&entry.object)
        }) {
            losses.push(SolidEdgeLossCode::FeatureResultBodyUnread.note(format!(
                "feature object {:#x}: the record of construction body {} names its creator by \
                 text and lists several features; the body is not stated as a result",
                entry.object, record.body
            )));
        }
        let picks: Vec<_> = result_bodies(entry.object, records)
            .into_iter()
            .map(|body| body_pick(body, saved))
            .collect();
        if picks.is_empty() {
            continue;
        }
        let missing = picks.iter().filter(|pick| pick.resolved.is_none()).count();
        if saved.at_end && saved.keys.is_some() && missing > 0 {
            losses.push(SolidEdgeLossCode::FeatureResultBodyUnread.note(format!(
                "feature object {:#x}: {missing} result body identifier(s) name no saved body",
                entry.object
            )));
        }
        let (Some(name), Ok(members)) = (
            CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), RESULT_BODY),
            Members::new(picks),
        ) else {
            continue;
        };
        offset.native_options.insert(
            name,
            NativeOption::Selection(Selection {
                at: Anchor::Current,
                picks: Picks::Named(members),
                native: None,
            }),
        );
    }
}

#[cfg(test)]
mod tests {
    #![allow(clippy::unwrap_used)]
    use super::*;
    use crate::psm::SpaceMap;
    use crate::test_support::{cluster_and_map, type_table, Object as Stored};

    fn objects(source_class: u16) -> Vec<Stored> {
        let mut body = vec![0; 128];
        body[40..44].copy_from_slice(&2_u32.to_le_bytes());
        body[68..72].copy_from_slice(&3_u32.to_le_bytes());
        body[124..128].copy_from_slice(&4_u32.to_le_bytes());
        let mut dimension = vec![0; 182];
        dimension[116..120].copy_from_slice(&1_u32.to_le_bytes());
        dimension[120..124].copy_from_slice(&2_u32.to_le_bytes());
        dimension[170..174].copy_from_slice(&2_u32.to_le_bytes());
        dimension[174..182].copy_from_slice(&0.025_f64.to_le_bytes());
        vec![
            Stored {
                id: 1,
                form: 0,
                flags: 0,
                body,
            },
            Stored {
                id: 2,
                form: source_class,
                flags: 0,
                body: vec![],
            },
            Stored {
                id: 3,
                form: 2,
                flags: 0,
                body: vec![],
            },
            Stored {
                id: 4,
                form: 3,
                flags: 0,
                body: dimension,
            },
        ]
    }
    fn read(objects: &[Stored]) -> Result<FeatureOperation, String> {
        let (bytes, map) = cluster_and_map(objects);
        let map = SpaceMap::parse(&map).unwrap();
        let cluster = Cluster::parse(&bytes, &map).unwrap();
        let types = TypeTable::parse(&type_table(
            &[
                "CLSID_JMConstruction",
                "CLSID_JMPart",
                "CLSID_JMTopologyProxy",
                "CLSID_JDim",
            ],
            &[],
        ))
        .unwrap();
        read_offset(&cluster, &types, &cluster.object(1).unwrap(), 8)
            .map(|(operation, _)| operation)
    }
    #[test]
    fn offset_accepts_part_and_construction_sources() {
        for class in [0, 1] {
            let FeatureOperation::Offset(offset) = read(&objects(class)).unwrap() else {
                panic!("offset")
            };
            assert_eq!(
                offset.sets[0].distance,
                Some(Dimension::Literal(Length::new(25.0).unwrap()))
            );
            assert!(offset.sets[0].faces.native.is_some());
        }
    }
    #[test]
    fn a_construction_takes_the_bodies_whose_records_name_it() {
        let record = |body, creator, features: &[u32]| ConstructionBody {
            body,
            creator,
            features: features.iter().copied().collect(),
        };
        let records = [
            record(1, Some(20), &[20, 23]),
            record(2, None, &[21]),
            record(3, Some(22), &[20, 22]),
            record(4, None, &[21, 24]),
            record(5, Some(20), &[20]),
        ];
        let bodies = |object| result_bodies(object, &records);
        assert_eq!(bodies(20), [1, 5].into());
        assert_eq!(bodies(21), [2].into());
        assert_eq!(bodies(22), [3].into());
        assert!(bodies(23).is_empty());
        assert!(bodies(24).is_empty());
    }

    #[test]
    fn offset_rejects_wrong_classes_and_truncated_slots() {
        for (target, wrong) in [(1, 2), (2, 1), (3, 1)] {
            let mut data = objects(1);
            data[target].form = wrong;
            assert!(read(&data).is_err());
        }
        for slot in [40, 68, 124] {
            let mut data = objects(1);
            data[0].body.truncate(slot + 3);
            assert!(read(&data).is_err());
        }
        let mut data = objects(1);
        data[3].body.truncate(181);
        assert!(read(&data).is_err());
        let mut data = objects(1);
        data[3].body[174..182].copy_from_slice(&f64::NAN.to_le_bytes());
        assert!(read(&data).is_err());
    }

    #[test]
    fn offset_function_requires_count_and_unique_name() {
        let name = b"JMOffsetSurfaceAssocFunc\0";
        let mut bytes = 25_u32.to_le_bytes().to_vec();
        bytes.extend_from_slice(name);
        assert_eq!(function_end(&bytes), Some(bytes.len()));
        bytes[0] = 0;
        assert_eq!(function_end(&bytes), None);
        bytes[0] = 25;
        bytes.extend_from_within(..);
        assert_eq!(function_end(&bytes), None);
    }
}
