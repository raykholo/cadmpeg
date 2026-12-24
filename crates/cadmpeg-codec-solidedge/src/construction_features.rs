// SPDX-License-Identifier: Apache-2.0
//! Construction surface operations.

use crate::body_records::ConstructionBody;
use crate::extents::{
    double_slot, is, measure_slot, named, slot, KIND_FINITE, MM_PER_M, SIDE_AGAINST, SIDE_ALONG,
    SIDE_BOTH,
};
use crate::features::{construction_span, counted_name_end, feature_id, Kind, Listed};
use crate::layout::{
    all_faces_proxy, construction_extrude_slots, construction_intersection_slots,
    construction_offset_slots,
};
use crate::loss::SolidEdgeLossCode;
use crate::psm::{Cluster, Object, TypeTable};
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{CodecName, NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::dressup::{Offset, OffsetResult, OffsetSet};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::surface::{CurveDefinition, CurveFeature};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection, ExtrudeOrigin};
use cadmpeg_ir::design::options::{
    BodyForm, Boolean, NativeOption, SheetOutput, SolidOutput, Solidify, SymmetricMeasure,
};
use cadmpeg_ir::design::refs::EntityRef;
use cadmpeg_ir::design::selection::{
    Anchor, Members, NativeSelections, PickTarget, Picked, Picks, Selection, SetSelection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::ids::BodyId;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::topology::Unstated;
use std::collections::BTreeMap;

use crate::sketches::stated_sketch;

/// The function of an offset copy of faces.
pub(crate) const OFFSET_FUNCTION: &str = "JMOffsetSurfaceAssocFunc";
/// The function of an extruded construction surface.
pub(crate) const EXTRUDE_FUNCTION: &str = "JMExtrudedSurfaceAssocFunc";
/// The function of the curve where the faces of two features meet.
pub(crate) const INTERSECTION_FUNCTION: &str = "JMIntersectionCurveAssocFunc";
/// The class of a topology proxy.
const PROXY_CLASS: &str = "CLSID_JMTopologyProxy";
/// The counted name of a proxy that selects each face of one feature.
const ALL_FACES_NAME: &[u8] = b"JMGetAllFacesOfFeature\0";

/// The native option of an offset that states the bodies it made.
const RESULT_BODY: &str = "result_body";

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

/// The extrusion of a sketch into a sheet body of its own (§12.1).
fn read_extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    ir: &CadIr,
) -> Result<FeatureOperation, String> {
    let kind = double_slot(
        cluster,
        types,
        object,
        end,
        construction_extrude_slots::KIND,
        "extent kind",
    )?;
    if !is(kind, KIND_FINITE) {
        return Err(format!("the extent kind {kind} of a surface is not 13"));
    }
    let side = double_slot(
        cluster,
        types,
        object,
        end,
        construction_extrude_slots::SIDE,
        "side",
    )?;
    let against = is(side, SIDE_AGAINST);
    let both = is(side, SIDE_BOTH);
    if !against && !both && !is(side, SIDE_ALONG) {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let depth = measure_slot(
        cluster,
        types,
        object,
        end,
        construction_extrude_slots::DEPTH,
        "depth",
    )?;
    if depth <= 0.0 {
        return Err(format!("the depth {depth} is not positive"));
    }
    let amount =
        Dimension::Literal(Length::new(depth * MM_PER_M).ok_or("the depth is out of range")?);
    let span = if both {
        Span::Symmetric {
            amount: Some(amount),
            measure: Some(SymmetricMeasure::Total),
            limit: None,
        }
    } else {
        Span::Between {
            start: Box::new(Limit::AtOrigin),
            end: Box::new(Limit::Amount(amount)),
        }
    };
    let profile = slot(object, end, construction_extrude_slots::PROFILE)?;
    let sketch = stated_sketch(ir, &feature_id(object.id), profile, "surface")?;
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile: crate::extents::profile_selection(&sketch)?,
        loops: None,
        direction: Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(against)),
        }),
        origin: Some(ExtrudeOrigin::ProfilePlane),
        span: Some(span),
        draft: None,
        fit: None,
        outside: None,
        sheet_cut: None,
        output: SolidOutput {
            body: Some(BodyForm::Sheet),
            boolean: Some(Boolean::NewBody),
        },
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

/// The selection of the result of the feature whose faces the proxy at `after`
/// selects. The feature is listed before the construction at `position`
/// (§12.1).
fn faces_of_feature(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    position: usize,
    object: &Object<'_>,
    end: usize,
    after: usize,
) -> Result<(u32, SetSelection), String> {
    let id = slot(object, end, after)?;
    let (proxy, class) = named(cluster, types, id, "face set")?;
    if class != PROXY_CLASS {
        return Err("the face set object is not a topology proxy".into());
    }
    let name_end = counted_name_end(proxy.bytes, ALL_FACES_NAME)
        .ok_or("the proxy does not state the faces of one feature")?;
    let feature = name_end
        .checked_add(all_faces_proxy::FEATURE)
        .and_then(|at| View::u32_le_at(proxy.bytes, at))
        .ok_or("the face set proxy is truncated")?;
    if !listed
        .iter()
        .take(position)
        .any(|entry| entry.object == feature)
    {
        return Err(format!(
            "the face set names feature object {feature:#x}, which no earlier step is"
        ));
    }
    let pick = Picked {
        target: PickTarget::FeatureResult(feature_id(feature)),
        context: None,
        native: Some(NativeName {
            codec: cadmpeg_ir::codec_id!("solidedge"),
            value: NativeNameValue::Integers(vec![i64::from(id)]),
        }),
        domain: None,
        witness: None,
        resolved: None,
        resolution: None,
    };
    let selection = Selection {
        at: Anchor::Input,
        picks: Picks::Named(
            Members::new(vec![pick]).map_err(|_| "the face set selection is invalid")?,
        ),
        native: None,
    };
    Ok((feature, selection))
}

/// The curve where the faces of two earlier features meet (§12.1).
fn read_intersection(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    position: usize,
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let set = |after| faces_of_feature(cluster, types, listed, position, object, end, after);
    let (first_feature, first) = set(construction_intersection_slots::FIRST)?;
    let (second_feature, second) = set(construction_intersection_slots::SECOND)?;
    if first_feature == second_feature {
        return Err("both face sets name one feature".into());
    }
    Ok(FeatureOperation::Curve(Box::new(CurveFeature {
        definition: CurveDefinition::Intersection { first, second },
        native_options: BTreeMap::new(),
        source_settings: BTreeMap::new(),
    })))
}

/// State a read operation of the construction `object`, or why it does not
/// read.
fn state_construction(
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
    object: u32,
    read: Result<FeatureOperation, String>,
    codes: (SolidEdgeLossCode, SolidEdgeLossCode),
    assumption: &str,
) {
    let Some(feature) = ir
        .design
        .features
        .iter_mut()
        .find(|feature| feature.id == feature_id(object))
    else {
        return;
    };
    let (assumed, unread) = codes;
    match read {
        Ok(operation) => {
            feature.definition.operation = operation;
            losses.push(assumed.note(format!("feature object {object:#x}: {assumption}")));
        }
        Err(reason) => {
            feature.unstated = Some(Unstated::Members);
            losses.push(unread.note(format!("feature object {object:#x}: {reason}")));
        }
    }
}

pub(crate) fn project(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    listed: &[Listed],
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    for (position, entry) in listed.iter().enumerate() {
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
        let Some(object) = cluster.object(entry.object) else {
            continue;
        };
        let Some((_, end)) = construction_span(&object) else {
            continue;
        };
        match function.as_deref() {
            Some(EXTRUDE_FUNCTION) => {
                let read = read_extrude(cluster, types, &object, end, ir);
                state_construction(
                    ir,
                    losses,
                    entry.object,
                    read,
                    (
                        SolidEdgeLossCode::FeatureConstructionExtrudeAssumed,
                        SolidEdgeLossCode::FeatureConstructionExtrudeUnread,
                    ),
                    "the extrusion is read as a sheet in a construction body of its own",
                );
                continue;
            }
            Some(INTERSECTION_FUNCTION) => {
                let read = read_intersection(cluster, types, listed, position, &object, end);
                state_construction(
                    ir,
                    losses,
                    entry.object,
                    read,
                    (
                        SolidEdgeLossCode::FeatureConstructionIntersectionAssumed,
                        SolidEdgeLossCode::FeatureConstructionIntersectionUnread,
                    ),
                    "the curve is read as the whole intersection of the faces of the two features",
                );
                continue;
            }
            Some(OFFSET_FUNCTION) => {}
            _ => continue,
        }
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

/// The selection of the bodies that the construction `object` made: the bodies
/// whose records name it as their creator, and those whose records name their
/// creator by text and list it (§12.3). `None` where no record does, or where
/// `keys` does not hold one of those bodies.
fn result_bodies(
    object: u32,
    records: &[ConstructionBody],
    keys: &BTreeMap<u32, BodyId>,
) -> Option<SetSelection> {
    let picks = records
        .iter()
        .filter(|record| {
            record.creator.map_or_else(
                || record.features.contains(&object),
                |creator| creator == object,
            )
        })
        .map(|record| {
            Some(Picked {
                target: PickTarget::Native { within: None },
                context: None,
                native: Some(NativeName {
                    codec: cadmpeg_ir::codec_id!("solidedge"),
                    value: NativeNameValue::Integers(vec![i64::from(record.body)]),
                }),
                domain: None,
                witness: None,
                resolved: Some(vec![EntityRef::Body(keys.get(&record.body)?.clone())]),
                resolution: None,
            })
        })
        .collect::<Option<Vec<_>>>()?;
    Some(Selection {
        at: Anchor::Current,
        picks: Picks::Named(Members::new(picks).ok()?),
        native: None,
    })
}

/// State the bodies that each active offset made, from the construction body
/// records.
pub(crate) fn state_result_bodies(
    listed: &[Listed],
    records: &[ConstructionBody],
    keys: &BTreeMap<u32, BodyId>,
    ir: &mut CadIr,
) {
    for entry in active(listed).filter(|entry| entry.suppressed == Some(false)) {
        let Some(FeatureOperation::Offset(offset)) = ir
            .design
            .features
            .iter_mut()
            .find(|feature| feature.id == feature_id(entry.object))
            .map(|feature| &mut feature.definition.operation)
        else {
            continue;
        };
        if let (Some(name), Some(bodies)) = (
            CodecName::new(&cadmpeg_ir::codec_id!("solidedge"), RESULT_BODY),
            result_bodies(entry.object, records, keys),
        ) {
            offset
                .native_options
                .insert(name, NativeOption::Selection(bodies));
        }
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

    fn record(body: u32, creator: Option<u32>, listed: u32) -> ConstructionBody {
        ConstructionBody {
            body,
            creator,
            features: [listed].into(),
        }
    }

    fn body(key: u32) -> BodyId {
        BodyId::compose(
            &cadmpeg_ir::identity_namespace!("solidedge", "model", "body"),
            u64::from(key),
        )
    }

    fn result(object: u32, records: &[ConstructionBody], keys: &[u32]) -> Vec<EntityRef> {
        let keys = keys.iter().map(|&key| (key, body(key))).collect();
        let Some(SetSelection {
            picks: Picks::Named(picks),
            ..
        }) = result_bodies(object, records, &keys)
        else {
            return Vec::new();
        };
        picks
            .as_slice()
            .iter()
            .flat_map(|pick| pick.resolved.clone().unwrap_or_default())
            .collect()
    }

    #[test]
    fn a_construction_takes_the_bodies_whose_records_name_it() {
        let records = [
            record(1, Some(20), 20),
            record(2, None, 21),
            record(3, Some(22), 20),
        ];
        for (object, key) in [(20, 1), (21, 2)] {
            assert_eq!(
                result(object, &records, &[1, 2, 3]),
                [EntityRef::Body(body(key))]
            );
        }
        assert!(result(23, &records, &[1, 2, 3]).is_empty());
        assert!(result(20, &records, &[2, 3]).is_empty());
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
