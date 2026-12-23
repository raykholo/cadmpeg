// SPDX-License-Identifier: Apache-2.0
//! Construction surface operations.

use crate::extents::{
    charge_key_point, double_slot, is, key_point_limit, measure_slot, named, profile_selection,
    slot, KIND_FINITE, KIND_KEY_POINT, MM_PER_M, SIDE_AGAINST, SIDE_ALONG, SIDE_BOTH,
};
use crate::features::{construction_function, feature_id, Kind, Listed};
use crate::layout::{
    all_faces_proxy, construction_extrude_slots, construction_intersection_slots,
    construction_offset_slots,
};
use crate::loss::SolidEdgeLossCode;
use crate::proxy::{counted_name_end, PROXY_CLASS};
use crate::psm::{Cluster, Object, TypeTable};
use crate::sketches::stated_sketch;
use cadmpeg_core::decode::View;
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NativeName, NativeNameValue};
use cadmpeg_ir::design::ops::dressup::{Offset, OffsetResult, OffsetSet};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::surface::{CurveDefinition, CurveFeature};
use cadmpeg_ir::design::ops::swept::{Extrude, ExtrudeDirection, ExtrudeOrigin};
use cadmpeg_ir::design::options::{BodyForm, Boolean, SheetOutput, SolidOutput, SymmetricMeasure};
use cadmpeg_ir::design::selection::{
    Anchor, Members, NativeSelections, PickTarget, Picked, Picks, Selection, SetSelection,
};
use cadmpeg_ir::document::CadIr;
use cadmpeg_ir::report::loss::LossNote;
use cadmpeg_ir::scalar::Length;
use cadmpeg_ir::topology::Unstated;
use std::collections::BTreeMap;

/// The function of an extruded construction surface.
pub(crate) const EXTRUDE_FUNCTION: &str = "JMExtrudedSurfaceAssocFunc";
/// The function of the curve where the faces of two features meet.
pub(crate) const INTERSECTION_FUNCTION: &str = "JMIntersectionCurveAssocFunc";
/// The counted name of a proxy that selects each face of one feature.
const ALL_FACES_NAME: &[u8] = b"JMGetAllFacesOfFeature\0";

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

/// The slots of one direction of an extruded surface.
struct DirectionSlots {
    kind: usize,
    side: usize,
    extent: usize,
}

const FIRST_DIRECTION: DirectionSlots = DirectionSlots {
    kind: construction_extrude_slots::KIND,
    side: construction_extrude_slots::SIDE,
    extent: construction_extrude_slots::DEPTH,
};

const SECOND_DIRECTION: DirectionSlots = DirectionSlots {
    kind: construction_extrude_slots::SECOND_KIND,
    side: construction_extrude_slots::SECOND_SIDE,
    extent: construction_extrude_slots::SECOND_DEPTH,
};

/// The side value and the limit that the slots of one direction state.
fn read_direction(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    slots: &DirectionSlots,
) -> Result<(f64, Limit<Length>), String> {
    let double = |after, what| double_slot(cluster, types, object, end, after, what);
    let kind = double(slots.kind, "extent kind")?;
    if !is(kind, KIND_FINITE) && !is(kind, KIND_KEY_POINT) {
        return Err(format!(
            "the extent kind {kind} of a surface is not 13 or 72"
        ));
    }
    let side = double(slots.side, "side")?;
    if !is(side, SIDE_AGAINST) && !is(side, SIDE_ALONG) && !is(side, SIDE_BOTH) {
        return Err(format!("the side value {side} is not 1, 2 or 3"));
    }
    let limit = if is(kind, KIND_KEY_POINT) {
        key_point_limit(cluster, types, object, end, slots.extent)?
    } else {
        let depth = measure_slot(cluster, types, object, end, slots.extent, "depth")?;
        if depth <= 0.0 {
            return Err(format!("the depth {depth} is not positive"));
        }
        Limit::Amount(Dimension::Literal(
            Length::new(depth * MM_PER_M).ok_or("the depth is out of range")?,
        ))
    };
    Ok((side, limit))
}

/// The extent of an extruded surface, and whether its first direction is
/// against the profile normal (§12.1).
fn read_span(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
) -> Result<(Span<Length>, bool), String> {
    let (side, limit) = read_direction(cluster, types, object, end, &FIRST_DIRECTION)?;
    // An older `Construction object` holds other words in these slots.
    let older = types.assumed_class(object.form, object.flags).is_some();
    let stored = |after| {
        slot(object, end, after).map(|id| id != 0 && (!older || cluster.object(id).is_some()))
    };
    let two = stored(SECOND_DIRECTION.kind)?
        || stored(SECOND_DIRECTION.side)?
        || stored(SECOND_DIRECTION.extent)?;
    let span = if two {
        let (other, start) = read_direction(cluster, types, object, end, &SECOND_DIRECTION)?;
        if is(side, SIDE_BOTH) || is(other, SIDE_BOTH) || is(other, side) {
            return Err(format!(
                "the side values {side} and {other} of the two directions are not opposite"
            ));
        }
        Span::Between {
            start: Box::new(start),
            end: Box::new(limit),
        }
    } else if !is(side, SIDE_BOTH) {
        Span::Between {
            start: Box::new(Limit::AtOrigin),
            end: Box::new(limit),
        }
    } else if let Limit::Amount(amount) = limit {
        // The stored depth is the total extent of both sides.
        Span::Symmetric {
            amount: Some(amount),
            measure: Some(SymmetricMeasure::Total),
            limit: None,
        }
    } else {
        Span::Symmetric {
            amount: None,
            measure: None,
            limit: Some(Box::new(limit)),
        }
    };
    Ok((span, is(side, SIDE_AGAINST)))
}

/// The extrusion of a sketch into a sheet body of its own (§12.1).
fn read_extrude(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    object: &Object<'_>,
    end: usize,
    ir: &CadIr,
) -> Result<FeatureOperation, String> {
    let (span, against) = read_span(cluster, types, object, end)?;
    let profile = slot(object, end, construction_extrude_slots::PROFILE)?;
    let sketch = stated_sketch(ir, &feature_id(object.id), profile, "surface")?;
    Ok(FeatureOperation::Extrude(Box::new(Extrude {
        profile: profile_selection(&sketch)?,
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

/// The selection of the result of the feature whose faces the proxy named at
/// `after` selects, and that feature's object. The feature is one of `earlier`
/// (§12.1).
fn faces_of_feature(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    earlier: &[Listed],
    object: &Object<'_>,
    end: usize,
    after: usize,
) -> Result<(u32, SetSelection), String> {
    let id = slot(object, end, after)?;
    let (proxy, class) = named(cluster, types, id, "face set")?;
    if class != PROXY_CLASS {
        return Err("the face set object is not a topology proxy".into());
    }
    let feature = counted_name_end(proxy.bytes, ALL_FACES_NAME)
        .and_then(|name_end| name_end.checked_add(all_faces_proxy::FEATURE))
        .and_then(|at| View::u32_le_at(proxy.bytes, at))
        .ok_or("the face set proxy does not name the faces of one feature")?;
    if !earlier.iter().any(|entry| {
        entry.object == feature && !matches!(entry.kind, Kind::Folder(_) | Kind::Unreadable)
    }) {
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

/// The curve where the faces of two of the `earlier` features meet (§12.1).
fn read_intersection(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    earlier: &[Listed],
    object: &Object<'_>,
    end: usize,
) -> Result<FeatureOperation, String> {
    let set = |after| faces_of_feature(cluster, types, earlier, object, end, after);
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

/// State the extruded surface or the intersection curve of the construction
/// `entry`, which follows the `earlier` features.
fn project_construction(
    cluster: &Cluster<'_>,
    types: &TypeTable,
    earlier: &[Listed],
    entry: &Listed,
    ir: &mut CadIr,
    losses: &mut Vec<LossNote>,
) {
    let Kind::Construction(Some(function)) = &entry.kind else {
        return;
    };
    let Some(object) = cluster.object(entry.object) else {
        return;
    };
    let Some((_, end)) = construction_function(object.bytes) else {
        return;
    };
    let (read, assumed, unread, assumption) = match function.as_str() {
        EXTRUDE_FUNCTION => (
            read_extrude(cluster, types, &object, end, ir),
            SolidEdgeLossCode::FeatureConstructionExtrudeAssumed,
            SolidEdgeLossCode::FeatureConstructionExtrudeUnread,
            "the extruded surface is read with no draft and with open ends",
        ),
        INTERSECTION_FUNCTION => (
            read_intersection(cluster, types, earlier, &object, end),
            SolidEdgeLossCode::FeatureConstructionIntersectionAssumed,
            SolidEdgeLossCode::FeatureConstructionIntersectionUnread,
            "the curve is read as the whole intersection of the faces of the two features",
        ),
        _ => return,
    };
    let Some(feature) = ir
        .design
        .features
        .iter_mut()
        .find(|feature| feature.id == feature_id(entry.object))
    else {
        return;
    };
    match read {
        Ok(operation) => {
            charge_key_point(&operation, entry.object, losses);
            feature.definition.operation = operation;
            losses.push(assumed.note(format!("feature object {:#x}: {assumption}", entry.object)));
        }
        Err(reason) => {
            feature.unstated = Some(Unstated::Members);
            losses.push(unread.note(format!("feature object {:#x}: {reason}", entry.object)));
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
        if !matches!(entry.kind, Kind::Construction(_)) {
            continue;
        }
        let earlier = listed.get(..position).unwrap_or_default();
        project_construction(cluster, types, earlier, entry, ir, losses);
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

    /// A finite surface of side `side`, declared as `class`, whose first depth
    /// slot names `depth_id`; object 4 is a dimension that stores `depth`.
    fn surface(class: u16, side: f64, depth: f64, depth_id: u32, second: u32) -> Vec<Stored> {
        let mut body = vec![0; 412];
        for (at, id) in [(100, 2), (128, 3), (156, depth_id)] {
            body[at..at + 4].copy_from_slice(&id.to_le_bytes());
        }
        for at in [352, 380, 408] {
            body[at..at + 4].copy_from_slice(&second.to_le_bytes());
        }
        let mut dimension = vec![0; 182];
        dimension[116..120].copy_from_slice(&1_u32.to_le_bytes());
        dimension[120..124].copy_from_slice(&1_u32.to_le_bytes());
        dimension[170..174].copy_from_slice(&1_u32.to_le_bytes());
        dimension[174..182].copy_from_slice(&depth.to_le_bytes());
        [
            (class, body),
            (2, 13.0_f64.to_le_bytes().to_vec()),
            (2, side.to_le_bytes().to_vec()),
            (3, dimension),
        ]
        .into_iter()
        .zip(1..)
        .map(|((form, body), id)| Stored {
            id,
            form,
            flags: 0,
            body,
        })
        .collect()
    }

    fn span(objects: &[Stored]) -> Result<(Span<Length>, bool), String> {
        let (bytes, map) = cluster_and_map(objects);
        let map = SpaceMap::parse(&map).unwrap();
        let cluster = Cluster::parse(&bytes, &map).unwrap();
        let types = TypeTable::parse(&type_table(
            &[
                "CLSID_JMConstruction",
                "Construction object",
                "Double Value Object",
                "JDim Object",
            ],
            &[],
        ))
        .unwrap();
        read_span(&cluster, &types, &cluster.object(1).unwrap(), 8)
    }

    fn amount(metres: f64) -> Limit<Length> {
        Limit::Amount(Dimension::Literal(Length::new(metres * 1000.0).unwrap()))
    }

    #[test]
    fn older_surface_reads_one_direction_with_a_legacy_depth() {
        // 0x4000_0000 names no object of the cluster.
        for second in [0, 0x4000_0000] {
            let (span, against) = span(&surface(1, 1.0, 0.025, 4, second)).unwrap();
            assert!(against);
            assert_eq!(
                span,
                Span::Between {
                    start: Box::new(Limit::AtOrigin),
                    end: Box::new(amount(0.025)),
                }
            );
        }
    }

    #[test]
    fn surface_second_slots_stay_unread_unless_older_and_dangling() {
        // The current declaration has two directions in these slots.
        assert!(span(&surface(0, 1.0, 0.025, 4, 0x4000_0000)).is_err());
        // An object in them is a second direction in either declaration.
        assert!(span(&surface(1, 1.0, 0.025, 4, 3)).is_err());
    }

    #[test]
    fn surface_depth_must_be_a_present_positive_dimension() {
        assert!(span(&surface(1, 2.0, -0.025, 4, 0)).is_err());
        assert!(span(&surface(1, 2.0, 0.025, 9, 0)).is_err());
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
