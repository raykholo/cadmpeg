// SPDX-License-Identifier: Apache-2.0
//! An extrude, a chamfer, and a shell from their section bytes to the stated
//! design steps.

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::names::{NameKind, NativeNameValue, TopoName};
use cadmpeg_ir::design::ops::dressup::{ChamferSize, ShellFeature};
use cadmpeg_ir::design::ops::shared::{Limit, Span};
use cadmpeg_ir::design::ops::swept::ExtrudeDirection;
use cadmpeg_ir::design::options::{Thickness, WallSide};
use cadmpeg_ir::design::selection::{PickTarget, Picks};
use cadmpeg_test_support::EditableDecodeResult;

use super::{assert_valid, decode};
use crate::loss::CreoLossCode;
use crate::test_support::test_design as design;
use crate::test_support::{allfeatur_row, build_prt, dim_array, push_generated_plane_row, DimSlot};

const EXTRUDE: u8 = 4;
const CHAMFER: u8 = 9;
const SHELL: u8 = 17;

const START_CAP: u8 = 11;
const SIDE: u8 = 12;
const END_CAP: u8 = 13;
const CHAMFER_FACE: u8 = 14;
const CYLINDER: u8 = 15;

const MILLIMETER: u8 = 0x33;
const INCH: u8 = 0x36;

/// The dimension scalar 2.0.
const TWO: &[u8] = b"\x2f\x00\x00";
/// The dimension scalar 3.0.
const THREE: &[u8] = b"\x2f\x08\x00";

const TOLERANCE: f64 = 1.0e-9;

/// Where the shell stores the faces it removes.
enum Removed<'a> {
    /// The `geoms_affected` array.
    Roster(&'a [u8]),
    /// One related-form class-214 entry for each face.
    References(&'a [u8]),
}

impl Removed<'_> {
    fn ids(&self) -> &[u8] {
        match self {
            Self::Roster(ids) | Self::References(ids) => ids,
        }
    }
}

/// Extrude 4 from z = 0 to z = 4, and shell 17 with walls of 2 units.
struct Part<'a> {
    removed: Removed<'a>,
    unit: u8,
    wall: &'a [u8],
    /// The shell offsets its faces away from the material.
    outside: bool,
    /// The extrude also makes a cylinder, which the shell offsets.
    cylinder: bool,
    /// Chamfer 9 comes between the extrude and the shell.
    chamfer: bool,
}

impl<'a> Part<'a> {
    fn new(removed: Removed<'a>) -> Self {
        Self {
            removed,
            unit: MILLIMETER,
            wall: TWO,
            outside: false,
            cylinder: false,
            chamfer: false,
        }
    }

    fn decode(&self) -> EditableDecodeResult {
        let result = decode(self.bytes());
        assert_valid(&result);
        result
    }

    fn bytes(&self) -> Vec<u8> {
        let (side, inner_side, inner_cap) = if self.outside {
            (2.0, 4.0, -2.0)
        } else {
            (4.0, 2.0, 2.0)
        };
        let mut surfaces = vec![
            z_plane(EXTRUDE, START_CAP, true, 0.0),
            x_plane(EXTRUDE, SIDE, false, side),
            z_plane(EXTRUDE, END_CAP, false, 4.0),
        ];
        let mut extruded = vec![START_CAP, SIDE, END_CAP];
        let mut offsets = vec![
            (START_CAP, 21, z_plane(SHELL, 21, false, inner_cap)),
            (SIDE, 22, x_plane(SHELL, 22, true, inner_side)),
        ];
        if self.cylinder {
            surfaces.push(cylinder(EXTRUDE, CYLINDER, false));
            extruded.push(CYLINDER);
            offsets.push((CYLINDER, 25, cylinder(SHELL, 25, true)));
        }
        let mut rows = allfeatur_row(
            EXTRUDE,
            [0xeb, 0x04],
            917,
            &entity_table(29, &results(&extruded)),
        );
        let mut status = b"\xe3Extrude id 4\0".to_vec();
        let mut dimensions: Vec<(&[u8], u8, &[u8])> = Vec::new();
        if self.chamfer {
            surfaces.push(y_plane(CHAMFER, CHAMFER_FACE, false, 2.0));
            offsets.push((CHAMFER_FACE, 23, y_plane(SHELL, 23, true, 0.0)));
            rows.extend(allfeatur_row(
                CHAMFER,
                [0x90, 0x01],
                914,
                &entity_table(29, &results(&[CHAMFER_FACE])),
            ));
            // The audit trail creates feature 9 as a shell (928), then as a
            // chamfer (914).
            status.extend_from_slice(
                b"\xe3Shell id 9\0\xe3Chamfer id 9\0\
                \xe3\x94\xb8\xe2\x03\x83\xa0\x09\xf6\
                \xe3\x94\xb8\xe2\x03\x83\x92\x09\xf6",
            );
            dimensions.push((&[9], CHAMFER, THREE));
        }
        status.extend_from_slice(b"\xe3Shell id 17\0");
        dimensions.push((&[0x80, 0xd1], SHELL, self.wall));

        // A removed face has no offset.
        offsets.retain(|(source, _, _)| !self.removed.ids().contains(source));
        let mut entries = offsets
            .iter()
            .map(|(source, output, _)| (*output, 210, *source))
            .collect::<Vec<_>>();
        surfaces.extend(offsets.into_iter().map(|(_, _, row)| row));
        if let Removed::References(ids) = self.removed {
            entries.extend((31..).zip(ids).map(|(entity, id)| (entity, 214, *id)));
        }
        let mut shell = entity_table(80, &entries);
        if let Removed::Roster(ids) = self.removed {
            shell.extend_from_slice(b"\xe0\x01geoms_affected\0\xf8");
            shell.push(count(ids));
            shell.extend_from_slice(ids);
        }
        rows.extend(allfeatur_row(SHELL, [0x90, 0x01], 928, &shell));

        let mut visible = b"srf_array\0\xf8".to_vec();
        visible.push(count(&surfaces));
        visible.extend(surfaces.concat());
        visible.extend_from_slice(b"crv_array\0\xf3\xf8\0_principal_sys_units_id\0");
        visible.push(self.unit);

        // The sketch plane is the start cap, and the side is its reference.
        let section = b"feat_defs_917\0\xe0\x01feat_id\0\x04\xe0\x00gsec2d_ptr\0\
            \xe0\x00gsec3d_ptr\0\xe0\x01plane_id\0\x0b\
            \xe0\x00ref_planes\0\xf8\x01\xf7\x05\xe0\x01plane_id\0\x0c\
            \xe0\x00p_saved_result\0"
            .to_vec();
        build_prt(
            "integration",
            &[
                ("VisibGeom", visible),
                ("FeatDefs", section),
                ("AllFeatur", rows),
                ("MdlStatus", status),
                ("BasFullData", stored_dimensions(&dimensions)),
            ],
        )
    }
}

fn count<T>(items: &[T]) -> u8 {
    u8::try_from(items.len()).expect("fixture count")
}

fn plane(feature: u8, id: u8, reversed: bool, axes: [[f64; 3]; 2], origin: [f64; 3]) -> Vec<u8> {
    let mut row = Vec::new();
    push_generated_plane_row(&mut row, id, reversed, axes[0], axes[1], origin);
    row[2] = feature;
    row
}

fn x_plane(feature: u8, id: u8, reversed: bool, x: f64) -> Vec<u8> {
    let axes = [[0.0, 1.0, 0.0], [0.0, 0.0, 1.0]];
    plane(feature, id, reversed, axes, [x, 0.0, 0.0])
}

fn y_plane(feature: u8, id: u8, reversed: bool, y: f64) -> Vec<u8> {
    let axes = [[0.0, 0.0, 1.0], [1.0, 0.0, 0.0]];
    plane(feature, id, reversed, axes, [0.0, y, 0.0])
}

fn z_plane(feature: u8, id: u8, reversed: bool, z: f64) -> Vec<u8> {
    let axes = [[1.0, 0.0, 0.0], [0.0, 1.0, 0.0]];
    plane(feature, id, reversed, axes, [0.0, 0.0, z])
}

fn cylinder(feature: u8, id: u8, reversed: bool) -> Vec<u8> {
    let sense = if reversed { 0xf6 } else { 0x01 };
    vec![id, 0x24, feature, sense, 0, 0, 0xe3]
}

/// Class-200 entries for the surfaces a feature makes.
fn results(ids: &[u8]) -> Vec<(u8, u8, u8)> {
    (5..)
        .zip(ids)
        .map(|(order, id)| (*id, 200, order))
        .collect()
}

/// A generated-entity table of `(entity, class, related)` entries.
fn entity_table(table_class: u8, entries: &[(u8, u8, u8)]) -> Vec<u8> {
    let mut table = vec![0xf8, count(entries), 0xf7, table_class, 0xfb, 0xe3];
    for (entity, class, related) in entries {
        table.extend_from_slice(&[*entity, 0x80, *class, *related, 0, 0xe3]);
    }
    table
}

/// A `dim_array` of `(dimension type, feature, value)` elements.
fn stored_dimensions(dimensions: &[(&[u8], u8, &[u8])]) -> Vec<u8> {
    let elements = dimensions
        .iter()
        .enumerate()
        .map(|(index, &(dimension_type, feature, value))| {
            let feature = [feature];
            let fields: [&[u8]; 6] = if index == 0 {
                [
                    b"\xe3\xe0\x01type\0\x08\xe0\x01dim_type\0",
                    dimension_type,
                    b"\xe0\x01feat_id\0",
                    &feature,
                    b"\xe0\x01attr_arr\0\xf8\x01\x02\xe0\x00dim_dat_ptr\0\xe3\xe0\x02value\0",
                    value,
                ]
            } else {
                [
                    b"\xe3\x08",
                    dimension_type,
                    &feature,
                    b"\x02\xe3",
                    value,
                    value,
                ]
            };
            fields.concat()
        })
        .collect::<Vec<_>>();
    let slots = elements
        .iter()
        .enumerate()
        .map(|(index, element)| {
            if index == 0 {
                DimSlot::Prototype(element)
            } else {
                DimSlot::Later(element)
            }
        })
        .collect::<Vec<_>>();
    dim_array(b"", &slots).0
}

fn shell(result: &EditableDecodeResult) -> &ShellFeature {
    match &design::feature(result.ir(), u32::from(SHELL))
        .definition
        .operation
    {
        FeatureOperation::Shell(shell) => shell,
        operation => panic!("a shell: {operation:#?}"),
    }
}

/// The wall thickness in millimeters and its side.
fn wall(result: &EditableDecodeResult) -> (f64, Option<WallSide>) {
    let Some(Thickness::OneSide {
        value: Some(Dimension::Literal(value)),
        side,
    }) = &shell(result).thickness
    else {
        panic!("a wall on one side: {:#?}", shell(result).thickness);
    };
    (value.get(), side.clone())
}

fn assert_wall(result: &EditableDecodeResult, thickness: f64, side: Option<&WallSide>) {
    let (stated, stated_side) = wall(result);
    assert!((stated - thickness).abs() <= TOLERANCE, "{stated}");
    assert_eq!(stated_side.as_ref(), side);
    assert_eq!(
        charged(result, CreoLossCode::FeatureShellDirectionInferred),
        side.is_some()
    );
}

/// The producing feature and the surface of each removed face, or `None`
/// where the selection is unread.
fn removed(result: &EditableDecodeResult) -> Option<Vec<(String, i64)>> {
    let picks = match &shell(result).removed.picks {
        Picks::Unread => return None,
        Picks::Named(picks) => picks,
        picks @ Picks::Rule { .. } => panic!("named faces: {picks:#?}"),
    };
    Some(
        picks
            .as_slice()
            .iter()
            .map(|pick| {
                let PickTarget::Entity(TopoName::Generated {
                    kind: NameKind::Face,
                    feature,
                    ..
                }) = &pick.target
                else {
                    panic!("a generated face: {:#?}", pick.target);
                };
                let Some(NativeNameValue::Integers(ids)) =
                    pick.native.as_ref().map(|name| &name.value)
                else {
                    panic!("a surface identifier: {:#?}", pick.native);
                };
                let [id] = ids.as_slice() else {
                    panic!("one surface identifier: {ids:?}");
                };
                (feature.as_str().to_owned(), *id)
            })
            .collect(),
    )
}

fn face(feature: u8, surface: u8) -> (String, i64) {
    (format!("creo:model:feature#{feature}"), i64::from(surface))
}

fn charged(result: &EditableDecodeResult, code: CreoLossCode) -> bool {
    result
        .report()
        .losses
        .iter()
        .any(|loss| loss.code == code.kind())
}

fn assert_extrude(result: &EditableDecodeResult, length: f64) {
    let extrude = design::extrude(design::feature(result.ir(), u32::from(EXTRUDE)));
    let Picks::Named(picks) = &extrude.profile.picks else {
        panic!("a sketch profile: {:#?}", extrude.profile.picks);
    };
    let [pick] = picks.as_slice() else {
        panic!("one sketch: {picks:#?}");
    };
    assert!(matches!(
        &pick.target,
        PickTarget::Sketch(sketch) if sketch.as_str() == "creo:model:sketch#917"
    ));
    assert!(matches!(
        extrude.direction,
        Some(ExtrudeDirection::ProfileNormal {
            reversed: Some(Dimension::Literal(false)),
        })
    ));
    let Some(Span::Between { start, end }) = &extrude.span else {
        panic!("a blind extrude: {:#?}", extrude.span);
    };
    assert_eq!(**start, Limit::AtOrigin);
    let Limit::Amount(Dimension::Literal(end)) = &**end else {
        panic!("a stated length: {end:#?}");
    };
    assert!((end.get() - length).abs() <= TOLERANCE);
}

#[test]
fn an_extrude_and_a_shell_with_a_face_roster_are_stated_complete() {
    let result = Part::new(Removed::Roster(&[END_CAP])).decode();
    assert_extrude(&result, 4.0);
    assert_wall(&result, 2.0, Some(&WallSide::Inside));
    assert_eq!(removed(&result), Some(vec![face(EXTRUDE, END_CAP)]));
    assert!(!charged(
        &result,
        CreoLossCode::FeatureShellDefinitionIncomplete
    ));
    assert!(!charged(
        &result,
        CreoLossCode::FeatureShellRemovedFaceAssumed
    ));
}

#[test]
fn a_shell_without_a_roster_removes_the_one_face_its_table_references() {
    let result = Part::new(Removed::References(&[END_CAP])).decode();
    assert_wall(&result, 2.0, Some(&WallSide::Inside));
    assert_eq!(removed(&result), Some(vec![face(EXTRUDE, END_CAP)]));
    assert!(!charged(
        &result,
        CreoLossCode::FeatureShellDefinitionIncomplete
    ));
    assert!(charged(
        &result,
        CreoLossCode::FeatureShellRemovedFaceAssumed
    ));
}

#[test]
fn a_roster_states_every_removed_face() {
    let result = Part::new(Removed::Roster(&[SIDE, END_CAP])).decode();
    assert_wall(&result, 2.0, Some(&WallSide::Inside));
    assert_eq!(
        removed(&result),
        Some(vec![face(EXTRUDE, SIDE), face(EXTRUDE, END_CAP)])
    );
    assert!(!charged(
        &result,
        CreoLossCode::FeatureShellRemovedFaceAssumed
    ));
}

#[test]
fn two_referenced_faces_without_a_roster_leave_the_removed_faces_unread() {
    let result = Part::new(Removed::References(&[SIDE, END_CAP])).decode();
    assert_wall(&result, 2.0, Some(&WallSide::Inside));
    assert_eq!(removed(&result), None);
    assert!(charged(
        &result,
        CreoLossCode::FeatureShellDefinitionIncomplete
    ));
    assert!(!charged(
        &result,
        CreoLossCode::FeatureShellRemovedFaceAssumed
    ));
}

#[test]
fn a_shell_that_offsets_away_from_the_material_is_outside() {
    let result = Part {
        outside: true,
        ..Part::new(Removed::Roster(&[END_CAP]))
    }
    .decode();
    assert_wall(&result, 2.0, Some(&WallSide::Outside));
}

#[test]
fn an_inch_part_states_its_lengths_in_millimeters() {
    let result = Part {
        unit: INCH,
        ..Part::new(Removed::References(&[END_CAP]))
    }
    .decode();
    assert_extrude(&result, 101.6);
    assert_wall(&result, 50.8, Some(&WallSide::Inside));
    assert_eq!(removed(&result), Some(vec![face(EXTRUDE, END_CAP)]));
    assert!(charged(
        &result,
        CreoLossCode::FeatureShellRemovedFaceAssumed
    ));
}

#[test]
fn a_wall_dimension_that_the_offsets_contradict_leaves_the_side_unread() {
    let result = Part {
        wall: THREE,
        ..Part::new(Removed::Roster(&[END_CAP]))
    }
    .decode();
    assert_wall(&result, 3.0, None);
    assert!(charged(
        &result,
        CreoLossCode::FeatureShellDefinitionIncomplete
    ));
}

#[test]
fn a_shell_that_offsets_a_cylinder_leaves_the_side_unread() {
    let result = Part {
        cylinder: true,
        ..Part::new(Removed::Roster(&[END_CAP]))
    }
    .decode();
    assert_wall(&result, 2.0, None);
    assert_eq!(removed(&result), Some(vec![face(EXTRUDE, END_CAP)]));
    assert!(charged(
        &result,
        CreoLossCode::FeatureShellDefinitionIncomplete
    ));
}

#[test]
fn a_chamfer_first_created_as_a_shell_is_stated_between_the_extrude_and_the_shell() {
    let result = Part {
        chamfer: true,
        ..Part::new(Removed::References(&[END_CAP]))
    }
    .decode();
    let operation = &design::feature(result.ir(), u32::from(CHAMFER))
        .definition
        .operation;
    let FeatureOperation::Chamfer(chamfer) = operation else {
        panic!("a chamfer: {operation:#?}");
    };
    let [set] = chamfer.sets.as_slice() else {
        panic!("one chamfer set: {:#?}", chamfer.sets);
    };
    let Some(ChamferSize::Distance(Dimension::Literal(distance))) = &set.size else {
        panic!("one distance: {:#?}", set.size);
    };
    assert!((distance.get() - 3.0).abs() <= TOLERANCE);
    assert!(charged(
        &result,
        CreoLossCode::FeatureChamferDistanceAssumed
    ));
    // No body states which faces lie beside the chamfer.
    assert!(matches!(set.edges.picks, Picks::Unread));

    assert_wall(&result, 2.0, Some(&WallSide::Inside));
    assert_eq!(removed(&result), Some(vec![face(EXTRUDE, END_CAP)]));
}

#[test]
fn a_shell_names_a_removed_face_that_the_chamfer_before_it_made() {
    let result = Part {
        chamfer: true,
        ..Part::new(Removed::Roster(&[CHAMFER_FACE]))
    }
    .decode();
    assert_eq!(removed(&result), Some(vec![face(CHAMFER, CHAMFER_FACE)]));
}
