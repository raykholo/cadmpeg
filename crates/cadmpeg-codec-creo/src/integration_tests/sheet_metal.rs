// SPDX-License-Identifier: Apache-2.0
//! Flat walls and flanges read from the bytes of a synthetic part.

use super::decode;
use crate::loss::CreoLossCode;
use crate::test_support::{allfeatur_row, build_prt, dim_array, test_design, DimSlot};
use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::sheet_metal::{
    Flange, FlangeHeight, FlangeWidth, HeightDatum, NormalSide, RadiusSide, SheetMetalKind,
};
use cadmpeg_ir::design::options::NativeOption;
use cadmpeg_ir::scalar::{NonNegativeLength, PositiveLength};
use cadmpeg_test_support::EditableDecodeResult;

/// The feature that owns every row of a fixture.
const FEATURE: u8 = 7;
/// The flat wall that a flange with set-backs is attached to.
const ATTACHED: u8 = 8;
/// The tail of a surface row that no body or quilt owns.
const ROW_TAIL: &[u8] = b"\xe1\xe3\x09\xe1\xf6\xf6";

fn charges(result: &EditableDecodeResult, code: CreoLossCode) -> bool {
    let kind = code.kind();
    result.report().losses.iter().any(|loss| loss.code == kind)
}

fn sheet_metal(result: &EditableDecodeResult) -> &SheetMetalKind {
    let feature = test_design::feature(result.ir(), u32::from(FEATURE));
    let FeatureOperation::SheetMetal(sheet) = &feature.definition.operation else {
        panic!("sheet metal: {:?}", feature.definition.operation);
    };
    &sheet.kind
}

/// A `dim_array` element of [`FEATURE`] without its `symbol` field.
struct Element {
    dim_type: u8,
    attribute: [u8; 2],
    value: [u8; 3],
}

/// A `BasFullData` payload with one element for each of `elements`.
fn dimensions(elements: &[Element]) -> Vec<u8> {
    let bytes = elements
        .iter()
        .enumerate()
        .map(|(index, element)| {
            if index != 0 {
                return [
                    b"\xe3\xe2\xe2\xe1\x08".as_slice(),
                    &[element.dim_type, FEATURE],
                    &element.attribute,
                    b"\x20\xe3",
                    &element.value,
                    &element.value,
                ]
                .concat();
            }
            [
                b"\xe3\xe0\x00dtl_named_item\0\xe2\xe0\x00dtl_item\0\xe2\xe0\x0aname\0\xf1\xe1\
                  \xe0\x01type\0\xf1\x08\xe0\x01dim_type\0"
                    .as_slice(),
                &[element.dim_type],
                b"\xe0\x01feat_id\0",
                &[FEATURE],
                b"\xe0\x01attr_arr\0\xf8\x02",
                &element.attribute,
                b"\x20\xe0\x00dim_dat_ptr\0\xe3\xe0\x02value\0",
                &element.value,
                b"\xe0\x02bck_value\0",
                &element.value,
            ]
            .concat()
        })
        .collect::<Vec<_>>();
    let slots = bytes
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

/// The attribute of a dimension that states the wall itself.
const WALL: [u8; 2] = [0x81, 0x21];
/// The attribute of any other dimension of the feature.
const OTHER: [u8; 2] = [0x81, 0x01];

/// A flat wall with a stored thickness of `-4` on the section plane `y = 0`,
/// whose normal is `+y`. Its caps are the planes `y = 0` and `y = cap`.
fn flat_wall(cap: [u8; 3]) -> EditableDecodeResult {
    let mut geometry = b"srf_array\0\xf8\x02\xf7\x03\xfb\xe3".to_vec();
    // u = (1, 0, 0), v = (0, 0, -1), normal = (0, 1, 0).
    let axes = b"\xe3\x0f\x18\xe6\x0f\x18\x10";
    let bounds = b"\x18\xe4\x2f\x34\x00\x2f\x24\x00";
    for (header, first, second, origin) in [
        (
            [0x0a, 0x22, FEATURE, 0xf6, 0x00, 0x0b],
            b"\x18\xe4\x48\x24\x00".to_vec(),
            b"\x2f\x34\x00\x18\xe4".to_vec(),
            b"\x18\xe6".to_vec(),
        ),
        (
            [0x0b, 0x22, FEATURE, 0x01, 0x00, 0x00],
            [b"\x18".as_slice(), &cap, b"\x48\x24\x00"].concat(),
            [b"\x2f\x34\x00".as_slice(), &cap, b"\x18"].concat(),
            [b"\x18\xe4".as_slice(), &cap, b"\x18"].concat(),
        ),
    ] {
        geometry.extend_from_slice(&header);
        geometry.extend_from_slice(bounds);
        geometry.extend(first);
        geometry.extend(second);
        geometry.extend_from_slice(axes);
        geometry.extend(origin);
        geometry.extend_from_slice(b"\xe3\x81\x05\x01");
        geometry.extend_from_slice(bounds);
        geometry.extend_from_slice(ROW_TAIL);
        if header[0] == 0x0a {
            geometry.push(0xe3);
        }
    }
    geometry.extend_from_slice(b"\xe0\x00crv_array\0\xf3\xf8\0");
    let definition = [
        b"feat_defs_942\0template\0\xe0\x01feat_id\0".as_slice(),
        &[FEATURE],
        b"\xe0\x00ref_model_info\0\
          \xe0\x00gsec3d_ptr\0plane_id\0\x09plane_flip\0\x00\xe0\x01flip\0\x01\
          \xe0\x00p_saved_result\0\xe0\x02local_sys\0\xf9\x04\x03\
          \x0f\x18\xe6\x0f\x18\x10\x18\xe6\xe0\x00rigid_data\0",
    ]
    .concat();
    decode(build_prt(
        "sheet",
        &[
            ("ND:0:VisibGeom:0", geometry),
            (
                "AllFeatur",
                allfeatur_row(FEATURE, [0xeb, 0x04], 942, &[0x84, 0x00]),
            ),
            ("FeatDefs", definition),
            (
                "BasFullData",
                dimensions(&[Element {
                    dim_type: 9,
                    attribute: OTHER,
                    value: [0x48, 0x10, 0x00],
                }]),
            ),
            ("MdlStatus", b"Wall id 7\0".to_vec()),
        ],
    ))
}

#[test]
fn a_flat_wall_reads_its_thickness_and_side_from_the_part() {
    for (cap, expected) in [
        ([0x2f, 0x10, 0x00], Some(NormalSide::Along)),
        ([0x48, 0x10, 0x00], Some(NormalSide::Against)),
        // The second cap is 3 from the section plane, not a thickness.
        ([0x2f, 0x08, 0x00], None),
    ] {
        let result = flat_wall(cap);
        let SheetMetalKind::Wall {
            thickness, side, ..
        } = sheet_metal(&result)
        else {
            panic!("flat wall");
        };
        assert_eq!(
            thickness,
            &Some(Dimension::Literal(
                PositiveLength::new(4.0).expect("thickness")
            ))
        );
        assert_eq!(side, &expected);
        assert_eq!(
            charges(&result, CreoLossCode::FeatureWallSideInferred),
            expected.is_some()
        );
        assert_eq!(
            charges(&result, CreoLossCode::FeatureWallOperandsUnresolved),
            expected.is_none()
        );
    }
}

/// The surface array of the bend cylinders of radius 5 and 2 around one axis.
/// The named prototype states the outer one. `between` holds the rows between
/// them and `after` the rows after them; `count` is the declared count.
fn bend_surfaces(count: u8, between: &[u8], after: &[u8]) -> Vec<u8> {
    // u = (1, 0, 0), v = (0, -1, 0), axis = (0, 0, -1), origin = (30, 5, 0).
    let frame = b"\x0f\x18\xe5\x10\x18\xe5\x10\x2f\x3e\x00\x2f\x14\x00\x18";
    let bounds = b"\x18\xe4\x12\x2f\x49\x00";
    let contour = [b"\x81\x05\x01".as_slice(), bounds, ROW_TAIL, b"\xe3"].concat();
    [
        b"srf_array\0\xf8".as_slice(),
        &[count],
        b"\xf7\x03\xfb\xe3",
        &[0x0a, 0x24, FEATURE, 0x01, 0x00, 0x0c],
        bounds,
        b"\x2f\x3e\x00\x18\x48\x49\x00\x2f\x41\x80\x2f\x14\x00\x18",
        b"\xe0\x00srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03",
        frame,
        b"\xe0\x02radius\0\x2f\x14\x00\xf1\xf7\x0e\xe3\xf7\x0f",
        &contour,
        between,
        &[0x0c, 0x24, FEATURE, 0xf6, 0x00, 0x00],
        bounds,
        b"\x2f\x3e\x00\x2f\x08\x00\x48\x49\x00\x2f\x40\x00\x2f\x14\x00\x18\xf7\x19\xe3",
        frame,
        b"\x2f\x00\x00\xe3\x81\x06\x01",
        bounds,
        ROW_TAIL,
        after,
        b"\xe0\x00crv_array\0\xf3\xf8\0",
    ]
    .concat()
}

/// A flange with its two bend cylinders. `slot` fills the second of the three
/// declared places of the surface array.
fn flange(height_type: u8, slot: &[u8]) -> EditableDecodeResult {
    let geometry = bend_surfaces(3, slot, b"");
    decode(build_prt(
        "sheet",
        &[
            ("ND:0:VisibGeom:0", geometry),
            (
                "AllFeatur",
                allfeatur_row(FEATURE, [0xeb, 0x04], 952, &[0x00]),
            ),
            (
                "BasFullData",
                dimensions(&[
                    Element {
                        dim_type: 3,
                        attribute: OTHER,
                        value: [0x2f, 0x00, 0x00],
                    },
                    Element {
                        dim_type: height_type,
                        attribute: WALL,
                        value: [0x2f, 0x34, 0x00],
                    },
                    Element {
                        dim_type: 10,
                        attribute: WALL,
                        value: [0x2f, 0x56, 0x80],
                    },
                ]),
            ),
            ("MdlStatus", b"Wall id 7\0".to_vec()),
        ],
    ))
}

fn read_flange(result: &EditableDecodeResult) -> &Flange {
    let SheetMetalKind::Flange(flange) = sheet_metal(result) else {
        panic!("flange");
    };
    flange
}

/// A plane of the feature that bounds no face, with its row close.
fn unoriented_plane(boundary: u8) -> Vec<u8> {
    [
        [0x0b, 0x22, FEATURE, 0x00, boundary, 0x00].as_slice(),
        b"\x18\xe6\x18\xe7\x05\xe3\x0f\x18\xe6\x0f\x18\x10\x18\xe6",
        ROW_TAIL,
        b"\xe3",
    ]
    .concat()
}

#[test]
fn a_flange_reads_its_dimensions_beside_an_unoriented_plane_slot() {
    let length = |value| Dimension::Literal(PositiveLength::new(value).expect("length"));
    for (height_type, datum) in [(1, HeightDatum::OuterSharp), (2, HeightDatum::InnerSharp)] {
        let result = flange(height_type, &unoriented_plane(0xf6));
        let flange = read_flange(&result);
        assert_eq!(flange.height, Some(FlangeHeight::Distance(length(20.0))));
        assert_eq!(flange.height_datum, Some(datum));
        let Some(Dimension::Literal(angle)) = &flange.angle else {
            panic!("bend angle");
        };
        assert!((angle.get() - std::f64::consts::FRAC_PI_2).abs() < 1.0e-12);
        assert_eq!(
            flange.bend.radius,
            Some(Dimension::Literal(
                PositiveLength::new(2.0).expect("radius").into()
            ))
        );
        assert_eq!(flange.bend.radius_side, Some(RadiusSide::Inside));
    }
}

#[test]
fn a_flange_keeps_its_radius_unread_in_an_incomplete_surface_array() {
    // The slot is absent, or its fields are not those of an unoriented plane:
    // the array does not hold its declared count, so its named prototype
    // places no cylinder.
    for slot in [Vec::new(), unoriented_plane(0x02)] {
        let result = flange(1, &slot);
        let flange = read_flange(&result);
        assert!(flange.height.is_some());
        assert_eq!(flange.bend.radius, None);
    }
}

/// The row header, the two corners of the bounds, and the station of one end
/// plane.
type EndPlane<'a> = ([u8; 6], [&'a [u8]; 2], &'a [u8]);

/// The plane rows of a flange with set-backs and of its flat wall, each row
/// after the close of the row before it.
///
/// The bend runs from `z = -50` to `z = 0`, and the planes at both stations end
/// the flange. The flat wall has the faces `y = 0` and `y = 3`, tangent to the
/// bend cylinders, and the ends `z = -60` and `z = 20`.
fn set_back_planes() -> Vec<u8> {
    let zero: &[u8] = b"\x18";
    let mut rows = Vec::new();
    // u = (1, 0, 0), v = (0, 1, 0), normal = (0, 0, 1).
    let ends: [EndPlane; 4] = [
        (
            [0x0d, 0x22, FEATURE, 0xf6, 0x00, 0x0e],
            [b"\x2f\x3e\x00\x18", b"\x2f\x41\x80\x2f\x34\x00"],
            b"\x48\x49\x00",
        ),
        (
            [0x0e, 0x22, FEATURE, 0x01, 0x00, 0x00],
            [b"\x2f\x3e\x00\x18", b"\x2f\x41\x80\x2f\x34\x00"],
            zero,
        ),
        (
            [0x0f, 0x22, ATTACHED, 0xf6, 0x00, 0x10],
            [b"\x18\xe4", b"\x2f\x3e\x00\x2f\x08\x00"],
            b"\x48\x4e\x00",
        ),
        (
            [0x10, 0x22, ATTACHED, 0x01, 0x00, 0x11],
            [b"\x18\xe4", b"\x2f\x3e\x00\x2f\x08\x00"],
            b"\x2f\x34\x00",
        ),
    ];
    for (header, [low, high], z) in ends {
        rows.extend(
            [
                b"\xe3".as_slice(),
                &header,
                low,
                high,
                low,
                z,
                high,
                z,
                b"\xe3\x0f\x18\xe5\x0f\x18\xe5\x0f\x18\xe4",
                z,
                b"\xe3\x81\x05\x01",
                low,
                high,
                ROW_TAIL,
            ]
            .concat(),
        );
    }
    // u = (1, 0, 0), v = (0, 0, -1), normal = (0, 1, 0).
    let bounds = b"\x18\x48\x34\x00\x2f\x3e\x00\x2f\x4e\x00";
    let faces: [([u8; 6], &[u8]); 2] = [
        ([0x11, 0x22, ATTACHED, 0xf6, 0x00, 0x12], zero),
        ([0x12, 0x22, ATTACHED, 0x01, 0x00, 0x00], b"\x2f\x08\x00"),
    ];
    for (header, y) in faces {
        rows.extend(
            [
                b"\xe3".as_slice(),
                &header,
                bounds,
                zero,
                y,
                b"\x48\x4e\x00\x2f\x3e\x00",
                y,
                b"\x2f\x34\x00\xe3\x0f\x18\xe6\x0f\x18\x10\x18\xe4",
                y,
                b"\x18\xe3\x81\x05\x01",
                bounds,
                ROW_TAIL,
            ]
            .concat(),
        );
    }
    rows
}

/// A flange on the edge of a flat wall, with one type-`9` dimension for each of
/// `lengths`.
fn set_back_flange(lengths: &[[u8; 3]]) -> EditableDecodeResult {
    let mut features = allfeatur_row(ATTACHED, [0xeb, 0x04], 942, &[0x84, 0x00, 0xe3]);
    features.extend(allfeatur_row(FEATURE, [0xeb, 0x04], 952, &[0x00]));
    let elements = lengths
        .iter()
        .map(|&value| Element {
            dim_type: 9,
            attribute: OTHER,
            value,
        })
        .collect::<Vec<_>>();
    decode(build_prt(
        "sheet",
        &[
            (
                "ND:0:VisibGeom:0",
                bend_surfaces(8, b"", &set_back_planes()),
            ),
            ("AllFeatur", features),
            ("BasFullData", dimensions(&elements)),
            ("MdlStatus", b"Wall id 8\0Wall id 7\0".to_vec()),
        ],
    ))
}

#[test]
fn a_flange_reads_the_set_back_at_each_end_from_the_finished_faces() {
    const TEN: [u8; 3] = [0x2f, 0x24, 0x00];
    const TWENTY: [u8; 3] = [0x2f, 0x34, 0x00];
    const FOUR: [u8; 3] = [0x2f, 0x10, 0x00];
    let direction = |result: &EditableDecodeResult| {
        let feature = test_design::feature(result.ir(), u32::from(FEATURE));
        let FeatureOperation::SheetMetal(sheet) = &feature.definition.operation else {
            panic!("sheet metal");
        };
        sheet
            .native_options
            .iter()
            .find(|(name, _)| name.as_str() == "creo:setback_direction")
            .map(|(_, option)| option.clone())
    };
    let setback = |value| {
        Some(Dimension::Literal(
            NonNegativeLength::new(value).expect("set-back"),
        ))
    };

    // The order of the elements names no end.
    for lengths in [[TEN, TWENTY, FOUR], [TWENTY, FOUR, TEN]] {
        let result = set_back_flange(&lengths);
        assert_eq!(
            read_flange(&result).width,
            Some(FlangeWidth::FromEnds {
                first: setback(10.0),
                second: setback(20.0),
            })
        );
        let Some(NativeOption::Vector(direction)) = direction(&result) else {
            panic!("set-back direction");
        };
        assert_eq!([direction.x, direction.y, direction.z], [0.0, 0.0, 1.0]);
        assert!(charges(&result, CreoLossCode::FeatureFlangeWidthInferred));
    }

    // One end is set back by a length that no element states.
    let result = set_back_flange(&[TEN, FOUR]);
    assert_eq!(read_flange(&result).width, None);
    assert_eq!(direction(&result), None);
    assert!(!charges(&result, CreoLossCode::FeatureFlangeWidthInferred));
}
