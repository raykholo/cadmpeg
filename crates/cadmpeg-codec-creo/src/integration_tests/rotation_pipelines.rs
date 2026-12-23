// SPDX-License-Identifier: Apache-2.0
//! Decode contracts of rotation-surface carriers and angular charts.

use crate::test_support::build_prt;
use crate::test_support::push_generated_topology_row;
use cadmpeg_ir::geometry::{SolvedSurfaceGeometry, SurfaceGeometry};

use super::{assert_valid, decode};

#[test]
fn rotation_cylinder_pipeline_requires_the_stored_envelope_and_radius() {
    fn payload(radius: f64) -> Vec<u8> {
        fn scalar(bytes: &mut Vec<u8>, value: f64) {
            let raw = value.to_be_bytes();
            assert_eq!(raw[0], 0x40);
            bytes.push(0x2d);
            bytes.extend_from_slice(&raw[1..]);
        }
        let mut bytes = b"srf_array\0\xf8\x02".to_vec();
        bytes.extend_from_slice(&[7, 0x24, 4, 1, 0, 0, 0x18, 0xe4, 0x12]);
        for value in [4.0, 4.0, 6.0, 8.0, 6.0, 8.0, 12.0] {
            scalar(&mut bytes, value);
        }
        bytes.extend_from_slice(&[0xf7, 0x25, 0xe3]);
        bytes.extend_from_slice(&[0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x0f]);
        for value in [4.0, 6.0, 8.0] {
            scalar(&mut bytes, value);
        }
        bytes.extend_from_slice(if radius == 2.0 {
            &[0x2f, 0x00, 0x00]
        } else {
            &[0x2f, 0x08, 0x00]
        });
        bytes.push(0xe3);
        bytes.extend_from_slice(&[8, 0x22, 4, 1, 0, 0]);
        bytes.extend_from_slice(&[0x18; 10]);
        bytes.extend_from_slice(&[
            0xe3, 0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0xe1, 0xf7, 0x25, 0xe3,
        ]);
        bytes.extend_from_slice(b"crv_array\0\xf3\xf8\0");
        bytes
    }
    for radius in [2.0, 3.0] {
        let result = decode(build_prt(
            "integration",
            &[("ND:0:VisibGeom:0", payload(radius))],
        ));
        let cylinders = result
            .ir()
            .geometry
            .surfaces
            .iter()
            .filter_map(|surface| match &surface.geometry {
                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) => {
                    Some(cylinder)
                }
                _ => None,
            })
            .collect::<Vec<_>>();
        assert!(result.ir().geometry.surfaces.iter().any(|surface| {
            surface.id.as_str() == "creo:visibgeom:surface#8"
                && matches!(&surface.geometry, SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane))
                    if plane.origin().get() == cadmpeg_ir::math::Point3::new(0.0, 0.0, 0.0))
        }));
        if radius == 2.0 {
            assert_eq!(cylinders.len(), 1);
            assert_eq!(cylinders[0].radius().get(), 2.0);
            assert_eq!(cylinders[0].origin().get(), [4.0, 6.0, 8.0].into());
            assert_eq!(
                *cylinders[0].frame().axis().as_raw(),
                [0.0, 0.0, 1.0].into()
            );
            assert_eq!(
                *cylinders[0].frame().reference().as_raw(),
                [1.0, 0.0, 0.0].into()
            );
        } else {
            assert!(cylinders.is_empty());
            assert!(result.report().losses.iter().any(|loss| {
                loss.code == crate::loss::CreoLossCode::CylinderRotationEnvelopeUnresolved.kind()
            }));
        }
        assert_valid(&result);
    }
}

#[test]
fn compact_rotation_cylinder_decode_and_validation_share_admission() {
    let body = [
        0x11, 0x18, 0x13, 0x2f, 0x10, 0, 0x2f, 0, 0, 0x18, 0x48, 0x10, 0, 0x2f, 0x18, 0, 0x2f,
        0x10, 0, 0x18, 0xe3, 0x0f, 0x18, 0xe6, 0x10, 0x18, 0x0f, 0x18, 0x2f, 0x10, 0, 0xe4, 0x48,
        0, 0, 0x2f, 0, 0, 0xe3,
    ];
    for section in ["ActDatums", "VisibGeom"] {
        for agrees in [true, false] {
            let mut body = body;
            if !agrees {
                body[10] = 0x2f;
            }
            let mut payload = b"srf_array\0\xf8\x02".to_vec();
            payload.extend_from_slice(&[9, 0x24, 4, 0xf6, 0, 11]);
            payload.extend_from_slice(&body[..20]);
            payload.extend_from_slice(
                b"\xe0\x00srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03",
            );
            payload.extend_from_slice(&body[21..35]);
            payload.extend_from_slice(b"\xe0\x02radius\0");
            payload.extend_from_slice(&body[35..38]);
            payload.extend_from_slice(b"\xf1\xf7\x0e\xe3");
            payload.extend_from_slice(&[11, 0x24, 4, 0xf6, 0, 0]);
            payload.extend_from_slice(&body);
            let section_name = format!("ND:0:{section}:0");
            let mut curves = b"crv_array\0\xf3\xf8\x02".to_vec();
            curves.extend_from_slice(
                b"crv_id\0\x15 type\0\x08 feat_id\0\x04 crv_pnt_dir\0\xf8\x02\x01\xf6",
            );
            curves.extend_from_slice(b"crv_hdr_geom_ptr[0]\0\x09 crv_hdr_geom_ptr[1]\0\x0b next_crv_hdr_ptr[0]\0\x16 next_crv_hdr_ptr[1]\0\x16 topol_ref_data\0\xe3");
            push_generated_topology_row(&mut curves, 22, [9, 11], [21, 21]);
            let result = decode(build_prt(
                "c",
                &[
                    (section_name.as_str(), payload),
                    ("ND:0:VisibGeom:1", curves),
                ],
            ));
            let namespace = if section == "ActDatums" {
                "actdatums"
            } else {
                "visibgeom"
            };
            assert_valid(&result);
            let native = result
                .ir()
                .native
                .namespace_any("creo")
                .expect("retained native topology");
            let promoted = native
                .arenas()
                .get("curve_topology_rows")
                .into_iter()
                .flatten()
                .any(|row| {
                    row.fields().is_ok_and(|fields| {
                        fields.get("curve_id") == Some(&cadmpeg_core::json!(21))
                    })
                });
            assert_eq!(promoted, agrees || section == "VisibGeom");
            if agrees {
                for id in [9, 11] {
                    let cylinder = result
                        .ir()
                        .geometry
                        .surfaces
                        .iter()
                        .find_map(|surface| {
                            if surface.id.as_str() != format!("creo:{namespace}:surface#{id}") {
                                return None;
                            }
                            match &surface.geometry {
                                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(
                                    cylinder,
                                )) => Some(cylinder),
                                _ => None,
                            }
                        })
                        .expect("admitted named or positional cylinder");
                    assert_eq!(cylinder.origin().get(), [4.0, 4.0, -2.0].into());
                    assert_eq!(*cylinder.frame().axis().as_raw(), [0.0, -1.0, 0.0].into());
                }
            } else {
                assert!(result.report().losses.iter().any(|loss| {
                    loss.code == crate::loss::CreoLossCode::CylinderRotationFrameUnresolved.kind()
                }));
                for id in [9, 11] {
                    assert!(!result.ir().geometry.surfaces.iter().any(|surface| {
                        surface.id.as_str() == format!("creo:{namespace}:surface#{id}")
                            && matches!(
                                surface.geometry,
                                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(_))
                            )
                    }));
                }
            }
        }
    }
    let mut payload = b"srf_array\0\xf8\x01".to_vec();
    payload.extend_from_slice(&[9, 0x24, 4, 0x01, 0, 0]);
    payload.extend_from_slice(&[
        0x11, 0x18, 0x13, 0x2f, 0x10, 0, 0x48, 0, 0, 0x18, 0x19, 0, 0, 0, 0, 0, 0, 0, 0x2f, 0, 0,
        0x2f, 0x10, 0, 0x2f, 0, 0,
    ]);
    payload.extend_from_slice(b"\xe0\x00srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03\x0f\x18\xe6\x0f\x18\x10\x18\xe6\xe0\x02radius\0\x2f\x00\x00\xf1\xf7\x0e");
    let result = decode(build_prt("c", &[("ND:0:VisibGeom:0", payload)]));
    assert_valid(&result);
    let cylinder = result
        .ir()
        .geometry
        .surfaces
        .iter()
        .find_map(|surface| {
            if surface.id.as_str() == "creo:visibgeom:surface#9" {
                if let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) =
                    &surface.geometry
                {
                    return Some(cylinder);
                }
            }
            None
        })
        .expect("named first-instance cylinder");
    assert_eq!(cylinder.origin().get(), [0.0, 0.0, 0.0].into());
}
#[test]
fn floating_sample_fields_decode_and_validate_with_exact_bounds() {
    use std::collections::BTreeSet;
    let mut body = vec![0x11, 0x1d, 0x92, 0xab, 0xcd, 0xef, 0x12, 0x34, 0x15, 0x1e];
    body.extend_from_slice(&[0x15, 0x26, 0x37, 0x48, 0x59, 0x6a, 0x7b]);
    body.extend_from_slice(&[0x13, 0x18, 0x11, 0x18, 0x11, 0x18, 0x13, 0x18]);
    let make_payload = |body: &[u8], count: u8| {
        let mut payload = b"crv_array\0\xe0\x01crv_id\0\x09\xe0\x02crv_pnt_arr\0\xf9".to_vec();
        payload.extend_from_slice(&[count, 4]);
        payload.extend_from_slice(body);
        payload.extend_from_slice(b"\xe0\x01crv_hdr_geom_ptr[0]\0\x0a\xe0\x01crv_hdr_geom_ptr[1]\0\x0b\xe0\x01next_crv_hdr_ptr[0]\0\x09\xe0\x01next_crv_hdr_ptr[1]\0\x09topol_ref_data\0");
        payload
    };
    let mut losses = Vec::new();
    let records = crate::decode::with_service_context(|ctx| {
        crate::curve::two_chart_pcurve_samples(
            ctx,
            &make_payload(&body, 3),
            Some(&BTreeSet::from([10, 11])),
            &mut losses,
        )
    })
    .expect("bounded angular samples");
    assert!(losses.iter().any(|loss| loss.code
        == crate::loss::CreoLossCode::PcurveSampleCoordinatesDropped.kind()
        && loss.message.contains("3 paired boundary samples")));
    assert_eq!(records.len(), 1);
    assert_eq!(
        records[0].samples[0][0][1],
        f64::from_bits(0x3c92_abcd_ef12_3400)
    );
    assert_eq!(
        records[0].samples[0][1][1],
        f64::from_bits(0x3d15_2637_4859_6a7b)
    );
    for (body, count) in [(&body[..7], 3), (&body[..16], 3), (&body[..], 4)] {
        let mut losses = Vec::new();
        let records = crate::decode::with_service_context(|ctx| {
            crate::curve::two_chart_pcurve_samples(
                ctx,
                &make_payload(body, count),
                Some(&BTreeSet::from([10, 11])),
                &mut losses,
            )
        })
        .expect("bounded sample refusal");
        assert!(records.is_empty());
        assert!(losses.iter().any(|loss| loss.code
            == crate::loss::CreoLossCode::TwoChartScalarFrameUnresolved.kind()
            && loss.message.contains("Curve 9")));
    }
    for (bytes, complete) in [(&body[..], true), (&body[..7], false), (&body[..16], false)] {
        let result = decode(build_prt(
            "samples",
            &[("ND:0:VisibGeom:0", make_payload(bytes, 3))],
        ));
        assert_valid(&result);
        let expected = if complete {
            crate::loss::CreoLossCode::PcurveSampleCoordinatesDropped
        } else {
            crate::loss::CreoLossCode::TwoChartScalarFrameUnresolved
        };
        assert!(result
            .report()
            .losses
            .iter()
            .any(|loss| loss.code == expected.kind()));
    }
}
#[test]
fn floating_cylinder_instances_share_bounded_frame_admission() {
    let envelope = [
        0x18, 0x18, 0x13, 0x2f, 0x1c, 0, 0x2f, 0x10, 0, 0x18, 0x48, 0x24, 0, 0x2f, 0x28, 0, 0x2f,
        0x1c, 0, 0x48, 0, 0,
    ];
    for section in ["ActDatums", "VisibGeom"] {
        for refusal in 0..7 {
            let mut envelope = envelope;
            if refusal == 1 {
                envelope[7] = 0x08;
            } else if refusal == 2 {
                envelope[17] = 0x18;
            } else if refusal == 4 {
                envelope[2] = 0x18;
            }
            let tiny = if section == "ActDatums" { 0x32 } else { 0x19 };
            let mut matrix = vec![tiny, 0x90, 0, 0, 0, 0, 0, 0, 0x0f, 0x18, 0xe5, 0x10, 0x10];
            matrix.extend_from_slice(&[tiny, 0x90, 0, 0, 0, 0, 0, 0, 0x18]);
            if refusal == 5 || refusal == 6 {
                // A rotation whose axis tilts by 0.5 rad refuses the carrier:
                // neither the coordinate-axis production (the axis is no
                // coordinate axis) nor the complete-rotation production (the
                // tilted carrier disagrees with the stored corners) admits
                // it. Columns u=(cos,sin,0), v=(0,0,1), n=(sin,-cos,0) in
                // row-major slots, tilted in opposite directions.
                let (sin, cos) = if refusal == 5 {
                    (-0.5_f64).sin_cos()
                } else {
                    0.5_f64.sin_cos()
                };
                let token = |value: f64| -> Vec<u8> {
                    match value {
                        0.0 => vec![0x18],
                        1.0 => vec![0x0f],
                        x if x > 0.0 => {
                            let mut bytes = vec![0x28];
                            bytes.extend_from_slice(&x.to_be_bytes()[1..]);
                            bytes
                        }
                        x => {
                            let mut bytes = vec![0x45];
                            bytes.extend_from_slice(&x.to_be_bytes()[1..7]);
                            bytes
                        }
                    }
                };
                matrix = [cos, 0.0, sin, sin, 0.0, -cos, 0.0, 1.0, 0.0]
                    .into_iter()
                    .flat_map(token)
                    .collect();
            }
            matrix.extend_from_slice(&[0x2f, 0x20, 0, 0x2f, 0x1c, 0, 0x48, 0x18, 0]);
            let radius = [0x2f, if refusal == 3 { 0x08 } else { 0x10 }, 0];
            let mut payload = b"srf_array\0\xf8\x02".to_vec();
            payload.extend_from_slice(&[9, 0x24, 4, 0xf6, 0, 11]);
            payload.extend_from_slice(&envelope);
            payload.extend_from_slice(
                b"\xe0\x00srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03",
            );
            payload.extend_from_slice(&matrix);
            payload.extend_from_slice(b"\xe0\x02radius\0");
            payload.extend_from_slice(&radius);
            payload.extend_from_slice(b"\xf1\xf7\x0e\xe3");
            payload.extend_from_slice(&[11, 0x24, 4, 0xf6, 0, 0]);
            payload.extend_from_slice(&envelope);
            payload.push(0xe3);
            payload.extend_from_slice(&matrix);
            payload.extend_from_slice(&radius);
            payload.push(0xe3);
            let name = format!("ND:0:{section}:0");
            let result = decode(build_prt("c", &[(name.as_str(), payload)]));
            assert_valid(&result);
            let namespace = if section == "ActDatums" {
                "actdatums"
            } else {
                "visibgeom"
            };
            for id in [9, 11] {
                let cylinder = result.ir().geometry.surfaces.iter().find_map(|surface| {
                    if surface.id.as_str() == format!("creo:{namespace}:surface#{id}") {
                        if let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) =
                            &surface.geometry
                        {
                            return Some(cylinder);
                        }
                    }
                    None
                });
                assert_eq!(
                    cylinder.is_some(),
                    refusal == 0,
                    "section={section} refusal={refusal} id={id}"
                );
                if let Some(cylinder) = cylinder {
                    assert_eq!(cylinder.origin().get(), [8.0, 7.0, -6.0].into());
                    assert_eq!(*cylinder.frame().axis().as_raw(), [0.0, -1.0, 0.0].into());
                    assert_eq!(cylinder.radius().get(), 4.0);
                }
            }
            if refusal != 0 {
                assert!(result.report().losses.iter().any(|loss| {
                    loss.code == crate::loss::CreoLossCode::CylinderRotationFrameUnresolved.kind()
                }));
            }
        }
    }
}

#[test]
fn subunit_rotation_pipeline_uses_the_shared_frame_gate() {
    let mut frame = vec![0x0f, 0x18, 0x19, 0x80, 0, 0, 0, 0, 0, 0, 0x18, 0x10, 0x18];
    frame.extend([0x19, 0x80, 0, 0, 0, 0, 0, 0, 0x18, 0x10]);
    frame.extend([0x18, 0x2f, 0x08, 0, 0x2f, 0x10, 0]);
    let envelope = [
        0x18, 0x2f, 0x10, 0, 0x11, 0x2f, 0x24, 0, 0x48, 0, 0, 0x0f, 0x48, 0x18, 0, 0x2f, 0, 0,
        0x2f, 0x08, 0, 0x19, 0x80, 0, 0, 0, 0, 0, 0,
    ];
    for trailing in [false, true] {
        let mut payload = b"srf_array\0\xf8\x01".to_vec();
        payload.extend([7, 0x24, 4, 0x01, 0, 0]);
        payload.extend(envelope);
        payload.extend(b"\xe0\0srf_prim_ptr(cylinder)\0\xe0\x02local_sys\0\xf9\x04\x03");
        payload.extend(&frame);
        if trailing {
            payload.push(0x18);
        }
        payload.extend(b"\xe0\x02radius\0\x2f\x00\x00\xe1crv_array\0\xf3\xf8\0");
        let mut active = b"srf_array\0\xf8\x01".to_vec();
        active.extend([9, 0x22, 4, 0xf6, 0, 7]);
        active.extend([
            0x18, 0x18, 0x2f, 0, 0, 0x2f, 0, 0, 0x18, 0x2f, 0x08, 0, 0x2f, 0x10, 0, 0x2f, 0, 0,
            0x0f, 0x2f, 0x10, 0,
        ]);
        active.push(0xe3);
        active.extend(&frame);
        if trailing {
            active.push(0x18);
        }
        active.extend([0xe3, 0xe1]);
        let result = decode(build_prt(
            "integration",
            &[("ND:0:VisibGeom:0", payload), ("ND:0:ActDatums:0", active)],
        ));
        assert_valid(&result);
        let native = result
            .ir()
            .native
            .namespace_any("creo")
            .expect("native Creo");
        let parameter = native.arenas()["surface_parameters"]
            .iter()
            .find(|record| record.id() == "creo:visibgeom:surface_parameter#7")
            .expect("named envelope");
        assert_eq!(
            crate::test_support::native_bytes(&parameter.fields().expect("fields")["body"]),
            envelope
        );
        let active_plane = result
            .ir()
            .geometry
            .surfaces
            .iter()
            .find(|surface| surface.id.as_str() == "creo:actdatums:surface#9");
        if trailing {
            assert!(active_plane.is_none());
            assert!(result.report().losses.iter().any(|loss| loss.code
                == crate::loss::CreoLossCode::ActiveBoundaryPlaneUnresolved.kind()
                && loss.message.contains('9')));
        } else {
            let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) =
                active_plane.expect("source-owned boundary plane").geometry
            else {
                panic!("plane chart");
            };
            assert_eq!(<[f64; 3]>::from(plane.origin().get()), [0.0, 3.0, 4.0]);
            assert!(plane.frame().axis().as_raw().z < -0.999_999_999);
        }
        let surface = result
            .ir()
            .geometry
            .surfaces
            .iter()
            .find(|s| s.id.as_str() == "creo:visibgeom:surface#7");
        if trailing {
            assert!(surface.is_none_or(|surface| matches!(
                surface.geometry,
                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Unknown { .. })
            )));
            assert!(result.report().losses.iter().any(|loss| loss.code
                == crate::loss::CreoLossCode::RevolutionCarrierUnresolved.kind()
                && loss.message.contains('7')));
        } else {
            let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) =
                surface.expect("named cylinder").geometry
            else {
                panic!("cylinder carrier");
            };
            assert_eq!(cylinder.radius().get(), 2.0);
            assert_eq!(<[f64; 3]>::from(cylinder.origin().get()), [0.0, 3.0, 4.0]);
        }
    }
    for trailing in [false, true] {
        let mut payload = b"srf_array\0\xf8\x01".to_vec();
        payload.extend([7, 0x24, 4, 0x01, 0, 0]);
        payload.extend(envelope);
        payload.push(0xe3);
        payload.extend(&frame);
        if trailing {
            payload.push(0x18);
        }
        payload.extend([0x2f, 0, 0, 0xe3]);
        payload.extend(b"crv_array\0\xf3\xf8\0");
        let result = decode(build_prt("integration", &[("ND:0:VisibGeom:0", payload)]));
        assert_valid(&result);
        let surface = result
            .ir()
            .geometry
            .surfaces
            .iter()
            .find(|s| s.id.as_str() == "creo:visibgeom:surface#7");
        if trailing {
            assert!(surface.is_none_or(|surface| matches!(
                surface.geometry,
                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Unknown { .. })
            )));
            assert!(result.report().losses.iter().any(|loss| loss.code
                == crate::loss::CreoLossCode::RevolutionCarrierUnresolved.kind()
                && loss.message.contains('7')));
        } else {
            let SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) =
                surface.expect("inline cylinder").geometry
            else {
                panic!("cylinder carrier");
            };
            assert_eq!(cylinder.radius().get(), 2.0);
            assert_eq!(<[f64; 3]>::from(cylinder.origin().get()), [0.0, 3.0, 4.0]);
        }
    }
    let mut sampled = b"topol_ref_data\0".to_vec();
    sampled.extend([13, 0, 4, 1, 0xf6, 0xfc, 2]);
    sampled.extend([
        0x18, 0xe4, 0x13, 0x18, 0x19, 0x80, 0, 0, 0, 0, 0, 0, 0x2f, 0x14, 0, 0x13, 0x2f, 0x14, 0,
    ]);
    sampled.extend([11, 9, 13, 13, 0, 0, 0xe3, 0xe1, 0xe3]);
    let samples = crate::decode::with_service_context(|ctx| {
        crate::curve::two_chart_pcurve_samples(
            ctx,
            &sampled,
            Some(&std::collections::BTreeSet::from([11, 9])),
            &mut Vec::new(),
        )
    })
    .expect("counted endpoint charts");
    assert_eq!(samples.len(), 1);
    assert_eq!(
        samples[0].samples[1][0],
        [f64::from_bits(0x3c80_0000_0000_0000), 5.0]
    );
}
#[test]
fn angular_wall_chart_pipeline_requires_a_complete_rotation() {
    fn scalar(bytes: &mut Vec<u8>, value: f64) {
        let raw = value.to_be_bytes();
        if value == 0.0 {
            bytes.push(0x18);
        } else if value == 1.0 {
            bytes.push(0x0f);
        } else if value == -0.6 {
            assert_eq!(&raw[..2], &[0xbf, 0xe3]);
            bytes.push(0xb6);
            bytes.extend_from_slice(&raw[2..]);
        } else {
            bytes.push(if raw[0] == 0x3f { 0x41 } else { 0x2d });
            bytes.extend_from_slice(&raw[1..]);
        }
    }
    for complete in [true, false] {
        let mut payload = b"srf_array\0\xf8\x01".to_vec();
        payload.extend_from_slice(&[9, 0x22, 4, 1, 1, 0]);
        for value in [0.0, 0.0, 4.0, 6.0, 7.0, 11.0, 13.0, 11.0, 15.8, 16.6] {
            scalar(&mut payload, value);
        }
        payload.push(0xe3);
        for value in [
            1.0, 0.0, 0.0, 0.0, 0.8, -0.6, 0.0, 0.6, 0.8, 7.0, 11.0, 13.0,
        ] {
            scalar(&mut payload, value);
        }
        if !complete {
            payload.push(0xff);
        }
        payload.extend_from_slice(b"\xe3crv_array\0\xf3\xf8\0");
        let result = decode(build_prt("integration", &[("ND:0:VisibGeom:0", payload)]));
        let plane = result.ir().geometry.surfaces.iter().find_map(|surface| {
            if surface.id.as_str() != "creo:visibgeom:surface#9" {
                return None;
            }
            match &surface.geometry {
                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) => Some(plane),
                _ => None,
            }
        });
        if complete {
            let plane = plane.expect("complete wall rotation");
            assert_eq!(plane.origin().get(), [7.0, 11.0, 13.0].into());
            let normal = plane.frame().axis().as_raw();
            assert!(normal.x.abs() < 1.0e-12);
            assert!((normal.y + 0.6).abs() < 1.0e-12);
            assert!((normal.z - 0.8).abs() < 1.0e-12);
        } else {
            assert!(plane.is_none());
            assert!(result.report().losses.iter().any(|loss| {
                loss.code == crate::loss::CreoLossCode::PlaneAngularFrameUnresolved.kind()
                    && loss.message.contains('9')
            }));
        }
        assert_valid(&result);
    }
}

#[test]
fn angular_wall_envelope_arbitrates_between_rotation_and_support_frame() {
    fn scalar(bytes: &mut Vec<u8>, value: f64) {
        let raw = value.to_be_bytes();
        if value == 0.0 {
            bytes.push(0x18);
        } else if value == 1.0 {
            bytes.push(0x0f);
        } else if raw[0] == 0xbf && (0xdf..=0xfc).contains(&raw[1]) {
            // Negative values between about -0.49 and -1.9 are dictionary
            // tokens: the opener carries the second IEEE byte.
            bytes.push(raw[1] - 0x2d);
            bytes.extend_from_slice(&raw[2..]);
        } else {
            bytes.push(if raw[0] == 0x3f { 0x28 } else { 0x2d });
            bytes.extend_from_slice(&raw[1..]);
        }
    }
    // The envelope of the rectangle `rect` under the angular chart whose first
    // two columns are `rotation`'s and whose origin is `origin`.
    fn envelope(rotation: [f64; 9], origin: [f64; 3], rect: [f64; 4]) -> [f64; 10] {
        let [u0, v0, u1, v1] = rect;
        let corner = |u: f64, v: f64| -> [f64; 3] {
            std::array::from_fn(|axis| {
                origin[axis] + u * rotation[axis * 3] + v * rotation[axis * 3 + 1]
            })
        };
        let corners = [
            corner(u0, v0),
            corner(u0, v1),
            corner(u1, v0),
            corner(u1, v1),
        ];
        let mut values = [0.0; 10];
        values[..4].copy_from_slice(&rect);
        for axis in 0..3 {
            values[4 + axis] = corners
                .iter()
                .map(|point| point[axis])
                .fold(f64::INFINITY, f64::min);
            values[7 + axis] = corners
                .iter()
                .map(|point| point[axis])
                .fold(f64::NEG_INFINITY, f64::max);
        }
        values
    }
    // Both readings below decode the same bytes: the support-frame production
    // reads `wall`'s first row as zero and negates the origin, so its chart
    // differs from the angular chart, which owns the stored envelope.
    let wall = [1.0, 0.0, 0.0, 0.0, 0.8, -0.6, 0.0, 0.6, 0.8];
    // A rotation about Z; the production's chart is the mirror of the angular
    // chart, and over a rectangle centred on the origin both span one box.
    let turn = [0.8, -0.6, 0.0, 0.6, 0.8, 0.0, 0.0, 0.0, 1.0];
    let cases = [
        // (rotation, origin, rectangle, outcome)
        (wall, [7.0, 11.0, 13.0], [0.0, 0.0, 4.0, 6.0], "rotation"),
        (wall, [0.0, 0.0, 0.0], [0.0, 0.0, 4.0, 6.0], "rotation"),
        (turn, [0.0, 0.0, 0.0], [-1.0, -1.0, 1.0, 1.0], "refused"),
    ];
    for (rotation, origin, rect, outcome) in cases {
        let mut payload = b"srf_array\0\xf8\x01".to_vec();
        payload.extend_from_slice(&[9, 0x22, 4, 1, 1, 0]);
        for value in envelope(rotation, origin, rect) {
            scalar(&mut payload, value);
        }
        payload.push(0xe3);
        for value in rotation.into_iter().chain(origin) {
            scalar(&mut payload, value);
        }
        payload.extend_from_slice(b"\xe3crv_array\0\xf3\xf8\0");
        let result = decode(build_prt("integration", &[("ND:0:VisibGeom:0", payload)]));
        assert_valid(&result);
        let plane = result.ir().geometry.surfaces.iter().find_map(|surface| {
            if surface.id.as_str() != "creo:visibgeom:surface#9" {
                return None;
            }
            match &surface.geometry {
                SurfaceGeometry::Solved(SolvedSurfaceGeometry::Plane(plane)) => Some(plane),
                _ => None,
            }
        });
        let losses = result
            .report()
            .losses
            .iter()
            .filter(|loss| loss.message.contains("Plane 9 local system"))
            .collect::<Vec<_>>();
        match outcome {
            "rotation" => {
                let plane = plane.expect("rotation kept");
                assert_eq!(plane.origin().get(), origin.into());
                let normal = plane.frame().axis().as_raw();
                assert!(normal.x.abs() < 1.0e-12);
                assert!((normal.y + 0.6).abs() < 1.0e-12);
                assert!((normal.z - 0.8).abs() < 1.0e-12);
                assert!(losses.is_empty());
            }
            _ => {
                // Both reproduce the envelope with different charts: no
                // carrier, the bytes stay native, and one attributed loss.
                // The rotation and the production are both refused, so the
                // frame bytes stay in the native parameter body. The flat
                // envelope still yields its axis-aligned plane; neither
                // chart's reference direction is used.
                let native = result
                    .ir()
                    .native
                    .namespace_any("creo")
                    .expect("native Creo");
                let local_system = native.arenas()["plane_local_systems"]
                    .first()
                    .expect("retained local system");
                assert!(local_system.fields().expect("fields")["u_axis"].is_null());
                let body = crate::test_support::native_bytes(
                    &local_system.fields().expect("fields")["body"],
                );
                let mut frame = Vec::new();
                for value in rotation.into_iter().chain(origin) {
                    scalar(&mut frame, value);
                }
                assert!(body.ends_with(&frame));
                let plane = plane.expect("envelope-only plane");
                assert_eq!(plane.origin().get(), [0.0, 0.0, 0.0].into());
                assert_eq!(losses.len(), 1);
                assert_eq!(
                    losses[0].code,
                    crate::loss::CreoLossCode::PlaneAngularFrameUnresolved.kind()
                );
            }
        }
    }
}

#[test]
fn positive_lower_bend_pipeline_reconciles_named_and_inline_carriers() {
    fn scalar(bytes: &mut Vec<u8>, value: f64) {
        if value == 0.0 {
            bytes.push(0x18);
            return;
        }
        let raw = value.to_be_bytes();
        bytes.push(if raw[0] == 0x3f { 0x28 } else { 0x2d });
        bytes.extend_from_slice(&raw[1..]);
    }
    let lower = 0.7_f64;
    let radius = 4.0;
    let mut envelope = Vec::new();
    scalar(&mut envelope, lower);
    scalar(&mut envelope, 0.0);
    envelope.push(0x12);
    for value in [
        5.0,
        7.0,
        11.0 + radius * lower.sin(),
        13.0,
        7.0 + radius * lower.cos(),
        11.0 + radius,
        18.0,
    ] {
        scalar(&mut envelope, value);
    }
    let mut matrix = vec![0x0f, 0x18, 0xe5, 0x0f, 0x18, 0xe5, 0x0f];
    for value in [7.0, 11.0, 13.0] {
        scalar(&mut matrix, value);
    }
    for section in ["VisibGeom", "ActDatums"] {
        for agrees in [true, false] {
            let encoded_radius = if agrees {
                [0x2f, 0x10, 0]
            } else {
                [0x2f, 0x14, 0]
            };
            let mut payload = b"srf_array\0\xf8\x02".to_vec();
            payload.extend_from_slice(&[9, 0x24, 4, 0xf6, 1, 11]);
            payload.extend_from_slice(&envelope);
            payload.extend_from_slice(
                b"\xe0\0srf_prim_ptr(cylinder)\0\xe3\xe0\x02local_sys\0\xf9\x04\x03",
            );
            payload.extend_from_slice(&matrix);
            payload.extend_from_slice(b"\xe0\x02radius\0");
            payload.extend_from_slice(&encoded_radius);
            payload.extend_from_slice(b"\xf1\xf7\x0e\xe3");
            payload.extend_from_slice(&[11, 0x24, 4, 0xf6, 1, 0]);
            payload.extend_from_slice(&envelope);
            payload.extend_from_slice(b"\xf7\x25\xe3");
            payload.extend_from_slice(&matrix);
            payload.extend_from_slice(&encoded_radius);
            payload.extend_from_slice(b"\xe3crv_array\0\xf3\xf8\0");
            let result = decode(build_prt(
                "integration",
                &[(&format!("ND:0:{section}:0"), payload)],
            ));
            let cylinders = result
                .ir()
                .geometry
                .surfaces
                .iter()
                .filter_map(|surface| match &surface.geometry {
                    SurfaceGeometry::Solved(SolvedSurfaceGeometry::Cylinder(cylinder)) => {
                        Some(cylinder)
                    }
                    _ => None,
                })
                .collect::<Vec<_>>();
            if agrees {
                assert_eq!(cylinders.len(), 2);
                for cylinder in cylinders {
                    assert_eq!(cylinder.origin().get(), [7.0, 11.0, 13.0].into());
                    assert_eq!(cylinder.radius().get(), radius);
                    assert_eq!(*cylinder.frame().axis().as_raw(), [0.0, 0.0, 1.0].into());
                    assert_eq!(
                        *cylinder.frame().reference().as_raw(),
                        [1.0, 0.0, 0.0].into()
                    );
                    let frame = crate::surface::PositionalCylinderFrame::new(
                        [7.0, 11.0, 13.0],
                        [0.0, 0.0, 1.0],
                        [1.0, 0.0, 0.0],
                        radius,
                        None,
                    )
                    .expect("signed cylinder");
                    assert_eq!(
                        crate::surface::cylinder_frame_readers::rotation_cylinder_parameter_bounds(
                            &envelope, frame,
                        ),
                        Some([[lower, std::f64::consts::FRAC_PI_2], [0.0, 5.0]])
                    );
                }
            } else {
                assert!(cylinders.is_empty());
                assert!(result.report().losses.iter().any(|loss| {
                    loss.code
                        == crate::loss::CreoLossCode::CylinderRotationEnvelopeUnresolved.kind()
                        && loss.message.contains("11")
                }));
            }
            assert_valid(&result);
        }
    }
}
