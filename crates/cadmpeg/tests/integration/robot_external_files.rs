// SPDX-License-Identifier: Apache-2.0
//! End-to-end CLI tests for URDF and MJCF external STL meshes, ROS
//! `--package NAME=DIR`, multi-file MJCF `<include>`, and root-jail refusals.

use std::fmt::Write as _;
use std::fs;
use std::path::Path;

use cadmpeg_ir::design::dimension::Dimension;
use cadmpeg_ir::design::feature::FeatureOperation;
use cadmpeg_ir::design::ops::shared::{AxisLimits, JointConnector, JointKind};
use cadmpeg_ir::physics::ColliderShape;
use cadmpeg_ir::tessellation::{Meshed, TessellationMesh};
use cadmpeg_ir::{CadIr, ReadOptions};
use tempfile::tempdir;

use crate::binary_support::cadmpeg;
use crate::support::corpus;

fn read_cadir(path: &Path) -> CadIr {
    let bytes = fs::read(path).expect("read cadir");
    CadIr::read(&bytes, &ReadOptions::default())
        .expect("parse cadir")
        .without_sidecar()
        .0
}

fn world_mesh_vertices_by_link(ir: &CadIr) -> std::collections::BTreeMap<String, Vec<[f64; 3]>> {
    let mut def_transforms: std::collections::BTreeMap<&str, cadmpeg_ir::transform::Transform> =
        std::collections::BTreeMap::new();
    let mut def_names: std::collections::BTreeMap<&str, String> = std::collections::BTreeMap::new();
    for occ in &ir.model.occurrences {
        if let Some(tf) = occ.transform {
            def_transforms.insert(occ.prototype.as_str(), tf);
        }
        if let Some(name) = &occ.name {
            def_names.insert(occ.prototype.as_str(), name.clone());
        }
    }
    let mut out = std::collections::BTreeMap::new();
    for tess in &ir.model.tessellations {
        let (key, tf) = match &tess.of {
            Meshed::Definition { definition, .. } => {
                let name = def_names
                    .get(definition.as_str())
                    .cloned()
                    .unwrap_or_else(|| "world".to_owned());
                let tf = def_transforms
                    .get(definition.as_str())
                    .copied()
                    .unwrap_or_default();
                (name, tf)
            }
            _ => (
                "world".to_owned(),
                cadmpeg_ir::transform::Transform::identity(),
            ),
        };
        let rows = tf.affine_rows();
        let TessellationMesh::List { vertices, .. } = tess.mesh() else {
            panic!("expected list mesh");
        };
        let mut pts = Vec::new();
        for v in vertices {
            let p = v.get();
            let wx = rows[0][0] * p.x + rows[0][1] * p.y + rows[0][2] * p.z + rows[0][3];
            let wy = rows[1][0] * p.x + rows[1][1] * p.y + rows[1][2] * p.z + rows[1][3];
            let wz = rows[2][0] * p.x + rows[2][1] * p.y + rows[2][2] * p.z + rows[2][3];
            pts.push([wx, wy, wz]);
        }
        sort_points(&mut pts);
        out.insert(key, pts);
    }
    out
}

fn sort_points(pts: &mut [[f64; 3]]) {
    pts.sort_by(|a, b| {
        a[0].total_cmp(&b[0])
            .then_with(|| a[1].total_cmp(&b[1]))
            .then_with(|| a[2].total_cmp(&b[2]))
    });
}

fn rotate_about_axis(pt: [f64; 3], origin: [f64; 3], axis: [f64; 3], angle: f64) -> [f64; 3] {
    let p = [pt[0] - origin[0], pt[1] - origin[1], pt[2] - origin[2]];
    let (s, c) = angle.sin_cos();
    let dot = p[0] * axis[0] + p[1] * axis[1] + p[2] * axis[2];
    let cross = [
        axis[1] * p[2] - axis[2] * p[1],
        axis[2] * p[0] - axis[0] * p[2],
        axis[0] * p[1] - axis[1] * p[0],
    ];
    [
        p[0] * c + cross[0] * s + axis[0] * dot * (1.0 - c) + origin[0],
        p[1] * c + cross[1] * s + axis[1] * dot * (1.0 - c) + origin[1],
        p[2] * c + cross[2] * s + axis[2] * dot * (1.0 - c) + origin[2],
    ]
}

fn revolute_rest_pose(ir: &CadIr) -> ([f64; 3], [f64; 3], f64) {
    for feat in &ir.design.features {
        if let FeatureOperation::Joint(joint) = &feat.definition.operation {
            let Some(JointConnector::Frame(frame_ctor)) = joint.connectors.first() else {
                continue;
            };
            let frame = frame_ctor.resolved.as_ref().expect("joint resolved frame");
            let origin = frame.origin.get();
            let axis = frame.z_axis.as_raw();
            if let JointKind::Motion { limits, .. } = &joint.kind {
                for lim in limits {
                    if let AxisLimits::Rotation {
                        rest: Some(Dimension::Literal(val)),
                        ..
                    } = lim
                    {
                        return (
                            [origin.x, origin.y, origin.z],
                            [axis.x, axis.y, axis.z],
                            val.get(),
                        );
                    }
                }
            }
        }
    }
    panic!("expected revolute joint with rest coordinate in MJCF IR");
}

fn ascii_stl_cube(side: f64) -> String {
    let h = side * 0.5;
    let c = [
        [-h, -h, -h],
        [h, -h, -h],
        [h, h, -h],
        [-h, h, -h],
        [-h, -h, h],
        [h, -h, h],
        [h, h, h],
        [-h, h, h],
    ];
    let tris = [
        [c[0], c[2], c[1]],
        [c[0], c[3], c[2]],
        [c[4], c[5], c[6]],
        [c[4], c[6], c[7]],
        [c[0], c[1], c[5]],
        [c[0], c[5], c[4]],
        [c[2], c[3], c[7]],
        [c[2], c[7], c[6]],
        [c[1], c[2], c[6]],
        [c[1], c[6], c[5]],
        [c[3], c[0], c[4]],
        [c[3], c[4], c[7]],
    ];
    let mut s = String::from("solid cube\n");
    for tri in tris {
        s.push_str("  facet normal 0 0 1\n    outer loop\n");
        for [x, y, z] in tri {
            writeln!(s, "      vertex {x} {y} {z}").expect("write vertex");
        }
        s.push_str("    endloop\n  endfacet\n");
    }
    s.push_str("endsolid cube\n");
    s
}

/// Exact issue #6397 reproducer: `hinge.urdf` must decode the same 2 meshes,
/// 2 colliders, and 1 rigid body at the same world places as `hinge.xml`.
#[test]
fn urdf_and_mjcf_reproducer_yield_matching_meshes_and_colliders() {
    let dir = tempdir().expect("tempdir");
    let hinge_urdf = dir.path().join("hinge.urdf");
    let hinge_xml = dir.path().join("hinge.xml");
    let from_urdf = dir.path().join("from_urdf.cadir.json");
    let from_mjcf = dir.path().join("from_mjcf.cadir.json");

    for (target, label) in [(&hinge_urdf, "urdf"), (&hinge_xml, "mjcf")] {
        let out = cadmpeg()
            .arg("convert")
            .arg(corpus("f3d/joint_revolute_limits.f3d"))
            .args(["--simulation", "-o"])
            .arg(target)
            .output()
            .expect("cadmpeg write");
        assert!(
            out.status.success(),
            "write {label} failed: {}",
            String::from_utf8_lossy(&out.stderr)
        );
    }

    let urdf_read = cadmpeg()
        .arg("convert")
        .arg(&hinge_urdf)
        .args(["-o"])
        .arg(&from_urdf)
        .arg("--verbose")
        .output()
        .expect("cadmpeg read urdf");
    let urdf_stderr = String::from_utf8_lossy(&urdf_read.stderr);
    assert!(urdf_read.status.success(), "read urdf: {urdf_stderr}");
    assert!(
        !urdf_stderr.contains("mesh.external-not-read"),
        "unexpected external mesh loss: {urdf_stderr}"
    );
    assert!(urdf_stderr.contains("check: OK"), "{urdf_stderr}");

    let mjcf_read = cadmpeg()
        .arg("convert")
        .arg(&hinge_xml)
        .args(["-o"])
        .arg(&from_mjcf)
        .arg("--verbose")
        .output()
        .expect("cadmpeg read mjcf");
    let mjcf_stderr = String::from_utf8_lossy(&mjcf_read.stderr);
    assert!(mjcf_read.status.success(), "read mjcf: {mjcf_stderr}");
    assert!(mjcf_stderr.contains("check: OK"), "{mjcf_stderr}");

    let ir_urdf = read_cadir(&from_urdf);
    let ir_mjcf = read_cadir(&from_mjcf);

    assert_eq!(ir_urdf.model.tessellations.len(), 2);
    assert_eq!(ir_urdf.model.colliders.len(), 2);
    assert_eq!(ir_urdf.model.rigid_bodies.len(), 1);
    assert!(ir_urdf
        .model
        .colliders
        .iter()
        .all(|c| matches!(c.shape, ColliderShape::ConvexHull)));

    assert_eq!(ir_mjcf.model.tessellations.len(), 2);
    assert_eq!(ir_mjcf.model.colliders.len(), 2);
    assert_eq!(ir_mjcf.model.rigid_bodies.len(), 1);

    let urdf_meshes = world_mesh_vertices_by_link(&ir_urdf);
    let mjcf_meshes = world_mesh_vertices_by_link(&ir_mjcf);

    // Grounded base mesh matches directly in world space within STL f32 precision.
    let urdf_world = urdf_meshes.get("world").expect("urdf world mesh");
    let mjcf_world = mjcf_meshes.get("world").expect("mjcf world mesh");
    assert_eq!(urdf_world.len(), mjcf_world.len());
    for (u, m) in urdf_world.iter().zip(mjcf_world.iter()) {
        for axis in 0..3 {
            assert!(
                (u[axis] - m[axis]).abs() < 1e-3,
                "world vertex axis {axis}: urdf={} mjcf={}",
                u[axis],
                m[axis]
            );
        }
    }

    // Moving link starts at q=0 in URDF (urdf/joint.start-omitted) and at q=rest
    // in MJCF; evaluating the URDF link at the MJCF joint's rest coordinate matches
    // within STL f32 precision.
    let (origin, axis, rest) = revolute_rest_pose(&ir_mjcf);
    let mut urdf_link_at_rest: Vec<[f64; 3]> = urdf_meshes
        .get("link")
        .expect("urdf link mesh")
        .iter()
        .map(|&pt| rotate_about_axis(pt, origin, axis, rest))
        .collect();
    sort_points(&mut urdf_link_at_rest);
    let mjcf_link = mjcf_meshes.get("link").expect("mjcf link mesh");
    assert_eq!(urdf_link_at_rest.len(), mjcf_link.len());
    for (u, m) in urdf_link_at_rest.iter().zip(mjcf_link.iter()) {
        for axis_idx in 0..3 {
            assert!(
                (u[axis_idx] - m[axis_idx]).abs() < 1e-3,
                "link vertex axis {axis_idx}: urdf={} mjcf={}",
                u[axis_idx],
                m[axis_idx]
            );
        }
    }
}

#[test]
fn urdf_package_flag_resolves_ros_package_and_refuses_escapes() {
    let outer = tempdir().expect("outer");
    let model_dir = outer.path().join("robot_dir");
    let pkg_dir = outer.path().join("my_robot_pkg");
    fs::create_dir_all(model_dir.join("meshes")).expect("model meshes");
    fs::create_dir_all(pkg_dir.join("meshes")).expect("pkg meshes");

    let cube = ascii_stl_cube(0.1);
    fs::write(outer.path().join("secret.stl"), &cube).expect("secret");
    fs::write(pkg_dir.join("meshes/part.stl"), &cube).expect("pkg stl");

    #[cfg(unix)]
    {
        use std::os::unix::fs::symlink;
        symlink(
            outer.path().join("secret.stl"),
            model_dir.join("meshes/escape_link.stl"),
        )
        .expect("model symlink");
        symlink(
            outer.path().join("secret.stl"),
            pkg_dir.join("meshes/pkg_escape.stl"),
        )
        .expect("pkg symlink");
    }

    let urdf_path = model_dir.join("bot.urdf");
    fs::write(
        &urdf_path,
        r#"<?xml version="1.0"?>
<robot name="pkg_bot">
  <link name="base">
    <visual><geometry><mesh filename="package://my_robot/meshes/part.stl"/></geometry></visual>
    <collision><geometry><mesh filename="package://my_robot/meshes/part.stl"/></geometry></collision>
    <visual><geometry><mesh filename="package://unmapped_pkg/meshes/other.stl"/></geometry></visual>
    <visual><geometry><mesh filename="../secret.stl"/></geometry></visual>
    <visual><geometry><mesh filename="meshes/escape_link.stl"/></geometry></visual>
    <visual><geometry><mesh filename="package://my_robot/meshes/pkg_escape.stl"/></geometry></visual>
  </link>
</robot>"#,
    )
    .expect("urdf");

    // 1. Without --package, package://my_robot is reported with its path.
    let out_no_pkg = outer.path().join("no_pkg.cadir.json");
    let run1 = cadmpeg()
        .arg("convert")
        .arg(&urdf_path)
        .args(["--verbose", "-o"])
        .arg(&out_no_pkg)
        .output()
        .expect("run1");
    let err1 = String::from_utf8_lossy(&run1.stderr);
    assert!(run1.status.success(), "{err1}");
    assert!(
        err1.contains("package://my_robot/meshes/part.stl"),
        "{err1}"
    );
    assert_eq!(read_cadir(&out_no_pkg).model.tessellations.len(), 0);

    // 2. With --package my_robot=<pkg_dir>, my_robot resolves while escapes and unmapped fail cleanly.
    let out_with_pkg = outer.path().join("with_pkg.cadir.json");
    let report_with_pkg = outer.path().join("with_pkg.report.json");
    let pkg_arg = format!("my_robot={}", pkg_dir.display());
    let run2 = cadmpeg()
        .arg("convert")
        .arg(&urdf_path)
        .args(["--package", &pkg_arg, "--verbose", "--report"])
        .arg(&report_with_pkg)
        .args(["-o"])
        .arg(&out_with_pkg)
        .output()
        .expect("run2");
    let err2 = String::from_utf8_lossy(&run2.stderr);
    assert!(run2.status.success(), "{err2}");
    assert!(err2.contains("check: OK"), "{err2}");
    let report_json = fs::read_to_string(&report_with_pkg).expect("read full report");
    assert!(
        report_json.contains("package://unmapped_pkg/meshes/other.stl"),
        "{report_json}"
    );
    assert!(report_json.contains("../secret.stl"), "{report_json}");
    #[cfg(unix)]
    {
        assert!(
            report_json.contains("meshes/escape_link.stl"),
            "{report_json}"
        );
        assert!(
            report_json.contains("package://my_robot/meshes/pkg_escape.stl"),
            "{report_json}"
        );
    }
    let ir = read_cadir(&out_with_pkg);
    // Only the 1 legitimate package://my_robot/meshes/part.stl mesh was admitted!
    assert_eq!(ir.model.tessellations.len(), 1);
    assert_eq!(ir.model.colliders.len(), 1);
}

#[test]
fn multi_file_mjcf_cli_matches_single_file_and_refuses_symlink_escapes() {
    let outer = tempdir().expect("outer");
    let model_dir = outer.path().join("mjcf_model");
    fs::create_dir_all(model_dir.join("sub")).expect("sub");
    fs::create_dir_all(model_dir.join("assets")).expect("assets");

    let cube = ascii_stl_cube(0.2);
    fs::write(outer.path().join("outside.stl"), &cube).expect("outside stl");
    fs::write(
        outer.path().join("outside.xml"),
        "<mujocoinclude><worldbody><body name=\"escaped\"/></worldbody></mujocoinclude>",
    )
    .expect("outside xml");
    fs::write(model_dir.join("assets/body_mesh.stl"), &cube).expect("mesh");

    #[cfg(unix)]
    {
        use std::os::unix::fs::symlink;
        symlink(
            outer.path().join("outside.xml"),
            model_dir.join("link_escape.xml"),
        )
        .expect("symlink xml");
        symlink(
            outer.path().join("outside.stl"),
            model_dir.join("assets/link_escape.stl"),
        )
        .expect("symlink stl");
    }

    fs::write(
        model_dir.join("sub/part.xml"),
        r#"<mujocoinclude>
  <body name="arm" pos="0.3 0 0">
    <joint name="j1" type="hinge" axis="0 0 1" range="-1 1"/>
    <inertial pos="0 0 0" mass="2.0" diaginertia="0.02 0.02 0.02"/>
    <geom name="arm_mesh" type="mesh" mesh="body_mesh"/>
  </body>
</mujocoinclude>"#,
    )
    .expect("part xml");

    let main_xml = model_dir.join("scene.xml");
    fs::write(
        &main_xml,
        r#"<mujoco model="multi_cli">
  <compiler angle="radian" meshdir="assets"/>
  <include file="link_escape.xml"/>
  <asset>
    <mesh file="body_mesh.stl"/>
    <mesh name="esc" file="link_escape.stl"/>
  </asset>
  <worldbody>
    <include file="sub/part.xml"/>
  </worldbody>
</mujoco>"#,
    )
    .expect("scene xml");

    let out_cadir = outer.path().join("multi_cli.cadir.json");
    let run = cadmpeg()
        .arg("convert")
        .arg(&main_xml)
        .args(["--verbose", "-o"])
        .arg(&out_cadir)
        .output()
        .expect("run mjcf");
    let stderr = String::from_utf8_lossy(&run.stderr);
    assert!(run.status.success(), "{stderr}");
    assert!(stderr.contains("check: OK"), "{stderr}");
    assert!(stderr.contains("include.not-followed"), "{stderr}");
    assert!(stderr.contains("mesh.external-not-read"), "{stderr}");

    let ir = read_cadir(&out_cadir);
    assert_eq!(ir.model.occurrences.len(), 1);
    assert_eq!(ir.model.occurrences[0].name.as_deref(), Some("arm"));
    assert_eq!(ir.model.tessellations.len(), 1);
    assert_eq!(ir.model.colliders.len(), 1);
}
