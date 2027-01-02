// SPDX-License-Identifier: Apache-2.0
//! Clean-room unit tests for URDF external STL meshes, `package://` URIs,
//! scaling/origin transforms, and path-escape refusals.

use std::collections::BTreeMap;
use std::f64::consts::FRAC_PI_2;

use cadmpeg_check::validate::validate_neutral;
use cadmpeg_core::decode::{
    Companion, CompanionError, Companions, DecodeArena, DecodeContext, DecodePolicy,
};
use cadmpeg_ir::appearance::AppearanceTarget;
use cadmpeg_ir::codec::write::{EncodeInput, Encoder};
use cadmpeg_ir::codec::{Codec, ContentDigest, DecodeResult};
use cadmpeg_ir::physics::ColliderShape;
use cadmpeg_ir::report::strictness::Strictness;
use cadmpeg_ir::report::Severity;
use cadmpeg_ir::tessellation::{Meshed, TessellationMesh};
use cadmpeg_test_support::assembly::two_cubes;
use cadmpeg_test_support::decode::with_companions;

use crate::UrdfCodec;

#[derive(Debug, Default)]
struct MemCompanions {
    files: BTreeMap<String, Vec<u8>>,
    packages: BTreeMap<String, BTreeMap<String, Vec<u8>>>,
}

impl MemCompanions {
    fn insert(&mut self, path: impl Into<String>, bytes: Vec<u8>) {
        self.files.insert(path.into(), bytes);
    }

    fn insert_package(&mut self, pkg: impl Into<String>, rel: impl Into<String>, bytes: Vec<u8>) {
        self.packages
            .entry(pkg.into())
            .or_default()
            .insert(rel.into(), bytes);
    }
}

impl Companions for MemCompanions {
    fn open(
        &self,
        _anchor: Option<&str>,
        path: &str,
        max_bytes: u64,
    ) -> Result<Companion, CompanionError> {
        let bytes = if let Some(rest) = path.strip_prefix("package://") {
            let Some((pkg, rel)) = rest.split_once('/') else {
                return Err(CompanionError::Unread("invalid package URI".to_owned()));
            };
            let Some(table) = self.packages.get(pkg) else {
                return Err(CompanionError::Unread(format!(
                    "no package folder was given for ROS package `{pkg}`"
                )));
            };
            table.get(rel).ok_or(CompanionError::NotFound)?
        } else {
            let clean = path.strip_prefix("./").unwrap_or(path);
            self.files.get(clean).ok_or(CompanionError::NotFound)?
        };
        if cadmpeg_core::decode::u64_from_index(bytes.len()) > max_bytes {
            return Err(CompanionError::Unread(format!(
                "exceeds the remaining input budget of {max_bytes} bytes"
            )));
        }
        Ok(Companion {
            id: path.to_owned(),
            bytes: bytes.clone(),
        })
    }
}

fn binary_stl_from_triangles(header: &[u8], tris: &[[[f32; 3]; 3]]) -> Vec<u8> {
    let mut out = vec![0_u8; 80];
    let n = header.len().min(80);
    out[..n].copy_from_slice(&header[..n]);
    out.extend(u32::try_from(tris.len()).unwrap().to_le_bytes());
    for tri in tris {
        // Normal (zero is legal in binary STL readers).
        out.extend([0_u8; 12]);
        for v in tri {
            for c in v {
                out.extend(c.to_le_bytes());
            }
        }
        out.extend([0_u8; 2]);
    }
    out
}

fn unit_tetra_triangles() -> [[[f32; 3]; 3]; 4] {
    let p0 = [0.0_f32, 0.0, 0.0];
    let p1 = [0.1_f32, 0.0, 0.0];
    let p2 = [0.0_f32, 0.1, 0.0];
    let p3 = [0.0_f32, 0.0, 0.1];
    [[p0, p2, p1], [p0, p1, p3], [p1, p2, p3], [p0, p3, p2]]
}

fn ascii_stl_tetra() -> Vec<u8> {
    b"solid tetra\r\n\
      facet normal 0 0 -1\r\n\
        outer loop\r\n\
          vertex 0 0 0\r\n\
          vertex 0 0.1 0\r\n\
          vertex 0.1 0 0\r\n\
        endloop\r\n\
      endfacet\r\n\
      FACET NORMAL 0 -1 0\r\n\
        OUTER LOOP\r\n\
          VERTEX 0 0 0\r\n\
          VERTEX 0.1 0 0\r\n\
          VERTEX 0 0 0.1\r\n\
        ENDLOOP\r\n\
      ENDFACET\r\n\
      facet normal 1 1 1\r\n\
        outer loop\r\n\
          vertex 0.1 0 0\r\n\
          vertex 0 0.1 0\r\n\
          vertex 0 0 0.1\r\n\
        endloop\r\n\
      endfacet\r\n\
      facet normal -1 0 0\r\n\
        outer loop\r\n\
          vertex 0 0 0\r\n\
          vertex 0 0 0.1\r\n\
          vertex 0 0.1 0\r\n\
        endloop\r\n\
      endfacet\r\n\
    endsolid tetra\r\n"
        .to_vec()
}

fn assert_clean_check(decoded: &DecodeResult) {
    let report = validate_neutral(decoded.ir()).expect("validate_neutral");
    let bad: Vec<_> = report
        .findings
        .iter()
        .filter(|f| matches!(f.severity, Severity::Error | Severity::Warning))
        .collect();
    assert!(bad.is_empty(), "check findings: {bad:#?}");
}

fn mesh_bbox_mm(decoded: &DecodeResult, index: usize) -> ([f64; 3], [f64; 3]) {
    let tess = &decoded.ir().model.tessellations[index];
    let TessellationMesh::List { vertices, .. } = tess.mesh() else {
        panic!("expected list mesh");
    };
    let mut min = [f64::INFINITY; 3];
    let mut max = [f64::NEG_INFINITY; 3];
    for v in vertices {
        let p = v.get();
        let arr = [p.x, p.y, p.z];
        for i in 0..3 {
            min[i] = min[i].min(arr[i]);
            max[i] = max[i].max(arr[i]);
        }
    }
    (min, max)
}

#[test]
fn reads_binary_ascii_and_package_stl_with_scale_and_origin() {
    let mut files = MemCompanions::default();
    // Binary STL whose 80-byte header intentionally starts with "solid " to test disambiguation.
    let bin_stl =
        binary_stl_from_triangles(b"solid binary_exported_header", &unit_tetra_triangles());
    files.insert("meshes/base.stl", bin_stl.clone());
    files.insert_package("my_pkg", "meshes/arm.STL", ascii_stl_tetra());
    files.insert("meshes/col_only.stl", bin_stl);

    let xml = format!(
        r#"<?xml version="1.0"?>
<robot name="mesh_bot">
  <material name="blue"><color rgba="0.1 0.2 0.9 1.0"/></material>
  <link name="base">
    <visual>
      <origin xyz="0.5 0 0" rpy="0 0 {FRAC_PI_2}"/>
      <geometry>
        <mesh filename="meshes/base.stl" scale="2 3 4"/>
      </geometry>
      <material name="blue"/>
    </visual>
    <collision>
      <origin xyz="0.5 0 0" rpy="0 0 {FRAC_PI_2}"/>
      <geometry>
        <mesh filename="./meshes/base.stl" scale="2 3 4"/>
      </geometry>
    </collision>
  </link>
  <link name="arm">
    <visual>
      <geometry>
        <mesh filename="package://my_pkg/meshes/arm.STL" scale="-1 1 1"/>
      </geometry>
    </visual>
    <collision>
      <geometry>
        <mesh filename="file://meshes/col_only.stl"/>
      </geometry>
    </collision>
  </link>
  <joint name="j1" type="fixed">
    <parent link="base"/>
    <child link="arm"/>
    <origin xyz="0 0 0.2"/>
  </joint>
</robot>"#
    );

    let decoded = with_companions(&UrdfCodec, xml.as_bytes(), &files).expect("decode");
    assert!(
        decoded.report().losses.is_empty(),
        "unexpected losses: {:#?}",
        decoded.report().losses
    );
    assert!(decoded.report().geometry_transferred());
    assert_clean_check(&decoded);

    let ir = decoded.ir();
    // base shares 1 tessellation for visual+collision; arm has 1 visual + 1 distinct collision.
    assert_eq!(ir.model.tessellations.len(), 3);
    assert_eq!(ir.model.colliders.len(), 2);
    assert!(ir
        .model
        .colliders
        .iter()
        .all(|c| c.shape == ColliderShape::ConvexHull && c.enabled));

    // Base mesh: local (0..0.1) * scale(2,3,4) = (0..0.2, 0..0.3, 0..0.4),
    // rotated +90 deg about Z -> (-0.3..0, 0..0.2, 0..0.4), translated +0.5 X ->
    // X in [200, 500] mm, Y in [0, 200] mm, Z in [0, 400] mm.
    let (bmin, bmax) = mesh_bbox_mm(&decoded, 0);
    assert!((bmin[0] - 200.0).abs() < 1e-3, "bmin={bmin:?}");
    assert!((bmax[0] - 500.0).abs() < 1e-3, "bmax={bmax:?}");
    assert!((bmin[1] - 0.0).abs() < 1e-3, "bmin={bmin:?}");
    assert!((bmax[1] - 200.0).abs() < 1e-3, "bmax={bmax:?}");
    assert!((bmin[2] - 0.0).abs() < 1e-3, "bmin={bmin:?}");
    assert!((bmax[2] - 400.0).abs() < 1e-3, "bmax={bmax:?}");

    // Visual material binding on base mesh.
    assert_eq!(ir.model.appearance_bindings.len(), 1);
    assert!(matches!(
        ir.model.appearance_bindings[0].target.entity,
        AppearanceTarget::Tessellation(_)
    ));

    // Arm visual mesh mirrored along X: X in [-100, 0] mm.
    let (amin, amax) = mesh_bbox_mm(&decoded, 1);
    assert!((amin[0] - (-100.0)).abs() < 1e-3, "amin={amin:?}");
    assert!((amax[0] - 0.0).abs() < 1e-3, "amax={amax:?}");

    // Distinct collision-only mesh on arm is hidden.
    assert!(matches!(
        ir.model.tessellations[2].of,
        Meshed::Definition {
            visible: Some(false),
            ..
        }
    ));
}

#[test]
fn round_trips_writer_urdf_with_companion_stls_cleanly() {
    let ir = two_cubes();
    let plan = Encoder::plan(&UrdfCodec, EncodeInput::new(&ir, None)).expect("plan");
    let mut model_bytes = Vec::new();
    let mut companions = MemCompanions::default();
    plan.write_each(|output, bytes| {
        match &output.name {
            None => model_bytes = bytes.to_vec(),
            Some(name) => companions.insert(name.as_str(), bytes.to_vec()),
        }
        Ok(())
    })
    .expect("write");

    let decoded = with_companions(&UrdfCodec, &model_bytes, &companions).expect("decode");
    assert!(
        decoded.report().losses.is_empty(),
        "unexpected losses: {:#?}",
        decoded.report().losses
    );
    assert!(decoded.report().geometry_transferred());
    assert_clean_check(&decoded);
    assert_eq!(decoded.ir().model.tessellations.len(), 2);
    assert_eq!(decoded.ir().model.colliders.len(), 2);
}

#[test]
fn refuses_path_escapes_missing_packages_and_corrupt_stls_while_keeping_valid_geometry() {
    let mut files = MemCompanions::default();
    files.insert("meshes/good.stl", ascii_stl_tetra());
    files.insert("meshes/trunc_bin.stl", vec![0_u8; 90]);
    files.insert(
        "meshes/trunc_ascii.stl",
        b"solid oops\nfacet normal 0 0 1\n".to_vec(),
    );
    let mut nan_stl = binary_stl_from_triangles(b"nan", &unit_tetra_triangles());
    nan_stl[96..100].copy_from_slice(&f32::NAN.to_le_bytes());
    files.insert("meshes/nan.stl", nan_stl);
    files.insert("meshes/empty.stl", binary_stl_from_triangles(b"empty", &[]));

    let xml = br#"<robot name="adversarial">
      <link name="base">
        <visual><geometry><mesh filename="../outside.stl"/></geometry></visual>
        <visual><geometry><mesh filename="/etc/passwd"/></geometry></visual>
        <visual><geometry><mesh filename="C:\outside.stl"/></geometry></visual>
        <visual><geometry><mesh filename="file:///etc/passwd"/></geometry></visual>
        <visual><geometry><mesh filename="package://pkg/../../outside.stl"/></geometry></visual>
        <visual><geometry><mesh filename="package://unmapped/meshes/a.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/%2e%2e/%2e%2e/outside.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/model.dae"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/absent.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/trunc_bin.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/trunc_ascii.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/nan.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/empty.stl"/></geometry></visual>
        <visual><geometry><mesh filename="meshes/good.stl"/></geometry></visual>
      </link>
    </robot>"#;

    let decoded = with_companions(&UrdfCodec, xml, &files).expect("decode with losses");
    assert_clean_check(&decoded);
    // The one valid STL must still be decoded!
    assert_eq!(decoded.ir().model.tessellations.len(), 1);

    let mesh_losses: Vec<&str> = decoded
        .report()
        .losses
        .iter()
        .filter(|l| l.code.local_code() == "mesh.external-not-read")
        .map(|l| l.message.as_str())
        .collect();
    assert_eq!(mesh_losses.len(), 13, "{mesh_losses:#?}");
    for expected in [
        "../outside.stl",
        "/etc/passwd",
        "C:\\outside.stl",
        "file:///etc/passwd",
        "package://pkg/../../outside.stl",
        "package://unmapped/meshes/a.stl",
        "meshes/model.dae",
        "meshes/absent.stl",
        "meshes/trunc_bin.stl",
        "meshes/trunc_ascii.stl",
        "meshes/nan.stl",
        "meshes/empty.stl",
    ] {
        assert!(
            mesh_losses.iter().any(|m| m.contains(expected)),
            "expected loss naming {expected:?} in {mesh_losses:#?}"
        );
    }
}

#[test]
fn reports_oversized_stl_against_input_budget_and_keeps_rest_of_model() {
    let mut files = MemCompanions::default();
    let big = binary_stl_from_triangles(b"big", &unit_tetra_triangles());
    assert!(big.len() > 200);
    files.insert("meshes/big.stl", big);

    let xml = br#"<robot name="budget">
      <link name="base">
        <visual><geometry><mesh filename="meshes/big.stl"/></geometry></visual>
        <visual><geometry><box size="0.1 0.1 0.1"/></geometry></visual>
      </link>
    </robot>"#;

    let mut policy = DecodePolicy::default();
    policy.limits.max_input_bytes = u64::try_from(xml.len() + 100).unwrap();
    let arena = DecodeArena::new();
    let (ctx, view) = DecodeContext::from_root_bytes(xml, &arena, &policy).expect("ctx");
    let ctx = ctx.with_companions(&files);
    let decoded = UrdfCodec
        .decode_with_context(&ctx, view, &Strictness::default(), ContentDigest::Record)
        .expect("decode completes");
    ctx.finish_session().expect("session finishes");

    // Box visual survived, oversized STL reported cleanly.
    assert_eq!(decoded.ir().model.tessellations.len(), 1);
    assert!(decoded.report().losses.iter().any(|l| {
        l.code.local_code() == "mesh.external-not-read" && l.message.contains("meshes/big.stl")
    }));
}
