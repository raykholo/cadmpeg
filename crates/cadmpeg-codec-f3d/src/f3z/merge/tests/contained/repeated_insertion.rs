// SPDX-License-Identifier: Apache-2.0
//! An external occurrence that a contained path moves in its own design and
//! that a path of the placing design names itself.

use cadmpeg_ir::ids::{OccurrenceId, ProductDefinitionId};
use cadmpeg_ir::products::{ProductDefinition, Storage};
use cadmpeg_ir::transform::Transform;

use super::super::super::{
    place_contained_poses_in_members_cached, place_member_boundary_poses_cached, ContainedPass,
    InstanceScopes, PoseScope,
};
use super::{
    inline_local, local_carrier, nested_retained, occurrence, reference, retained, translation,
    PLACEMENT,
};
use crate::loss::F3dLossCode;
use crate::records::xref::XrefContainedPose;
use crate::xref::XrefTable;

const INSERTION: &str = "f3d:holder-0@xref:reference#0-occurrence-0";
const BODY: &str = "f3d:holder-0@Design/BulkStream.dat:design-component-occurrence#1918";
const PART: &str = "f3d:holder-0/xref/part@Design/BulkStream.dat:design-component-occurrence#496";

/// `pose` with this design's placement written with its type.
fn with_inline_placement(mut pose: XrefContainedPose) -> XrefContainedPose {
    let mut bytes = pose.frame_bytes.to_vec();
    let mut at = 24;
    for _ in 0..2 {
        crate::bytes::take_reference(&bytes, &mut at).unwrap();
        at += 4;
    }
    bytes.splice(at..at + 11, inline_local(8506, PLACEMENT));
    pose.frame_bytes = bytes.into();
    pose
}

/// A quarter turn about z, then a move in centimetres.
fn turned(x: f64, y: f64, z: f64) -> [[f64; 4]; 4] {
    [
        [0.0, -1.0, 0.0, x],
        [1.0, 0.0, 0.0, y],
        [0.0, 0.0, 1.0, z],
        [0.0, 0.0, 0.0, 1.0],
    ]
}

fn millimetres(rows: [[f64; 4]; 4]) -> Transform {
    Transform::affine([0, 1, 2].map(|row| {
        let [a, b, c, d] = rows[row];
        [a, b, c, d * 10.0]
    }))
    .unwrap()
}

fn assert_same(left: Transform, right: Transform) {
    for (left, right) in left
        .rows()
        .iter()
        .flatten()
        .zip(right.rows().iter().flatten())
    {
        assert!((left - right).abs() < 1e-9, "{left} is not {right}");
    }
}

/// A holder design placed at x = 0 and x = 100 mm. It stores its insertion of
/// a nested design at `turned(1, 0, 0)`, and its component path puts the
/// nested part, which its own design stores at x = 7 mm, at `turned(3, 4, 5)`.
/// The placing design's paths put the holder's body at the holder's placement
/// and the insertion at `insertion` in the holder's frame. Returns for each
/// holder the local placements of the insertion and the part, and the losses.
fn placed(
    insertion: [[f64; 4]; 4],
) -> (Vec<[Transform; 2]>, Vec<cadmpeg_ir::report::loss::LossKind>) {
    let definition = |id: &str| {
        ProductDefinition::new(ProductDefinitionId::mint(id).unwrap(), Storage::Embedded)
    };
    let mut root = definition("f3d:model:component#root");
    let mut holder = definition("f3d:holder-0@model:component#root");
    let body = definition("f3d:holder-0@model:component#body");
    let mut nested = definition("f3d:holder-0/xref/part@model:component#root");
    let part = definition("f3d:holder-0/xref/part@model:component#leaf");
    let mut inner = reference(vec![retained(4237, 496, &[], turned(3.0, 4.0, 5.0))]);
    inner.id = INSERTION.to_owned();
    inner.transform = Some(turned(1.0, 0.0, 0.0).try_into().unwrap());
    inner
        .placement_source
        .as_mut()
        .unwrap()
        .carrier_record_index = 4224;

    let mut ir = cadmpeg_ir::CadIr::empty();
    let mut scopes = InstanceScopes::new();
    let mut members = Vec::new();
    let mut outer = Vec::new();
    for (instance, x) in [0.0, 100.0].into_iter().enumerate() {
        let scope = format!("f3d:holder-{instance}");
        let native = format!("f3d:xref:reference#0-occurrence-{instance}");
        let mut add = |id: String, native: &str, transform, prototype: &ProductDefinition| {
            let mut placed = occurrence(&id, Some(native), 0.0);
            placed.transform = Some(transform);
            placed.prototype = prototype.id.clone();
            ir.model.occurrences.push(placed);
            OccurrenceId::mint(id).unwrap()
        };
        let boundary = add(
            format!("f3d:model:occurrence#xref-0-{instance}"),
            &native,
            millimetres(translation(x / 10.0, 0.0, 0.0)),
            &holder,
        );
        scopes.insert(boundary.clone(), scope.clone());
        root.occurrences.push(boundary.clone());
        holder.occurrences.push(add(
            format!("{scope}@model:occurrence#body"),
            BODY,
            Transform::identity(),
            &body,
        ));
        let inserted = add(
            format!("{scope}@model:occurrence#insertion"),
            INSERTION,
            millimetres(turned(1.0, 0.0, 0.0)),
            &nested,
        );
        scopes.insert(inserted.clone(), format!("{scope}/xref/part"));
        holder.occurrences.push(inserted);
        nested.occurrences.push(add(
            format!("{scope}/xref/part@model:occurrence#leaf"),
            PART,
            millimetres(translation(0.7, 0.0, 0.0)),
            &part,
        ));
        members.push((
            boundary,
            XrefTable {
                references: vec![inner.clone()],
                ..Default::default()
            },
        ));
        let mut world = insertion;
        world[0][3] += x / 10.0;
        let mut placing = reference(vec![
            with_inline_placement(retained(15728, 1918, &[], translation(x / 10.0, 0.0, 0.0))),
            nested_retained(15752, 4224, world),
        ]);
        placing.id = native;
        outer.push(placing);
    }
    ir.model.product_definitions = vec![root, holder, body, nested, part];
    crate::test_support::native_fixture::update_f3d_native(&mut ir, |native| {
        native.design_component_occurrences =
            vec![local_carrier(BODY, 1918), local_carrier(PART, 496)];
        native.xref_references = outer.iter().cloned().chain([inner]).collect();
    });

    let ctx = cadmpeg_core::decode::test_support::service_decode_context();
    let mut losses = Vec::new();
    let mut protected = std::collections::BTreeSet::new();
    let mut cached = None;
    place_member_boundary_poses_cached(
        &ctx,
        &mut ir,
        &members,
        &mut losses,
        &mut protected,
        PoseScope {
            pass: ContainedPass::Ordered,
            boundary: None,
            instance_scopes: &scopes,
        },
        &mut cached,
    )
    .unwrap();
    let table = XrefTable {
        references: outer,
        ..Default::default()
    };
    for pass in [ContainedPass::Ordered, ContainedPass::Nested] {
        place_contained_poses_in_members_cached(
            &ctx,
            &mut ir,
            &table,
            &mut losses,
            &mut protected,
            PoseScope {
                pass,
                boundary: None,
                instance_scopes: &scopes,
            },
            &mut cached,
        )
        .unwrap();
    }
    let at = |id: String| {
        ir.model
            .occurrences
            .iter()
            .find(|occurrence| occurrence.id.as_str() == id)
            .unwrap()
            .transform
            .unwrap()
    };
    let locals = (0..2)
        .map(|instance| {
            [
                at(format!("f3d:holder-{instance}@model:occurrence#insertion")),
                at(format!(
                    "f3d:holder-{instance}/xref/part@model:occurrence#leaf"
                )),
            ]
        })
        .collect();
    (locals, losses.into_iter().map(|loss| loss.code).collect())
}

/// Both designs' paths hold when the placing design repeats the insertion's
/// stored placement: the insertion stands there, and the part stands where
/// the holder's path puts it.
#[test]
fn a_path_that_repeats_the_stored_insertion_keeps_the_contained_part_at_its_pose() {
    let (holders, losses) = placed(turned(1.0, 0.0, 0.0));
    for [insertion, part] in holders {
        assert_same(insertion, millimetres(turned(1.0, 0.0, 0.0)));
        assert_same(
            insertion.compose(part).unwrap(),
            millimetres(turned(3.0, 4.0, 5.0)),
        );
    }
    assert!(!losses.contains(&F3dLossCode::XrefContainedPoseNative.kind()));
}

/// A path of the placing design that puts the insertion elsewhere moves the
/// insertion with its contents, and the part keeps its place inside.
#[test]
fn a_path_that_moves_the_insertion_carries_the_contained_part_along() {
    let (holders, _) = placed(turned(2.0, 0.0, 0.0));
    for [insertion, part] in holders {
        assert_same(insertion, millimetres(turned(2.0, 0.0, 0.0)));
        assert_same(part, millimetres(translation(0.7, 0.0, 0.0)));
    }
}
