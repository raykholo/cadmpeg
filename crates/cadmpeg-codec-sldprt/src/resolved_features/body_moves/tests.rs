// SPDX-License-Identifier: Apache-2.0
use super::{body_moves, BodyMotion, BodyMove, IDENTITY};
use crate::layout::move_body_transform as layout;
use crate::records::{
    Feature, FeatureHistory, FeatureInputLane, FeatureInputName, FeatureSource, ObjectId,
};
use cadmpeg_core::decode::u64_from_index;
use cadmpeg_ir::math::Point3;
use std::collections::BTreeMap;

const MOVE: &str = "moMoveCopyBody_c";
const MATE: &str = "moMateCoincident";
/// The half turn about the x axis, by rows.
const HALF_TURN_X: [f64; 9] = [1.0, 0.0, 0.0, 0.0, -1.0, 0.0, 0.0, 0.0, -1.0];
/// A quarter turn about the z axis, by rows: the row vector (1, 0, 0) goes
/// to (0, 1, 0).
const QUARTER_TURN_Z: [f64; 9] = [0.0, 1.0, 0.0, -1.0, 0.0, 0.0, 0.0, 0.0, 1.0];

/// One transform block and the identifiers before it.
struct Block {
    ids: Vec<u32>,
    after_ids: u32,
    rotation: [f64; 9],
    no_rotation: u64,
    shift_m: [f64; 3],
    copy: [u32; 2],
}

impl Block {
    fn new(rotation: [f64; 9], shift_m: [f64; 3], copy: [u32; 2]) -> Self {
        Self {
            ids: vec![17, 23],
            after_ids: u32::MAX,
            rotation,
            no_rotation: u64::from(rotation == IDENTITY),
            shift_m,
            copy,
        }
    }

    fn bytes(&self) -> Vec<u8> {
        let mut bytes = vec![0; 8];
        bytes.extend(
            u32::try_from(self.ids.len())
                .expect("test count fits u32")
                .to_le_bytes(),
        );
        for id in self.ids.iter().chain([&self.after_ids, &5, &9]) {
            bytes.extend(id.to_le_bytes());
        }
        let start = bytes.len();
        bytes.resize(start + layout::LEN, 0);
        let mut put = |offset: usize, value: &[u8]| {
            bytes[start + offset..start + offset + value.len()].copy_from_slice(value);
        };
        for (index, value) in self.rotation.iter().enumerate() {
            put(layout::ROTATION + index * 8, &value.to_le_bytes());
        }
        put(layout::NO_ROTATION, &self.no_rotation.to_le_bytes());
        for (index, value) in self.shift_m.iter().enumerate() {
            put(layout::SHIFT + index * 8, &value.to_le_bytes());
        }
        put(layout::SCALE, &1.0f64.to_le_bytes());
        for (index, value) in [0.7f64, -0.8, 0.9].iter().enumerate() {
            put(120 + index * 8, &value.to_le_bytes());
        }
        put(layout::COPY, &self.copy[0].to_le_bytes());
        put(layout::COPY_COUNT, &self.copy[1].to_le_bytes());
        bytes
    }
}

/// A history and a lane whose named objects each hold the given blocks.
fn part(objects: &[(&str, &[Block])]) -> (Vec<FeatureHistory>, FeatureInputLane) {
    let mut payload = vec![0xa5; 16];
    let mut names = Vec::new();
    let mut features = Vec::new();
    for (index, (class, blocks)) in objects.iter().enumerate() {
        let ordinal = u32::try_from(index).expect("test index fits u32");
        let name = format!("Object {index}");
        names.push(FeatureInputName {
            id: format!("name-{index}"),
            parent: "lane".into(),
            ordinal,
            offset: u64_from_index(payload.len()),
            value: name.clone(),
            object_id: ObjectId::from_value(ordinal + 1),
        });
        payload.extend([0xa5; 40]);
        for block in *blocks {
            payload.extend(block.bytes());
            payload.extend([0xa5; 40]);
        }
        features.push(Feature {
            id: format!("feature-{index}"),
            parent: "history".into(),
            xml_tag: "Feature".into(),
            tree_parent: None,
            source_id: FeatureSource::from_value(ordinal + 1),
            ordinal,
            name,
            kind: String::new(),
            input_class: Some((*class).into()),
            suppressed: false,
            parameters: BTreeMap::new(),
            dimension_properties: BTreeMap::new(),
            properties: BTreeMap::new(),
            text: None,
            content: Vec::new(),
        });
    }
    let history = FeatureHistory {
        id: "history".into(),
        part_name: None,
        properties: BTreeMap::new(),
        content: Vec::new(),
        configurations: Vec::new(),
        features,
    };
    let lane = FeatureInputLane {
        id: "lane".into(),
        configuration: None,
        native_payload: payload.into(),
        classes: Vec::new(),
        names,
        scalars: Vec::new(),
        relation_bindings: Vec::new(),
        relation_instances: Vec::new(),
        body_selections: Vec::new(),
        edge_selections: Vec::new(),
        surface_selections: Vec::new(),
        generated_surface_identities: Vec::new(),
        references: Vec::new(),
        sketch_entities: Vec::new(),
    };
    (vec![history], lane)
}

fn read(objects: &[(&str, &[Block])]) -> BTreeMap<String, BodyMove> {
    let (histories, lane) = part(objects);
    body_moves(&histories, &[lane])
}

/// Where `placed` takes `point`, in millimetres.
fn moved(placed: &BodyMove, point: [f64; 3]) -> [f64; 3] {
    match placed.motion.expect("a stated motion") {
        BodyMotion::Shift(delta) => std::array::from_fn(|axis| point[axis] + delta[axis].get()),
        BodyMotion::Rigid(transform) => {
            let moved = transform
                .apply_point(Point3::new(point[0], point[1], point[2]))
                .expect("a finite point")
                .get();
            [moved.x, moved.y, moved.z]
        }
    }
}

fn assert_near(actual: [f64; 3], expected: [f64; 3]) {
    assert!(
        actual
            .iter()
            .zip(expected)
            .all(|(a, b)| (a - b).abs() < 1e-9),
        "{actual:?} is not {expected:?}"
    );
}

#[test]
fn a_shift_is_the_vector_before_the_scale() {
    let found = read(&[(MOVE, &[Block::new(IDENTITY, [0.01, -0.02, 0.03], [0, 1])])]);
    let placed = found["feature-0"];
    assert!(matches!(placed.motion, Some(BodyMotion::Shift(_))));
    assert_near(moved(&placed, [1.0, 2.0, 3.0]), [11.0, -18.0, 33.0]);
    assert_eq!((placed.mated, placed.copies), (false, None));
}

#[test]
fn a_rotation_about_an_offset_centre_keeps_that_centre() {
    // The centre p = (10, 0, 0) mm: c = p - p R = (10, -10, 0) mm.
    let found = read(&[(
        MOVE,
        &[Block::new(QUARTER_TURN_Z, [0.01, -0.01, 0.0], [0, 1])],
    )]);
    let placed = found["feature-0"];
    assert_near(moved(&placed, [10.0, 0.0, 4.0]), [10.0, 0.0, 4.0]);
    assert_near(moved(&placed, [11.0, 0.0, 0.0]), [10.0, 1.0, 0.0]);
}

#[test]
fn a_copy_in_place_states_a_zero_shift_and_its_count() {
    let mut block = Block::new(IDENTITY, [0.0; 3], [1, 1]);
    block.after_ids = 196;
    let placed = read(&[(MOVE, &[block])])["feature-0"];
    assert_near(moved(&placed, [1.0, 2.0, 3.0]), [1.0, 2.0, 3.0]);
    assert_eq!(placed.copies, Some(1));
}

#[test]
fn each_instance_binds_to_its_own_step() {
    let found = read(&[
        (MOVE, &[Block::new(IDENTITY, [0.001, 0.0, 0.0], [0, 1])]),
        ("moFillet_c", &[]),
        (MOVE, &[Block::new(HALF_TURN_X, [0.0, 0.0, 0.002], [1, 1])]),
    ]);
    assert_near(moved(&found["feature-0"], [0.0, 1.0, 0.0]), [1.0, 1.0, 0.0]);
    assert_near(
        moved(&found["feature-2"], [0.0, 1.0, 0.0]),
        [0.0, -1.0, 2.0],
    );
    assert_eq!(found.len(), 2);
}

#[test]
fn a_matrix_that_is_not_a_rotation_states_nothing() {
    let mut scaled = QUARTER_TURN_Z;
    scaled[1] = 1.001;
    let mut mirrored = IDENTITY;
    mirrored[8] = -1.0;
    for rotation in [scaled, mirrored] {
        assert!(read(&[(MOVE, &[Block::new(rotation, [0.0; 3], [0, 1])])]).is_empty());
    }
    let mut unflagged = Block::new(IDENTITY, [0.01, 0.0, 0.0], [0, 1]);
    unflagged.no_rotation = 0;
    assert!(read(&[(MOVE, &[unflagged])]).is_empty());
}

#[test]
fn two_blocks_or_none_state_nothing() {
    let block = || Block::new(IDENTITY, [0.01, 0.0, 0.0], [0, 1]);
    assert!(read(&[(MOVE, &[block(), block()])]).is_empty());
    assert!(read(&[(MOVE, &[])]).is_empty());
}

#[test]
fn a_step_does_not_take_the_block_of_a_neighbour() {
    let found = read(&[
        (MOVE, &[]),
        (
            "moMoveFace_c",
            &[Block::new(IDENTITY, [0.01, 0.0, 0.0], [0, 1])],
        ),
    ]);
    assert!(found.is_empty());
}

#[test]
fn lanes_that_disagree_state_nothing() {
    let (histories, first) = part(&[(MOVE, &[Block::new(IDENTITY, [0.01, 0.0, 0.0], [0, 1])])]);
    let (_, second) = part(&[(MOVE, &[Block::new(IDENTITY, [0.02, 0.0, 0.0], [0, 1])])]);
    assert_eq!(
        body_moves(&histories, &[first.clone(), first.clone()]).len(),
        1
    );
    assert!(body_moves(&histories, &[first, second]).is_empty());
}

#[test]
fn mates_that_store_no_placement_leave_the_motion_unread() {
    let still = || Block::new(IDENTITY, [0.0; 3], [0, 1]);
    let mated = read(&[(MOVE, &[]), (MATE, &[still()])])["feature-0"];
    assert_eq!((mated.motion, mated.mated), (None, true));
    let free = read(&[(MOVE, &[still()])])["feature-0"];
    assert_near(moved(&free, [1.0, 2.0, 3.0]), [1.0, 2.0, 3.0]);
}

#[test]
fn mates_that_store_a_placement_state_it() {
    let placed = read(&[
        (MOVE, &[]),
        (MATE, &[]),
        (MATE, &[Block::new(HALF_TURN_X, [0.0, 0.0, 0.002], [0, 1])]),
    ])["feature-0"];
    assert!(placed.mated);
    assert_near(moved(&placed, [0.0, 1.0, 0.0]), [0.0, -1.0, 2.0]);
}

#[test]
fn bends_before_the_data_object_belong_to_the_step() {
    let placed = read(&[
        (MOVE, &[]),
        (
            "moOneBend_c",
            &[Block::new(IDENTITY, [0.0, 0.004, 0.0], [1, 1])],
        ),
    ])["feature-0"];
    assert!(!placed.mated);
    assert_near(moved(&placed, [0.0; 3]), [0.0, 4.0, 0.0]);
}
