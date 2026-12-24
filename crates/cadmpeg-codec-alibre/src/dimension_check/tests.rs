// SPDX-License-Identifier: Apache-2.0

use super::describe;

const APART: &str = "the two feet lie the value of the parameter apart along the dimension axis";
const NOT_APART: &str =
    "the two feet do not lie the value of the parameter apart along the dimension axis";
const MIDDLE: &str = "the third point lies over the middle of the feet";
const NOT_MIDDLE: &str = "the third point does not lie over the middle of the feet";

/// The points of the depth `D1` of `box`: 10 mm along x.
const BOX: [[f64; 2]; 3] = [[0.0, 10.0], [10.0, 10.0], [5.0, 20.0]];

#[test]
fn the_points_of_a_depth_agree_with_its_value() {
    assert_eq!(
        describe(&BOX, Some([1.0, 0.0]), Some(10.0)),
        format!("{APART}, and {MIDDLE}")
    );
    assert_eq!(
        describe(&BOX, Some([-1.0, 0.0]), Some(10.0)),
        format!("{APART}, and {MIDDLE}")
    );
}

#[test]
fn another_value_axis_or_text_place_is_named() {
    assert_eq!(
        describe(&BOX, Some([1.0, 0.0]), Some(11.0)),
        format!("{NOT_APART}, and {MIDDLE}")
    );
    assert_eq!(
        describe(&BOX, Some([0.0, 1.0]), Some(10.0)),
        format!("{NOT_APART}, and {NOT_MIDDLE}")
    );
    let moved = [BOX[0], BOX[1], [7.0, 20.0]];
    assert_eq!(
        describe(&moved, Some([1.0, 0.0]), Some(10.0)),
        format!("{APART}, and {NOT_MIDDLE}")
    );
}

#[test]
fn what_is_not_read_is_not_compared() {
    assert!(describe(&BOX, None, Some(10.0)).starts_with("the dimension axis is not read"));
    assert!(describe(&BOX, Some([1.0, 0.0]), None).starts_with("the parameter is no length"));
}
