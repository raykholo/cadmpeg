// SPDX-License-Identifier: Apache-2.0
use super::{frame, turned_frame};
use cadmpeg_core::json;

#[test]
fn deterministic_face_precedes_top_feature_id() {
    let stored = json!({"origin":{"x":0.0,"y":0.0,"z":0.01},
        "normal":{"x":0.0,"y":0.0,"z":1.0},"x":{"x":0.0,"y":1.0,"z":0.0}});
    let feature = json!({"plane":stored,"parameters":[{"parameterId":"sketchPlane",
        "queries":[{"featureId":"Top","deterministicIds":["support-face"]}]}]});
    let support = json!({"origin":{"x":0.0,"y":0.0,"z":10.0},
        "normal":{"x":0.0,"y":0.0,"z":1.0}});
    let result = frame(
        &feature,
        &|native| {
            assert_eq!(native, "support-face");
            Ok(support.clone())
        },
        &|_| Err("unresolved datum".into()),
    )
    .unwrap();
    assert_eq!(
        result,
        json!({"origin":{"x":0.0,"y":0.0,"z":10.0},
        "normal":{"x":0.0,"y":0.0,"z":1.0},"u_axis":{"x":0.0,"y":1.0,"z":0.0}})
    );
}

#[test]
fn dummy_plane_query_of_another_form_is_not_a_plane() {
    for query in [
        "query=dummyQuery(id+\"Front.planeOp\",EntityType.EDGE);",
        "query=dummyQuery(id+\"Front.wireOp\",EntityType.FACE);",
        "query=dummyQuery(id+\"\",EntityType.FACE);",
    ] {
        assert!(super::dummy_plane_operation(query).is_none(), "{query}");
    }
}

#[test]
fn a_frame_that_looks_into_the_material_turns_with_its_face() {
    let point = |[x, y, z]: [f64; 3]| json!({"x": x, "y": y, "z": z});
    let stored =
        |normal, x| json!({"origin": point([0.0; 3]), "normal": point(normal), "u_axis": point(x)});
    for (normal, x, back, turned) in [
        (
            [0.0, 1.0, 0.0],
            [-1.0, 0.0, 0.0],
            [0.0, -1.0, 0.0],
            [1.0, 0.0, 0.0],
        ),
        (
            [1.0, 0.0, 0.0],
            [0.0, 1.0, 0.0],
            [-1.0, 0.0, 0.0],
            [0.0, -1.0, 0.0],
        ),
        (
            [0.0, 0.0, 1.0],
            [1.0, 0.0, 0.0],
            [0.0, 0.0, -1.0],
            [1.0, 0.0, 0.0],
        ),
        (
            [0.6, 0.8, 0.0],
            [-0.8, 0.6, 0.0],
            [-0.6, -0.8, 0.0],
            [0.8, -0.6, 0.0],
        ),
    ] {
        let frame = stored(normal, x);
        for kept in [None, Some(normal)] {
            assert_eq!(
                turned_frame(frame.clone(), kept),
                Ok((frame.clone(), false))
            );
        }
        let (read, changed) = turned_frame(frame, Some(back)).unwrap();
        assert!(changed);
        for (key, expected) in [("normal", back), ("u_axis", turned)] {
            for (axis, expected) in ["x", "y", "z"].into_iter().zip(expected) {
                assert!((read[key][axis].as_f64().unwrap() - expected).abs() < 1e-12);
            }
        }
    }
    // A turned x axis and an inclined face prove no rotation.
    for (normal, x) in [
        ([0.0, 1.0, 0.0], [0.0, 0.0, 1.0]),
        ([0.0, 0.6, 0.8], [1.0, 0.0, 0.0]),
    ] {
        let back = normal.map(|part: f64| -part);
        assert!(turned_frame(stored(normal, x), Some(back))
            .unwrap_err()
            .contains("states no rotation"));
    }
}
