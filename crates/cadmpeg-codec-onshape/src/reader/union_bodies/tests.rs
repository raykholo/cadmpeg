// SPDX-License-Identifier: Apache-2.0
#![allow(clippy::indexing_slicing)]
use super::*;

/// A stored state of bodies with the faces that `bodies` lists.
fn state(bodies: &[(&str, &[&str])]) -> Value {
    let bodies: Vec<Value> = bodies
        .iter()
        .map(|(id, faces)| {
            let faces: Vec<Value> = faces.iter().map(|face| json!({ "id": face })).collect();
            json!({"id": id, "faces": faces})
        })
        .collect();
    json!({ "bodies": bodies })
}

fn union(tools: &[&[&str]], more: &[(&str, Value)]) -> Value {
    let queries: Vec<Value> = tools
        .iter()
        .map(|ids| json!({"queryString": "query=made;", "deterministicIds": ids}))
        .collect();
    let mut parameters = vec![json!({"parameterId": "tools", "queries": queries})];
    for (key, value) in more {
        parameters.push(json!({"parameterId": key, "value": value}));
    }
    json!({"featureType": "booleanBodies", "featureId": "Union", "suppressed": false,
        "parameters": parameters})
}

const BEFORE: &[(&str, &[&str])] = &[
    ("aside", &["a"]),
    ("lid", &["b", "c"]),
    ("plate", &["d"]),
    ("rib", &["e"]),
];

fn read(feature: &Value, after: Option<&[(&str, &[&str])]>, last: bool) -> Option<Named> {
    let mut members = BTreeMap::from([("s/bodydetails/4.json".to_owned(), state(BEFORE))]);
    if let Some(after) = after {
        members.insert("s/bodydetails/5.json".to_owned(), state(after));
    }
    tools(&members, "s", feature, 4, last)
}

fn named(rows: &[(usize, &[&str])]) -> Named {
    rows.iter()
        .map(|(at, ids)| (*at, ids.iter().map(|id| (*id).to_owned()).collect()))
        .collect()
}

#[test]
fn the_bodies_that_a_union_changes_are_its_tools() {
    let after: &[(&str, &[&str])] = &[("aside", &["a"]), ("plate", &["b", "d", "f"])];
    // The body that stays comes first.
    assert_eq!(
        read(&union(&[&[], &[], &[]], &[]), Some(after), false),
        Some(named(&[(0, &["plate"]), (1, &["lid"]), (2, &["rib"])]))
    );
    // One query can select several bodies.
    assert_eq!(
        read(&union(&[&[], &[]], &[]), Some(after), false),
        Some(named(&[(0, &["plate"]), (1, &["lid", "rib"])]))
    );
    assert_eq!(
        read(&union(&[&["lid"], &[]], &[]), Some(after), false),
        Some(named(&[(1, &["plate", "rib"])]))
    );
    // A stored id of an unchanged body, more queries than bodies, and ids in every query.
    let refused: [&[&[&str]]; 3] = [
        &[&["aside"], &[]],
        &[&[], &[], &[], &[]],
        &[&["lid"], &["plate", "rib"]],
    ];
    for tools in refused {
        assert_eq!(
            read(&union(tools, &[]), Some(after), false),
            None,
            "{tools:?}"
        );
    }
    // Nothing changed.
    assert_eq!(read(&union(&[&[], &[]], &[]), Some(BEFORE), false), None);
}

#[test]
fn a_union_into_a_body_that_keeps_its_faces_stays_unread() {
    let two = union(&[&[], &[]], &[]);
    // The lid and the rib lie inside another body, which shows no change.
    let after: &[(&str, &[&str])] = &[("aside", &["a"]), ("plate", &["d"])];
    assert_eq!(read(&two, Some(after), false), None);
    // A new body holds both.
    let after: &[(&str, &[&str])] = &[("aside", &["a"]), ("plate", &["d"]), ("whole", &["b", "e"])];
    assert_eq!(
        read(&two, Some(after), false),
        Some(named(&[(0, &["lid"]), (1, &["rib"])]))
    );
}

#[test]
fn another_boolean_or_a_kept_tool_leaves_the_queries_unread() {
    let after: &[(&str, &[&str])] = &[("aside", &["a"]), ("plate", &["d", "f"])];
    for (key, value, reads) in [
        ("operationType", json!("UNION"), true),
        ("operationType", json!("SUBTRACTION"), false),
        ("operationType", json!("INTERSECTION"), false),
        ("keepTools", json!(false), true),
        ("keepTools", json!(true), false),
    ] {
        let feature = union(&[&[], &[], &[]], &[(key, value.clone())]);
        assert_eq!(
            read(&feature, Some(after), false).is_some(),
            reads,
            "{key} {value}"
        );
    }
    let mut suppressed = union(&[&[], &[], &[]], &[]);
    suppressed["suppressed"] = json!(true);
    assert_eq!(read(&suppressed, Some(after), false), None);
}

#[test]
fn a_last_union_takes_every_body_only_when_each_has_a_query() {
    let all = union(&[&[], &["lid"], &[], &[]], &[]);
    assert_eq!(
        read(&all, None, true),
        Some(named(&[(0, &["aside"]), (2, &["plate"]), (3, &["rib"])]))
    );
    assert_eq!(read(&all, None, false), None);
    assert_eq!(read(&union(&[&[], &[], &[]], &[]), None, true), None);
}
