//! Optional builder readbacks. Missing fields preserve older upload behavior.
use serde_json::{json, Value};

pub fn compare(id: &str, measured: &Value) -> Vec<String> {
    let mut misses = Vec::new();
    let mut exact = |key: &str, want: Value| {
        if let Some(got) = measured.get(key) {
            if got != &want {
                misses.push(format!("{key}: differs from recipe"));
            }
        }
    };
    match id {
        "P04f" | "P04g" | "P04h" => exact("round_suppressed", json!(true)),
        "P18a" => exact("body_faces", json!([9, 6])),
        "P20a" => exact("body_faces", json!([8, 8])),
        "P20b" => exact("body_faces", json!([6, 8])),
        // The array covers the representation's hide targets, in recipe order.
        "A09a" => exact("occurrence_visible", json!([true])),
        "A09b" => exact("occurrence_visible", json!([false])),
        _ => {}
    }
    if matches!(id, "P17a" | "P17b" | "P17c" | "P17d" | "P17e" | "P17f") {
        if let Some(thread) = measured.get("thread") {
            let designation = match id {
                "P17b" | "P17c" => "M6x1",
                "P17d" | "P17e" => "#10-32 UNF",
                _ => "1/4-20 UNC",
            };
            let key = |s: &str| {
                s.chars()
                    .filter(char::is_ascii_alphanumeric)
                    .collect::<String>()
                    .to_ascii_lowercase()
            };
            if !thread["description"]
                .as_str()
                .is_some_and(|s| key(s).contains(&key(designation)))
            {
                misses.push("thread.description: differs from recipe".into());
            }
            for (field, want) in [
                ("internal", json!(id == "P17c")),
                ("modeled", json!(matches!(id, "P17b" | "P17d"))),
                ("suppressed", json!(false)),
                ("left_handed", json!(false)),
            ] {
                if thread[field] != want {
                    misses.push(format!("thread.{field}: differs from recipe"));
                }
            }
            for (field, want) in [
                ("offset", Some(0.0)),
                ("depth", if id == "P17f" { Some(8.0) } else { None }),
            ] {
                let valid = match want {
                    Some(w) => thread[field]
                        .as_f64()
                        .is_some_and(|v| v.is_finite() && (v - w).abs() <= 0.0001),
                    None => thread.get(field) == Some(&Value::Null),
                };
                if !valid {
                    misses.push(format!("thread.{field}: differs from recipe"));
                }
            }
            // Some installed standard tables return zero. Preserve that observation without
            // claiming it proves the nominal diameter; the table profile still needs review.
            let nominal = match id {
                "P17b" | "P17c" => 6.0,
                "P17d" | "P17e" => 4.826,
                _ => 6.35,
            };
            if !thread["nominal_diameter"]
                .as_f64()
                .is_some_and(|v| v.is_finite() && (v == 0.0 || (v - nominal).abs() <= 0.001))
            {
                misses.push("thread.nominal_diameter: differs from recipe in mm".into());
            }
        }
    }
    misses
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn optional_readbacks_compare_types_values_and_order() {
        for id in ["P04f", "P17a", "P18a", "P20a", "P20b", "A09a", "A09b"] {
            assert!(compare(id, &json!({})).is_empty());
        }
        for (id, key, good, bad) in [
            ("P04f", "round_suppressed", json!(true), json!("true")),
            ("P18a", "body_faces", json!([9,6]), json!([6,9])),
            ("P20a", "body_faces", json!([8,8]), json!([8])),
            ("P20b", "body_faces", json!([6,8]), json!(null)),
            ("A09a", "occurrence_visible", json!([true]), json!([false])),
            ("A09b", "occurrence_visible", json!([false]), json!([])),
        ] {
            assert!(compare(id, &json!({key: good})).is_empty());
            assert!(!compare(id, &json!({key: bad})).is_empty());
        }
        let mut m = json!({"thread":{"internal":false,"description":"1/4-20 UNC-2A","nominal_diameter":0,"left_handed":false,"offset":0,"depth":8,"modeled":false,"suppressed":false}});
        assert!(compare("P17f", &m).is_empty());
        for field in [
            "internal",
            "description",
            "nominal_diameter",
            "left_handed",
            "offset",
            "depth",
            "modeled",
            "suppressed",
        ] {
            let old = m["thread"][field].take();
            assert!(!compare("P17f", &m).is_empty(), "{field}");
            m["thread"][field] = old;
        }
    }
}
