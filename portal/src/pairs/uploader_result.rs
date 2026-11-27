//! The uploader's own answer to "Did you try converting it?", sent by the bot after it asks them in Discord.
//!
//! It is the uploader's own words, so it is shown only on the owner pages (which sit behind the tailnet gate).
//! It is never part of `public()`, the bot's card row, the scoreboard, or the static mirror, and it is never logged.
use super::*;
use std::collections::HashMap;

/// Longest answer text, in characters. The bot's own form allows 1,000.
pub(super) const MAX_TEXT_CHARS: usize = 1000;
pub(super) const MAX_BODY_BYTES: usize = 8192;
const KINDS: [&str; 3] = ["problem", "worked", "not_tried"];

pub(crate) fn migrate(c: &Connection) -> Result<(), String> {
    // No foreign key to pairs: its migrations rebuild that table.
    c.execute_batch(
        "CREATE TABLE IF NOT EXISTS pair_uploader_results(
           pair_id INTEGER PRIMARY KEY,
           kind TEXT NOT NULL CHECK(kind IN ('problem','worked','not_tried')),
           text TEXT NOT NULL DEFAULT '' CHECK(length(text) <= 4000),
           dutchman_version TEXT,
           answered_at INTEGER NOT NULL,
           updated INTEGER NOT NULL);",
    )
    .map_err(|e| e.to_string())
}

/// `x.y.z` or `x.y.z-rc.N`.
pub(super) fn valid_version(v: &str) -> bool {
    let (core, rc) = match v.split_once("-rc.") {
        Some((core, rc)) => (core, Some(rc)),
        None => (v, None),
    };
    let number = |s: &str| (1..=4).contains(&s.len()) && s.bytes().all(|b| b.is_ascii_digit());
    let parts: Vec<_> = core.split('.').collect();
    parts.len() == 3 && parts.iter().all(|p| number(p)) && rc.is_none_or(number)
}

/// Zero-width and direction-changing characters, which can make text read differently from what it is.
fn invisible(c: char) -> bool {
    matches!(
        c,
        '\u{ad}'
            | '\u{34f}'
            | '\u{61c}'
            | '\u{180e}'
            | '\u{200b}'..='\u{200f}'
            | '\u{202a}'..='\u{202e}'
            | '\u{2060}'..='\u{2069}'
            | '\u{3164}'
            | '\u{feff}'
            | '\u{e0000}'..='\u{e007f}'
    )
}

/// Control characters become spaces, invisible ones go, and runs of whitespace collapse, so the text is one
/// tidy paragraph.
fn clean(s: &str) -> String {
    s.chars()
        .filter(|c| !invisible(*c))
        .map(|c| if c.is_control() { ' ' } else { c })
        .collect::<String>()
        .split_whitespace()
        .collect::<Vec<_>>()
        .join(" ")
}

struct Answer {
    kind: &'static str,
    text: String,
    version: Option<String>,
    answered_at: i64,
}

fn parse(body: &[u8], now: i64) -> Result<Answer, Error> {
    let v: Value = serde_json::from_slice(body).map_err(|_| bad("Send a JSON object."))?;
    let kind = v["kind"]
        .as_str()
        .and_then(|k| KINDS.iter().find(|x| **x == k))
        .ok_or_else(|| bad("kind must be problem, worked, or not_tried."))?;
    let text = match &v["text"] {
        Value::Null => String::new(),
        Value::String(s) => clean(s),
        _ => return Err(bad("text must be a string.")),
    };
    if text.chars().count() > MAX_TEXT_CHARS {
        return Err(bad("text is too long."));
    }
    if *kind == "problem" && text.is_empty() {
        return Err(bad("A problem needs text that says what went wrong."));
    }
    let version = match &v["dutchman_version"] {
        Value::Null => None,
        Value::String(s) if s.is_empty() => None,
        Value::String(s) if valid_version(s) => Some(s.clone()),
        _ => return Err(bad("dutchman_version must look like 0.4.0 or 0.4.0-rc.4.")),
    };
    let answered_at = match &v["answered_at"] {
        Value::Null => now,
        Value::Number(n) => n
            .as_i64()
            .filter(|t| (1..=now + 86_400).contains(t))
            .ok_or_else(|| bad("answered_at must be unix seconds, not in the future."))?,
        _ => return Err(bad("answered_at must be unix seconds.")),
    };
    Ok(Answer {
        kind,
        // A worked or not-tried answer has no words of its own.
        text: if *kind == "problem" {
            text
        } else {
            String::new()
        },
        version,
        answered_at,
    })
}

/// `PUT /api/bot/pairs/{id}/uploader-result`: the bot's call (bearer token, checked before the router gets here).
/// Idempotent: the same answer again changes nothing, and the answer with the latest `answered_at` wins, so a
/// retry that arrives after a newer answer cannot undo it.
pub(super) async fn put(State(st): St, Path(id): Path<i64>, body: axum::body::Bytes) -> R {
    let a = parse(&body, db::now())?;
    let mut c = st.conn()?;
    let tx = c
        .transaction_with_behavior(rusqlite::TransactionBehavior::Immediate)
        .map_err(sql)?;
    let exists: bool = tx
        .query_row("SELECT 1 FROM pairs WHERE id=?1", [id], |_| Ok(true))
        .unwrap_or(false);
    if !exists {
        return Err(missing());
    }
    let newest: Option<i64> = tx
        .query_row(
            "SELECT answered_at FROM pair_uploader_results WHERE pair_id=?1",
            [id],
            |r| r.get(0),
        )
        .ok();
    let replaced = newest.is_none_or(|t| a.answered_at >= t);
    if replaced {
        tx.execute(
            "INSERT INTO pair_uploader_results(pair_id,kind,text,dutchman_version,answered_at,updated)
             VALUES(?1,?2,?3,?4,?5,?6)
             ON CONFLICT(pair_id) DO UPDATE SET kind=excluded.kind,text=excluded.text,
               dutchman_version=excluded.dutchman_version,answered_at=excluded.answered_at,updated=excluded.updated",
            params![id, a.kind, a.text, a.version, a.answered_at, db::now()],
        )
        .map_err(sql)?;
    }
    tx.commit().map_err(sql)?;
    Ok((
        [(header::CACHE_CONTROL, "no-store")],
        Json(json!({"ok": true, "stored": replaced})),
    )
        .into_response())
}

/// Every stored answer, keyed by pair, as the JSON the owner pages read from `p["uploader_result"]`.
pub(super) fn all(c: &Connection) -> Result<HashMap<i64, Value>, Error> {
    let mut stmt = c
        .prepare(
            "SELECT pair_id,kind,text,dutchman_version,
               strftime('%Y-%m-%dT%H:%M:%SZ',answered_at,'unixepoch') FROM pair_uploader_results
               WHERE pair_id IN (SELECT id FROM pairs)",
        )
        .map_err(sql)?;
    let rows = stmt
        .query_map([], |r| {
            Ok((
                r.get::<_, i64>(0)?,
                json!({"kind": r.get::<_, String>(1)?, "text": r.get::<_, String>(2)?,
                       "dutchman_version": r.get::<_, Option<String>>(3)?,
                       "answered_at": r.get::<_, String>(4)?}),
            ))
        })
        .map_err(sql)?
        .collect::<Result<HashMap<_, _>, _>>()
        .map_err(sql)?;
    Ok(rows)
}

#[cfg(test)]
pub(crate) fn all_for_test(c: &Connection) -> HashMap<i64, Value> {
    all(c).unwrap()
}

/// Puts each pair's stored answer on its row, for the owner pages only.
pub(super) fn attach(c: &Connection, pairs: &mut [Value]) -> Result<(), Error> {
    let mut answers = all(c)?;
    for p in pairs {
        if let Some(a) = p["id"].as_i64().and_then(|id| answers.remove(&id)) {
            p["uploader_result"] = a;
        }
    }
    Ok(())
}

pub(super) fn label(kind: &str) -> &'static str {
    match kind {
        "problem" => "Reported problem",
        "worked" => "Worked",
        "not_tried" => "Not tried",
        _ => "",
    }
}
pub(super) fn pill(kind: &str) -> String {
    let tone = match kind {
        "problem" => "danger",
        "worked" => "success",
        _ => "neutral",
    };
    let check = if kind == "worked" { "✓ " } else { "" };
    format!("<span class=\"pill {tone}\">{check}{}</span>", label(kind))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn versions_are_x_y_z_with_an_optional_rc() {
        for ok in ["0.4.0", "0.4.0-rc.4", "10.20.30", "1.2.3-rc.12"] {
            assert!(valid_version(ok), "{ok}");
        }
        for bad in [
            "",
            "0.4",
            "0.4.0.1",
            "v0.4.0",
            "0.4.0-rc",
            "0.4.0-rc.",
            "0.4.0-beta.1",
            "0.4.x",
            "0.4.0-rc.1-2",
            "<script>",
            "0.4.0 ",
            "00000.1.1",
            "0.4.0-rc.12345",
        ] {
            assert!(!valid_version(bad), "{bad}");
        }
    }

    #[test]
    fn parse_cleans_text_and_rejects_bad_input() {
        let a = parse(
            br#"{"kind":"problem","text":"  holes\u0000 missing\n\n<b>x</b>\u202e ","dutchman_version":"0.4.0-rc.4","answered_at":1700000000}"#,
            1_800_000_000,
        )
        .unwrap();
        assert_eq!(a.text, "holes missing <b>x</b>");
        let hidden = parse(
            "{\"kind\":\"problem\",\"text\":\"a\u{ad}b\u{61c}c\u{34f}d\u{180e}e\u{3164}f\u{e0041}g\"}".as_bytes(),
            1,
        )
        .unwrap();
        assert_eq!(hidden.text, "abcdefg");
        assert_eq!(
            (a.kind, a.version.as_deref(), a.answered_at),
            ("problem", Some("0.4.0-rc.4"), 1_700_000_000)
        );
        let w = parse(br#"{"kind":"worked","text":"ignored"}"#, 5).unwrap();
        assert_eq!((w.text.as_str(), w.answered_at), ("", 5));
        for body in [
            &b"not json"[..],
            br#"{"kind":"nope"}"#,
            br#"{"kind":"problem"}"#,
            br#"{"kind":"problem","text":"   "}"#,
            br#"{"kind":"problem","text":5}"#,
            br#"{"kind":"worked","dutchman_version":"0.4"}"#,
            br#"{"kind":"worked","answered_at":-1}"#,
            br#"{"kind":"worked","answered_at":99999999999}"#,
            br#"{"kind":"worked","answered_at":"yesterday"}"#,
        ] {
            assert!(
                parse(body, 1_800_000_000).is_err(),
                "{}",
                String::from_utf8_lossy(body)
            );
        }
        let long = format!(
            r#"{{"kind":"problem","text":"{}"}}"#,
            "é".repeat(MAX_TEXT_CHARS + 1)
        );
        assert!(parse(long.as_bytes(), 1).is_err());
        let edge = format!(
            r#"{{"kind":"problem","text":"{}"}}"#,
            "é".repeat(MAX_TEXT_CHARS)
        );
        assert!(parse(edge.as_bytes(), 1).is_ok());
    }
}
