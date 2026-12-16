// SPDX-License-Identifier: Apache-2.0

use std::collections::{BTreeMap, BTreeSet};
use std::fmt::Write;
use std::path::Path;

use cadmpeg_core::decode::{DecodeArena, DecodeContext, DecodePolicy};

use crate::part21::{Part21, Value};

const ENTITIES: &[&str] = &[
    "EXTRUDESKETCHOPERATION",
    "REVOLVESKETCHOPERATION",
    "HOLEOPERATION",
    "SIMPLEHOLE",
    "COUNTERBOREDHOLE",
    "FILLETOPERATION",
    "CHAMFEROPERATION",
    "CHAMFERDDOPERATION",
    "BLINDENDCONDITION",
    "THROUGHALLENDCONDITION",
    "BLINDANGLEENDCONDITION",
    "BLOCKPRIMITIVE",
    "DESIGNSKETCH",
];

fn references(value: &Value, output: &mut Vec<u32>) {
    match value {
        Value::Ref(id) => output.push(*id),
        Value::List(values) | Value::Typed(_, values) => {
            for value in values {
                references(value, output);
            }
        }
        _ => {}
    }
}

fn attributes(value: &Value, path: String, output: &mut Vec<(String, String)>) {
    match value {
        Value::Int(value) => output.push((path, value.to_string())),
        Value::Enum(value) if matches!(value.as_str(), "T" | "F" | "U") => {
            output.push((path, format!(".{value}.")));
        }
        Value::List(values) | Value::Typed(_, values) => {
            for (index, value) in values.iter().enumerate() {
                attributes(value, format!("{path}[{index}]"), output);
            }
        }
        _ => {}
    }
}

fn end_kind(end: &crate::history::End) -> &'static str {
    match end {
        crate::history::End::Blind(_) => "blind",
        crate::history::End::ThroughAll => "through-all",
    }
}

fn contexts(part: &Part21) -> BTreeMap<u32, BTreeSet<String>> {
    let history = crate::history::read(part).ok().flatten();
    let mut output: BTreeMap<u32, BTreeSet<String>> = BTreeMap::new();
    for state in part.instances.values().filter(|r| r.name == "DESIGNSTATE") {
        let mut pending = Vec::new();
        if let Some(value) = state.arg(2) {
            references(value, &mut pending);
        }
        let decoded = history.as_ref().and_then(|history| {
            history
                .features
                .iter()
                .find(|feature| feature.record == state.id)
        });
        let semantic = match decoded.map(|feature| &feature.operation) {
            Some(crate::history::Operation::Extrude { end, reversed, .. }) => {
                format!("extrude;reversed={reversed};end={}", end_kind(end))
            }
            Some(crate::history::Operation::Hole { end, .. }) => {
                format!("hole;end={}", end_kind(end))
            }
            Some(crate::history::Operation::Revolve { .. }) => "revolve;end=angle".into(),
            Some(_) => "decoded".into(),
            None => "unread".into(),
        };
        let context = format!(
            "position={:?};suppressed=unknown;cut/join=unknown;{semantic}",
            state.arg(1).and_then(Value::as_int)
        );
        let mut seen = BTreeSet::new();
        while let Some(id) = pending.pop() {
            if !seen.insert(id) {
                continue;
            }
            if let Some(record) = part.get(id) {
                if ENTITIES.contains(&record.name.as_str()) {
                    output.entry(id).or_default().insert(context.clone());
                    for value in &record.args {
                        references(value, &mut pending);
                    }
                }
            }
        }
    }
    output
}

fn scan(
    root: &Path,
    private: bool,
    counts: &mut BTreeMap<String, usize>,
    files: &mut usize,
    failures: &mut usize,
    domains: &mut BTreeMap<String, BTreeSet<String>>,
) {
    for entry in std::fs::read_dir(root).unwrap() {
        let path = entry.unwrap().path();
        if path.is_dir() {
            scan(&path, private, counts, files, failures, domains);
            continue;
        }
        let extension = path
            .extension()
            .and_then(|v| v.to_str())
            .unwrap_or("")
            .to_ascii_uppercase();
        if !matches!(extension.as_str(), "AD_PRT" | "AD_SMP" | "AD_ASM") {
            continue;
        }
        *files += 1;
        let result = (|| {
            let bytes = std::fs::read(&path).ok()?;
            let arena = DecodeArena::new();
            let policy = DecodePolicy::default();
            let (ctx, root) = DecodeContext::from_root_bytes(&bytes, &arena, &policy).ok()?;
            let container = crate::container::AlibreContainer::open(&ctx, root).ok()?;
            let stream = container.stream(&ctx, crate::container::STEP_STREAM).ok()?;
            let part = crate::part21::parse(&ctx, stream.window()).ok()?;
            let contexts = contexts(&part);
            for record in part
                .instances
                .values()
                .filter(|r| ENTITIES.contains(&r.name.as_str()))
            {
                let mut fields = Vec::new();
                for (index, value) in record.args.iter().enumerate() {
                    attributes(value, index.to_string(), &mut fields);
                }
                for (field, value) in fields {
                    domains
                        .entry(format!("{}\t{field}", record.name))
                        .or_default()
                        .insert(value.clone());
                    let source = if private {
                        "private".into()
                    } else {
                        path.display().to_string()
                    };
                    let context = contexts.get(&record.id).map_or_else(
                        || "unowned".into(),
                        |c| c.iter().cloned().collect::<Vec<_>>().join(" / "),
                    );
                    let key = if private {
                        format!("{source}\t{}\t{field}\twithheld\twithheld", record.name)
                    } else {
                        format!("{source}\t{}\t{field}\t{value}\t{context}", record.name)
                    };
                    *counts.entry(key).or_default() += 1;
                }
            }
            ctx.finish_session().ok()?;
            Some(())
        })();
        if result.is_none() {
            *failures += 1;
        }
    }
}

#[test]
#[ignore = "writes the ALB-06 survey; requires an explicit output directory"]
fn operation_attribute_survey() {
    let output = std::env::var("CADMPEG_ALB06_OUTPUT").unwrap();
    let mut counts = BTreeMap::new();
    let mut domains = BTreeMap::new();
    let mut files = 0;
    let mut failures = 0;
    scan(
        Path::new("../../corpus/alibre"),
        false,
        &mut counts,
        &mut files,
        &mut failures,
        &mut domains,
    );
    if let Ok(root) = std::env::var("CADMPEG_ALB06_PRIVATE") {
        scan(
            Path::new(&root),
            true,
            &mut counts,
            &mut files,
            &mut failures,
            &mut domains,
        );
    }
    let mut report = format!(
        "files\t{files}\nfailures\t{failures}\nsource\tentity\tattribute\tvalue\tcontext\tcount\n"
    );
    for (key, count) in counts {
        writeln!(report, "{key}\t{count}").unwrap();
    }
    report.push_str("entity\tattribute\tdistinct-count\tconstant\n");
    for (key, values) in domains {
        writeln!(report, "{key}\t{}\t{}", values.len(), values.len() == 1).unwrap();
    }
    std::fs::write(output, report).unwrap();
    assert_eq!(failures, 0, "survey coverage must be complete");
}
