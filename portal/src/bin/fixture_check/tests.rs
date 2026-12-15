#[path = "../../test_wait.rs"]
mod test_wait;
use super::*;
use serde_json::json;
fn reports() -> (Value, Value) {
    (
        json!({"ir_version":"8","command":"check","status":"ok","decode_report":{"losses":[{"code":{"scope":"namespaced","namespace":"step","code":"topology.test","kind":"decode_diagnostic"},"message":"private"}]},"check_report":{"findings":[{"severity":"warning","message":"private"}],"losses":[{"code":{"scope":"namespaced","namespace":"step","code":"topology.test"}}]}}),
        json!({"ir_version":"8","command":"measure","status":"ok","measure":{"document":{"bodies":1,"faces":6,"closed_volume":{"status":"measured","value":1000,"unit":"mm³"},"bbox":{"status":"measured","min":{"x":0,"y":0,"z":0},"max":{"x":10,"y":10,"z":10},"unit":"mm"}}}}),
    )
}
fn sample() -> Analysis {
    let (c, m) = reports();
    parse(&c, &m).unwrap()
}

#[tokio::test]
async fn fusion_hidden_bodies_match_only_the_visible_step_and_recheck() {
    use std::os::unix::fs::PermissionsExt;
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let reader = root.0.join("reader");
    fs::write(
        &reader,
        r#"#!/bin/sh
case "$1" in
check)
    if [ "$3" = reference.step ] && [ -f empty-refusal ]; then
        echo '{"status":"refused","refusal":{"code":"empty_geometry"}}'
        exit 1
    fi
    cat check.json ;;
measure)
    [ "$2 $3 $4" = '--json --limits service' ] || exit 1
    if [ "$5" = reference.step ] && [ -f empty-convert ]; then
        echo '{"status":"ok","measure":{"document":{"bodies":0,"faces":0}}}'
        exit
    fi
    echo yes > measure-called
    cat visibility.json ;;
convert)
    if [ "$2" = reference.step ] && [ -f empty-convert ]; then exit 1; fi
    cp "$2" "$4" ;;
esac
"#,
    )
    .unwrap();
    let renderer = root.0.join("renderer");
    fs::write(&renderer, "#!/bin/sh\ncp measure.step \"$4\"\n").unwrap();
    for path in [&reader, &renderer] {
        fs::set_permissions(path, fs::Permissions::from_mode(0o700)).unwrap();
    }
    let config = Config {
        cadmpeg: reader,
        renderer,
        scratch: root.0.clone(),
        state: root.0.clone(),
        timeout: Duration::from_secs(5),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: true,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    let body = json!({"volume_mm3":1000,"faces":6,"bbox":{"min":[0,0,0],"max":[10,10,10]}});
    for (program, hidden, empty, failure, expected) in [
        ("Fusion", true, false, "", "pass"),
        ("Fusion", true, true, "", "pass"),
        ("Fusion", true, true, "refusal", "pass"),
        ("Fusion", true, true, "convert", "pass"),
        ("Fusion", false, false, "", "partial"),
        ("Inventor", true, false, "", "partial"),
        ("Inventor", true, true, "", "partial"),
    ] {
        let scratch = Scratch::new(&root.0).unwrap();
        fs::write(scratch.0.join("check.json"), reports().0.to_string()).unwrap();
        let visible = json!({"visible":!empty,"volume":{"value":1000},"faces":6,"bbox":{"min":{"x":0,"y":0,"z":0},"max":{"x":10,"y":10,"z":10}}});
        let mut second = visible.clone();
        second["visible"] = json!(!hidden);
        fs::write(
            scratch.0.join("visibility.json"),
            json!({"status":"ok","measure":{"bodies":[visible,second]}}).to_string(),
        )
        .unwrap();
        fs::write(
            scratch.0.join("native.f3d"),
            json!({"bodies":[body.clone(),body.clone()]}).to_string(),
        )
        .unwrap();
        fs::write(
            scratch.0.join("reference.step"),
            json!({"bodies":if empty { vec![] } else { vec![body.clone()] }}).to_string(),
        )
        .unwrap();
        if !failure.is_empty() {
            fs::write(scratch.0.join(format!("empty-{failure}")), "").unwrap();
        }
        let pair: Pair = serde_json::from_value(json!({"id":1,"native_ext":"f3d","native_sha256":"abc","native_size":3,"has_step":true,"program":program})).unwrap();
        let (report, scratch, name, _) =
            analyze_pair(&config, &pair, scratch, "native.f3d".into(), "test")
                .await
                .unwrap();
        assert_eq!(
            report.status, expected,
            "{program} hidden={hidden} empty={empty}: {}",
            report.reason
        );
        assert_eq!(report.metrics["native_bodies"], 2.);
        assert_eq!(
            scratch.0.join("measure-called").exists(),
            program == "Fusion"
        );
        if expected == "pass" {
            let count = if empty { 2 } else { 1 };
            let note = format!("{count} hidden bodies in your design, so they aren't in its STEP (Fusion's STEP export skips hidden bodies)");
            assert!(report.reason.ends_with(&note), "{}", report.reason);
            assert_eq!(report.metrics["step_bodies"], if empty { 0. } else { 1. });
            let (again, _, _, _) = analyze_pair(&config, &pair, scratch, name, "test")
                .await
                .unwrap();
            assert_eq!(again.reason, report.reason);
        } else {
            assert!(!report.reason.contains("hidden bodies"));
        }
    }
}

#[tokio::test]
async fn iges_is_measured_by_solidcraft_directly_not_through_a_cadmpeg_step() {
    // Portal pair 757: cadmpeg 0.6.12 wrote a STEP with no solid from a B-rep IGES that SolidCraft opens as one closed
    // solid, so the pair failed "eval failed". IGES now goes straight to SolidCraft's eval; other formats still convert.
    use std::os::unix::fs::PermissionsExt;
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let reader = root.0.join("reader");
    fs::write(
        &reader,
        "#!/bin/sh\ncase \"$1\" in\ncheck) cat check.json ;;\nconvert) echo yes > convert-called; cp \"$2\" \"$4\" ;;\nesac\n",
    )
    .unwrap();
    let renderer = root.0.join("renderer");
    fs::write(
        &renderer,
        "#!/bin/sh\necho \"$2\" > evaluated\ncp \"$2\" \"$4\"\n",
    )
    .unwrap();
    for path in [&reader, &renderer] {
        fs::set_permissions(path, fs::Permissions::from_mode(0o700)).unwrap();
    }
    let config = Config {
        cadmpeg: reader,
        renderer,
        scratch: root.0.clone(),
        state: root.0.clone(),
        timeout: Duration::from_secs(5),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: true,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    let body = json!({"volume_mm3":1000,"faces":6,"bbox":{"min":[0,0,0],"max":[10,10,10]}});
    for (file, converts) in [
        ("native.igs", false),
        ("native.IGES", false),
        ("native.f3d", true),
    ] {
        let scratch = Scratch::new(&root.0).unwrap();
        fs::write(scratch.0.join("check.json"), reports().0.to_string()).unwrap();
        fs::write(
            scratch.0.join(file),
            json!({"bodies":[body.clone()]}).to_string(),
        )
        .unwrap();
        let a = analyze(&config, &scratch.0, file).await.unwrap();
        assert_eq!((a.bodies, a.volume), (1., Some(1000.)), "{file}");
        assert_eq!(
            scratch.0.join("convert-called").exists(),
            converts,
            "{file}"
        );
        let evaluated = fs::read_to_string(scratch.0.join("evaluated")).unwrap();
        assert_eq!(
            evaluated.trim(),
            if converts { "measure.step" } else { file },
            "{file}"
        );
        assert!(
            !scratch.0.join("measure.step").exists() && !scratch.0.join("eval.json").exists(),
            "{file}"
        );
    }
}

#[test]
fn fusion_visibility_requires_all_visible_geometry_to_match() {
    let mut native = sample();
    native.bodies = 2.;
    native.faces = 12.;
    native.volume = Some(2000.);
    native.visible = Some((
        check::Measured {
            bodies: 1,
            faces: 6,
            volume: 1000.,
            bbox: [[0.; 3], [10.; 3]],
        },
        1,
    ));
    let step = sample();
    assert!(visibility_verdict(&native, &step).is_some());
    for change in ["faces", "volume", "bbox", "errors", "bodies"] {
        let mut wrong = step.clone();
        match change {
            "faces" => wrong.faces += 1.,
            "volume" => wrong.volume = Some(1100.),
            "bbox" => wrong.bbox = Some([11.; 3]),
            "errors" => wrong.errors = 1.,
            _ => wrong.bodies += 1.,
        }
        assert!(visibility_verdict(&native, &wrong).is_none(), "{change}");
    }
    native.errors = 1.;
    assert!(visibility_verdict(&native, &step).is_none());
}

#[test]
fn fusion_visibility_report_parser_keeps_large_body_reports_bounded() {
    use std::io::Write;
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("measure.json");
    let mut file = std::io::BufWriter::new(fs::File::create(&path).unwrap());
    write!(file, "{{\"measure\":{{\"bodies\":[{{\"visible\":true,\"volume\":{{\"value\":1000}},\"faces\":6,\"bbox\":{{\"min\":[0,0,0],\"max\":[10,10,10]}}}}").unwrap();
    for _ in 0..10_000 {
        write!(
            file,
            ",{{\"visible\":false,\"name\":\"private name to discard\"}}"
        )
        .unwrap();
    }
    write!(file, "]}}}}").unwrap();
    file.flush().unwrap();
    let report = summary::read(&path, REPORT_DISK_CAP).unwrap();
    assert!(serde_json::to_vec(&report).unwrap().len() < 300);
    let (m, hidden): (check::Measured, usize) =
        serde_json::from_value(report["measure"]["bodies"].clone()).unwrap();
    assert_eq!(hidden, 10_000);
    assert_eq!(m.bodies, 1);
    assert_eq!(m.volume, 1000.);
    assert_eq!(m.faces, 6);
}
#[test]
fn cli_shapes_and_privacy() {
    let (mut c, mut m) = reports();
    let a = parse(&c, &m).unwrap();
    assert_eq!(a.bodies, 1.);
    assert_eq!(a.faces, 6.);
    assert_eq!(a.volume, Some(1000.));
    assert_eq!(a.bbox, Some([10.; 3]));
    assert_eq!(a.warnings, 1.);
    assert_eq!(a.losses.len(), 1);
    c["status"] = json!("refused");
    c["refusal"] = json!({"stage":"check","code":"check_failed"});
    c["check_report"]["findings"] = json!([{"severity":"error"}]);
    assert_eq!(parse(&c, &m).unwrap().errors, 1.);
    m["measure"]["document"]["closed_volume"] =
        json!({"status":"unavailable","reason":"volume.shell-open","message":"private"});
    assert_eq!(parse(&c, &m).unwrap().volume, None);
    let mut r = Report::new("partial", "test", "test");
    r.add("native", &a);
    let serialized = serde_json::to_string(&r).unwrap();
    assert!(!serialized.contains("private"));
    assert!(r.metrics.len() <= 50);
    assert!(r.metrics.values().all(|n| n.is_finite()));
    m["measure"]["document"]["bbox"]["min"] = json!([0, 0, 0]);
    m["measure"]["document"]["bbox"]["max"] = json!([10, 20, 30]);
    assert_eq!(parse(&c, &m).unwrap().bbox, Some([10., 20., 30.]));
    m["measure"]["document"]["bbox"]["min"] = json!([-1e308, 0, 0]);
    m["measure"]["document"]["bbox"]["max"] = json!([1e308, 10, 10]);
    assert_eq!(parse(&c, &m).unwrap().bbox, None);
    assert!(parse(&json!({}), &m).is_err());
}
#[test]
fn eval_geometry_aggregates_bodies_and_rejects_invalid_boxes() {
    let (check, _) = reports();
    let mut eval = json!({"bodies":[
        {"volume_mm3":100,"faces":6,"bbox":{"min":[0,0,0],"max":[1,2,3]}},
        {"volume_mm3":200,"faces":8,"bbox":{"min":[-1,1,1],"max":[4,5,6]}}
    ]});
    let measured = parse(&check, &eval_measure(&eval).unwrap()).unwrap();
    assert_eq!(measured.bodies, 2.);
    assert_eq!(measured.faces, 14.);
    assert_eq!(measured.volume, Some(300.));
    assert_eq!(measured.bbox, Some([5., 5., 6.]));
    eval["bodies"][0]["volume_mm3"] = Value::Null;
    assert!(parse(&check, &eval_measure(&eval).unwrap())
        .unwrap()
        .volume
        .is_none());
    eval["bodies"][0]["bbox"]["max"][0] = json!(-1);
    assert!(eval_measure(&eval).is_err());
    assert_eq!(
        parse(&check, &eval_measure(&json!({"bodies":[]})).unwrap())
            .unwrap()
            .bodies,
        0.
    );
    assert!(eval_measure(&json!({})).is_err());
}

#[test]
fn verdict_rules() {
    let a = sample();
    assert_eq!(verdict(&a, Some(&a)).0, "pass");
    assert_eq!(verdict(&a, None), ("pass", "no STEP reference".into()));
    for (field, expected) in [
        ("bodies", "bodies"),
        ("faces", "faces"),
        ("volume", "volume_mm3"),
        ("bbox", "bbox_dx"),
        ("errors", "check_errors"),
    ] {
        let mut b = a.clone();
        match field {
            "bodies" => b.bodies += 1.,
            "faces" => b.faces += 1.,
            "volume" => b.volume = Some(1002.),
            "bbox" => b.bbox = Some([10.02, 10., 10.]),
            _ => b.errors = 1.,
        }
        let (s, r) = verdict(&b, Some(&a));
        assert_eq!(s, "partial");
        assert!(r.starts_with(expected));
        assert!(r.contains("vs"));
    }
    let mut b = a.clone();
    b.volume = Some(1001.);
    assert_eq!(verdict(&b, Some(&a)).0, "pass");
    b.volume = Some(1001.001);
    assert_eq!(verdict(&b, Some(&a)).0, "partial");
    b = a.clone();
    b.bbox = Some([10.009, 10., 10.]);
    assert_eq!(verdict(&b, Some(&a)).0, "pass");
    b = a.clone();
    b.errors = 1.;
    assert_eq!(verdict(&b, None).0, "partial");
    assert!(verdict(&b, None).1.contains("no STEP reference"));
    b = a.clone();
    b.volume = None;
    assert_eq!(verdict(&b, Some(&a)).0, "partial");
    assert_eq!(verdict(&b, None).0, "pass");
    b = a.clone();
    b.volume = Some(0.);
    assert_eq!(verdict(&b, Some(&b)).0, "pass");
    let mut large = a.clone();
    large.bbox = Some([100000.; 3]);
    b = large.clone();
    b.bbox = Some([100001., 100000., 100000.]);
    assert_eq!(verdict(&b, Some(&large)).0, "pass");
}
fn part(faces: u64, volume: f64, dims: [f64; 3]) -> Part {
    Part {
        faces,
        volume: Some(volume),
        dims,
    }
}
fn with_parts(parts: Vec<Part>) -> Analysis {
    let mut a = sample();
    a.bodies = parts.len() as f64;
    a.faces = parts.iter().map(|p| p.faces).sum::<u64>() as f64;
    a.volume = Some(parts.iter().filter_map(|p| p.volume).sum());
    a.bbox = Some([30., 20., 10.]);
    a.parts = parts;
    a
}
#[test]
fn extra_native_bodies_are_a_reference_incomplete_pass() {
    let main = part(174, 16332.2, [30., 20., 10.]);
    let small = part(3, 3.2, [2., 2., 1.]);
    let step = with_parts(vec![main.clone()]);
    // Pair 2: the design has the STEP's body plus a small one the STEP omits.
    let native = with_parts(vec![small.clone(), main.clone()]);
    let (status, reason) = verdict(&native, Some(&step));
    assert_eq!(status, "pass");
    assert_eq!(
        reason,
        "pass, reference incomplete: every STEP body matched; the design has 1 more body (3.2 mm3) that the STEP doesn't contain"
    );
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let step_path = root.0.join("reference.step");
    fs::write(
        &step_path,
        "ISO-10303-21;\nHEADER;\nENDSEC;\nDATA;\n#1=MANIFOLD_SOLID_BREP('a',#2);\nENDSEC;\nEND-ISO-10303-21;\n",
    )
    .unwrap();
    let report = pair_report(&native, Some(Ok(step.clone())), &step_path, "r").unwrap();
    assert_eq!(report.status, "pass");
    assert_eq!(report.metrics["reference_incomplete"], 1.);
    assert_eq!(report.metrics["extra_bodies"], 1.);
    assert_eq!(report.metrics["extra_body_1_volume_mm3"], 3.2);
    // The STEP body does not match: unchanged.
    let off = with_parts(vec![part(174, 16000., [30., 20., 10.])]);
    let (status, reason) = verdict(&native, Some(&off));
    assert_eq!(
        (status, reason.as_str()),
        ("partial", "bodies: native 2 vs STEP 1")
    );
    let faces = with_parts(vec![part(170, 16332.2, [30., 20., 10.])]);
    assert_eq!(verdict(&native, Some(&faces)).0, "partial");
    // The STEP has more bodies than the native: unchanged.
    let (status, reason) = verdict(&step, Some(&native));
    assert_eq!(
        (status, reason.as_str()),
        ("partial", "bodies: native 1 vs STEP 2")
    );
    // Equal bodies: the ordinary pass.
    let (status, reason) = verdict(&step, Some(&step));
    assert_eq!(status, "pass");
    assert!(reason.starts_with("reads the same"));
    // Without per-body data the verdict stays partial.
    let mut summary = native.clone();
    summary.parts.clear();
    assert_eq!(verdict(&summary, Some(&step)).0, "partial");
}
#[test]
fn eval_bodies_carry_their_own_volume_and_box() {
    let body =
        |v: f64, x: f64| json!({"faces":6,"volume_mm3":v,"bbox":{"min":[0,0,0],"max":[x,1,1]}});
    let a = parse(
        &json!({"check_report":{"findings":[]}}),
        &eval_measure(&json!({"bodies":[body(1.0, 2.0), body(3.0, 4.0)]})).unwrap(),
    )
    .unwrap();
    assert_eq!(a.parts.len(), 2);
    assert_eq!(a.parts[1].volume, Some(3.0));
    assert_eq!(a.parts[1].dims, [4., 1., 1.]);
}
#[test]
fn error_classes_are_fixed() {
    assert!(
        matches!(refusal(&json!({"refusal":{"stage":"decode","code":"decode_failed","message":"private/path"}})),Error::File(s) if s=="decode decode_failed")
    );
    assert!(matches!(
        refusal(&json!({"refusal":{"code":"resource_limit"}})),
        Error::File(s) if s == "too large to check here"
    ));
}
#[test]
fn exit_statuses_are_classified_by_why_a_step_stopped() {
    // Raw wait statuses: a signal is the low bits, an exit code is shifted left by 8.
    let killed = ExitStatus::from_raw(libc::SIGKILL);
    let exit_3 = ExitStatus::from_raw(3 << 8);
    let exit_137 = ExitStatus::from_raw(137 << 8);
    let fine = ExitStatus::from_raw(0);
    assert_eq!(exit_why(&killed, false, false), Some(Why::MemoryLimit));
    assert_eq!(exit_why(&exit_137, false, false), Some(Why::MemoryLimit));
    assert_eq!(exit_why(&exit_3, true, false), Some(Why::MemoryLimit));
    assert_eq!(exit_why(&exit_3, false, false), Some(Why::ToolError));
    // The deadline fired first: killed by us, so time, not memory.
    assert_eq!(exit_why(&killed, false, true), Some(Why::TimeLimit));
    assert_eq!(exit_why(&fine, false, false), None);
    assert_eq!(why_of(&Error::Retry("timeout")), Some(Why::TimeLimit));
    assert_eq!(why_of(&Error::Retry("http")), None);
    assert_eq!(
        why_of(&Error::File("too large to check here".into())),
        Some(Why::MemoryLimit)
    );
    assert_eq!(
        why_of(&Error::File("eval failed".into())),
        Some(Why::ToolError)
    );
    assert_eq!(
        why_of(&Error::File("output limit".into())),
        Some(Why::OutputLimit)
    );
    assert_eq!(why_of(&Error::File("decode decode_failed".into())), None);
}
#[test]
fn a_stopped_large_pair_names_the_step_and_the_reason() {
    let stop = Stop {
        step: Step::Eval,
        why: Why::MemoryLimit,
        size: Some(263_000_000),
    };
    let report = Report::stopped(&stop, Duration::from_secs(3600), "x", "rev");
    assert_eq!(report.status, "fail");
    assert_eq!(
        report.reason,
        "Too big to check for now: SolidCraft ran out of memory reading the 263 MB STEP."
    );
    assert_eq!(report.stopped_step, Some("solidcraft-cli eval"));
    assert_eq!(report.stopped_why, Some("memory_limit"));
    let json = serde_json::to_value(&report).unwrap();
    assert_eq!(json["stopped_why"], "memory_limit");
    // A result with no stopped step does not carry the fields, so an older portal accepts it.
    let plain = serde_json::to_value(Report::new("pass", "ok", "rev")).unwrap();
    assert!(plain.get("stopped_step").is_none() && plain.get("stopped_why").is_none());
    let timed = Stop {
        step: Step::Convert,
        why: Why::TimeLimit,
        size: Some(68_000_000),
    };
    assert_eq!(
        timed.reason(Duration::from_secs(3600)),
        "Too big to check for now: cadmpeg did not finish converting the 68 MB design file to STEP within 1 hour."
    );
    // A tool error keeps the reason the worker already had.
    let error = Stop {
        step: Step::Check,
        why: Why::ToolError,
        size: None,
    };
    let report = Report::stopped(&error, Duration::from_secs(60), "convert failed", "rev");
    assert_eq!(report.reason, "convert failed");
    assert_eq!(report.stopped_step, Some("cadmpeg check"));
    assert_eq!(report.stopped_why, Some("tool_error"));
}
#[tokio::test]
async fn a_killed_tool_is_recorded_against_the_step_that_was_running() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let config = Config {
        cadmpeg: "/bin/sh".into(),
        renderer: "/bin/sh".into(),
        scratch: scratch.0.clone(),
        state: scratch.0.clone(),
        timeout: Duration::from_secs(2),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: true,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    fs::write(scratch.0.join("measure.step"), vec![0u8; 3_000_000]).unwrap();
    set_running(&config, Step::Eval, &scratch.0.join("measure.step"));
    let error = invoke(&config, &scratch.0, &["-c", "kill -KILL $$"])
        .await
        .unwrap_err();
    let stop = Stop::of(&config, &error).unwrap();
    assert_eq!(
        (stop.step, stop.why, stop.size),
        (Step::Eval, Why::MemoryLimit, Some(3_000_000))
    );
}
#[test]
fn scratch_is_private_and_removed() {
    use std::os::unix::fs::PermissionsExt;
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let actual = root.0.join("actual");
    fs::create_dir(&actual).unwrap();
    let alias = root.0.join("alias");
    std::os::unix::fs::symlink(&actual, &alias).unwrap();
    let s = Scratch::new(&alias).unwrap();
    let path = s.0.clone();
    assert_eq!(path.parent(), Some(actual.as_path()));
    assert_eq!(
        fs::metadata(&path).unwrap().permissions().mode() & 0o777,
        0o700
    );
    drop(s);
    assert!(!path.exists());
}

#[tokio::test]
async fn child_limits_output_and_deadlines() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let mut config = Config {
        cadmpeg: "/bin/sh".into(),
        renderer: "/bin/sh".into(),
        scratch: env::temp_dir(),
        state: scratch.0.clone(),
        timeout: Duration::from_secs(1),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    let (ok, out) = invoke(&config, &scratch.0, &["-c", "ulimit -v; ps -o ni= -p $$; test \"$PWD\" = \"$HOME\"; test \"$PWD\" = \"$TMPDIR\"; test -z \"$FIXTURE_CHECK_TOKEN_FILE\""]).await.unwrap();
    assert!(ok);
    let text = String::from_utf8(out).unwrap();
    let nums: Vec<_> = text.split_whitespace().collect();
    let priority = unsafe { libc::getpriority(libc::PRIO_PROCESS, 0) }.max(10);
    assert_eq!(nums, ["1228800", &priority.to_string()]);
    // The large-file worker's sandbox: the tool can write only its scratch folder and has its own
    // network namespace. Only where bubblewrap can make namespaces (not in CI containers).
    if bwrap_works() {
        config.sandbox = true;
        let (ok, net) = invoke(
            &config,
            &scratch.0,
            &[
                "-c",
                "touch writable && ! touch ../must-not-write; readlink /proc/self/ns/net",
            ],
        )
        .await
        .unwrap();
        assert!(ok);
        assert!(scratch.0.join("writable").is_file());
        assert!(!scratch.0.parent().unwrap().join("must-not-write").exists());
        assert_ne!(
            String::from_utf8(net).unwrap().trim(),
            fs::read_link("/proc/self/ns/net")
                .unwrap()
                .to_str()
                .unwrap()
        );
        config.sandbox = false;
    }
    let (ok, log) = invoke(&config, &scratch.0, &["-c", "head -c 5000000 /dev/zero"])
        .await
        .unwrap();
    assert!(ok);
    assert!(log.len() <= LOG_CAP + 32);
    assert!(log
        .windows(b"[output omitted]".len())
        .any(|w| w == b"[output omitted]"));
    config.timeout = Duration::from_millis(100);
    let start = Instant::now();
    assert!(matches!(
        invoke(&config, &scratch.0, &["-c", "sleep 30"]).await,
        Err(Error::Retry("timeout"))
    ));
    assert!(start.elapsed() < Duration::from_secs(3));
}

#[test]
fn retries_persist_and_stop_at_three() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let mut pair: Pair = serde_json::from_value(json!({"id":42,"native_ext":"prt",
        "native_sha256":"abc","native_size":3,"has_step":false}))
    .unwrap();
    for count in 1..=3 {
        let mut state = RetryState::load(&scratch.0).unwrap();
        let report = state.retry(&pair, "timeout", "test").unwrap();
        assert_eq!(report.metrics["requeues"], f64::from(count));
        assert_eq!(report.status, if count == 3 { "large" } else { "new" });
        assert_eq!(
            report.reason,
            if count == 3 {
                "timed out 3 times".into()
            } else {
                format!("requeued {count}/3: timeout")
            }
        );
    }
    let mut state = RetryState::load(&scratch.0).unwrap();
    assert_eq!(
        state.retry(&pair, "timeout", "test").unwrap().status,
        "large"
    );
    pair.native_sha256 = "changed".into();
    assert_eq!(state.count(&pair), 0);
    assert_eq!(
        state.retry(&pair, "http", "test").unwrap().reason,
        "requeued 1/3: http"
    );
    pair.id += 1;
    assert_eq!(state.count(&pair), 0);
}

#[tokio::test]
async fn memory_failures_are_terminal() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let config = Config {
        cadmpeg: "/bin/sh".into(),
        renderer: "/bin/sh".into(),
        scratch: scratch.0.clone(),
        state: scratch.0.clone(),
        timeout: Duration::from_secs(2),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    for script in [
        "kill -KILL $$",
        "echo 'memory allocation of 123 bytes failed SECRET/PATH' >&2; exit 1",
    ] {
        assert!(matches!(invoke(&config, &scratch.0, &["-c", script]).await,
            Err(Error::File(s)) if s == "too large to check here"));
    }
    for code in ["resource_limit", "out_of_memory", "allocation_failed"] {
        assert!(matches!(refusal(&json!({"refusal":{"code":code}})),
            Error::File(s) if s == "too large to check here"));
    }
}

#[test]
fn tessellated_step_verdict_and_bounded_fallback() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("reference.step");
    let text = include_str!("../../../tests/fixtures/tessellated.step");
    fs::write(&path, text).unwrap();
    assert!(mesh_only_step(&path).unwrap());
    let native = sample();
    let (check, mut measure) = reports();
    measure["measure"]["document"] = json!({"bodies":0,"faces":0});
    let step = parse(&check, &measure).unwrap();
    assert_eq!(
        verdict(&native, Some(&step)),
        ("partial", TESSELLATED_REASON.into())
    );
    let mut report = Report::new("partial", TESSELLATED_REASON, "test");
    report.add("native", &native);
    report.add("step", &step);
    assert_eq!(report.metrics["native_bodies"], 1.);
    assert_eq!(report.metrics["step_bodies"], 0.);
    assert_eq!(
        verdict(&native, Some(&native)),
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)".into()
        )
    );

    for entity in [
        "TESSELLATED_SOLID",
        "COMPLEX_TRIANGULATED_FACE",
        "FACETED_BREP",
    ] {
        fs::write(&path, text.replace("TESSELLATED_SHELL", entity)).unwrap();
        assert!(mesh_only_step(&path).unwrap(), "{entity}");
    }
    for text in [
        "unreadable STEP".to_owned(),
        text.replace("#3=", "#4=MANIFOLD_SOLID_BREP('',#9);\n#3="),
        text.replace("DATA;", "/* DATA; #9=TRIANGULATED_FACE(); ENDSEC; */ DATA;")
            .replace("#2=TRIANGULATED_FACE", "#2=UNKNOWN")
            .replace("#3=TESSELLATED_SHELL", "#3=UNKNOWN"),
        text.replace("#2=TRIANGULATED_FACE", "#2=UNKNOWN")
            .replace("#3=TESSELLATED_SHELL", "#3=UNKNOWN")
            .replace("synthetic triangle", "TESSELLATED_SOLID(ignored)"),
        text.replace(
            "ENDSEC;\nEND-ISO",
            &format!("{}ENDSEC;\nEND-ISO", " ".repeat(STEP_SCAN_CAP)),
        ),
    ] {
        fs::write(&path, text).unwrap();
        assert!(!mesh_only_step(&path).unwrap());
    }
}

#[test]
fn optional_step_schema_is_input_only() {
    for extra in [json!({}), json!({"step_schema":"AP242"})] {
        let mut value = json!({"id":1,"native_ext":"prt","native_sha256":"abc",
            "native_size":3,"has_step":true});
        value
            .as_object_mut()
            .unwrap()
            .extend(extra.as_object().unwrap().clone());
        let _: Pair = serde_json::from_value(value).unwrap();
    }
    let report = serde_json::to_value(Report::new("partial", TESSELLATED_REASON, "test")).unwrap();
    assert!(report.get("step_schema").is_none());
}

#[test]
fn formats_without_a_geometry_reader_are_not_checkable_yet() {
    let pair: Pair =
        serde_json::from_value(json!({"id":1,"native_ext":"prt","native_sha256":"abc",
        "native_size":3,"has_step":false,"program":"Creo"}))
        .unwrap();
    assert!(geometry_optional(&pair.program));
    for ext in ["sldasm", "asm", "catproduct"] {
        assert!(no_reader(ext));
    }
    for (ext, program) in [
        ("prt", "Creo View"),
        ("sat", "ACIS"),
        ("iges", "IGES"),
        ("ipt", "Inventor"),
    ] {
        assert!(!no_reader(ext));
        assert!(!geometry_optional(program));
    }
    let report =
        serde_json::to_value(Report::new("partial", NOT_CHECKABLE_REASON, "test")).unwrap();
    assert_eq!(report["reason"], NOT_CHECKABLE_REASON);
}

#[test]
fn pair_reports_keep_native_metrics_and_unreadable_reason() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("reference.step");
    let native = sample();
    let (check, mut measure) = reports();
    measure["measure"]["document"] = json!({"bodies":0,"faces":0});
    fs::write(
        &path,
        include_str!("../../../tests/fixtures/tessellated.step"),
    )
    .unwrap();
    for step in [
        Ok(parse(&check, &measure).unwrap()),
        Err(Error::File("decode refused".into())),
    ] {
        let report = pair_report(&native, Some(step), &path, "test").unwrap();
        assert_eq!(report.status, "partial");
        assert_eq!(report.reason, TESSELLATED_REASON);
        assert_eq!(report.metrics["native_volume_mm3"], 1000.);
    }
    fs::write(&path, "truly unreadable STEP").unwrap();
    let report = pair_report(
        &native,
        Some(Err(Error::File("decode decode_failed".into()))),
        &path,
        "test",
    )
    .unwrap();
    assert_eq!(report.status, "partial");
    assert_eq!(report.reason, "STEP unreadable");
    assert_eq!(report.metrics["native_volume_mm3"], 1000.);
    let report = pair_report(&native, Some(Ok(native.clone())), &path, "test").unwrap();
    assert_eq!(report.status, "pass");
    assert_eq!(
        report.reason,
        "reads the same as its STEP reference (bodies, faces, volume, box)"
    );
}

#[test]
fn metric_keys_match_portal_contract() {
    let mut report = Report::new("pass", "test", "test");
    for prefix in ["native", "step"] {
        report.add(prefix, &sample());
        for suffix in [
            "bodies",
            "faces",
            "volume_mm3",
            "bbox_x_mm",
            "bbox_y_mm",
            "bbox_z_mm",
        ] {
            assert!(report.metrics.contains_key(&format!("{prefix}_{suffix}")));
        }
        for old in ["bbox_dx", "bbox_dy", "bbox_dz"] {
            assert!(!report.metrics.contains_key(&format!("{prefix}_{old}")));
        }
        assert_eq!(report.metrics[&format!("{prefix}_bbox_x_mm")], 10.);
        assert!(report
            .metrics
            .contains_key(&format!("{prefix}_check_errors")));
    }
    assert!(serde_json::to_value(report).unwrap()["metrics"]
        .as_object()
        .unwrap()
        .values()
        .all(Value::is_number));
}

#[test]
fn png_validation_bounds_and_dimensions() {
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    png.extend_from_slice(&13_u32.to_be_bytes());
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&1200_u32.to_be_bytes());
    png.extend_from_slice(&800_u32.to_be_bytes());
    png.extend_from_slice(&[8, 2, 0, 0, 0, 0, 0, 0, 0]);
    assert!(valid_png(&png));
    for index in [0, 8, 12, 16, 20] {
        let mut bad = png.clone();
        bad[index] ^= 1;
        assert!(!valid_png(&bad));
    }
    for length in 0..33 {
        assert!(!valid_png(&png[..length]));
    }
    png.resize(PNG_CAP, 0);
    assert!(valid_png(&png));
    png.push(0);
    assert!(!valid_png(&png));
}

/// Runs `f` until a just-written test script can be executed. Tests run in parallel threads, and a
/// child forked by another test briefly inherits the script's write descriptor (fork happens before
/// that child's exec closes it), so exec can fail with "Text file busy" for a moment. The code
/// under test reports that as `Retry("io")`; retry it here, bounded, and return anything else.
async fn settled<T, F, Fut>(mut f: F) -> Result<T>
where
    F: FnMut() -> Fut,
    Fut: std::future::Future<Output = Result<T>>,
{
    let wait = test_wait::Wait::new("test script to become executable");
    loop {
        match f().await {
            Err(Error::Retry("io")) => wait.poll().await,
            other => return other,
        }
    }
}

#[tokio::test]
async fn preview_child_has_its_own_budget_and_failures_are_optional() {
    use std::os::unix::fs::PermissionsExt;
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let converter = scratch.0.join("converter");
    let renderer = scratch.0.join("renderer");
    fs::write(&converter, "#!/bin/sh\n[ \"$(ulimit -v)\" = 1228800 ] || exit 1\n[ \"$*\" = 'convert native.prt -o preview.step' ] || exit 1\ncp native.prt preview.step\n").unwrap();
    fs::write(&renderer, "#!/bin/sh\n[ \"$(ulimit -v)\" = 2097152 ] || exit 1\n[ \"$SOLIDCRAFT_GPU\" = cpu ] || exit 1\n[ \"$HOME\" = \"$PWD\" ] && [ \"$TMPDIR\" = \"$PWD\" ] || exit 1\ncp fixture.png preview.png\n").unwrap();
    for path in [&converter, &renderer] {
        fs::set_permissions(path, fs::Permissions::from_mode(0o700)).unwrap();
    }
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    png.extend_from_slice(&13_u32.to_be_bytes());
    png.extend_from_slice(b"IHDR");
    png.extend_from_slice(&1200_u32.to_be_bytes());
    png.extend_from_slice(&800_u32.to_be_bytes());
    png.resize(33, 0);
    fs::write(scratch.0.join("fixture.png"), &png).unwrap();
    fs::write(scratch.0.join("native.prt"), "public synthetic").unwrap();
    let mut config = Config {
        cadmpeg: converter,
        renderer,
        scratch: scratch.0.clone(),
        state: scratch.0.clone(),
        // This is a budget/optional-failure test, not a deadline test (covered by
        // child_limits_output_and_deadlines). The converter only checks its arguments
        // and address-space limit, then copies a fixed 16-byte fixture. Even this
        // finite work needs scheduling time: child() lowers its priority and waits
        // for both exit and pipe EOF. A two-second wall deadline can expire under
        // build load; settled() only retries spawn I/O errors, never timeouts.
        // The renderer independently gets snapshot()'s 120-second budget.
        timeout: Duration::from_secs(30),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    assert_eq!(
        settled(|| preview(&config, &scratch.0, "native.prt", true))
            .await
            .unwrap(),
        png
    );
    assert!(matches!(
        preview(&config, &scratch.0, "native.prt", false).await,
        Err(Error::Retry("empty geometry"))
    ));
    let mut report = Report::new("partial", "test", "test");
    report.add("step", &sample());
    assert_eq!(
        pair_preview(&config, &scratch.0, "native.prt", true, &report)
            .await
            .unwrap()
            .1,
        "native"
    );
    // Fail conversion, then require the renderer to receive reference.step directly.
    config.cadmpeg = "/bin/false".into();
    fs::write(
        &config.renderer,
        "#!/bin/sh\n[ \"$2\" = reference.step ] || exit 1\ncp fixture.png preview.png\n",
    )
    .unwrap();
    for status in ["partial", "fail"] {
        report.status = status.into();
        let (image, source) =
            settled(|| pair_preview(&config, &scratch.0, "native.prt", true, &report))
                .await
                .unwrap();
        assert_eq!(source, "step");
        assert_eq!(image, png);
    }
    report.metrics.insert("step_bodies".into(), 0.);
    assert!(
        pair_preview(&config, &scratch.0, "native.prt", false, &report)
            .await
            .is_err()
    );
    config.cadmpeg = scratch.0.join("converter");
    config.renderer = "/bin/false".into();
    assert!(matches!(
        preview(&config, &scratch.0, "native.prt", true).await,
        Err(Error::Retry("render failed"))
    ));
    config.renderer = scratch.0.join("missing");
    assert!(preview(&config, &scratch.0, "native.prt", true)
        .await
        .is_err());
    assert_eq!(config.memory, 1200 * 1024 * 1024);
}

#[test]
fn sanitized_log_line_formats() {
    assert_eq!(
        run_line("new", 200, 123, 4, 3),
        "fixture-check: list http=200 bytes=123 run status=new seen=4 checked=3"
    );
    for status in ["new", "partial", "fail"] {
        assert_eq!(run_line(status, 200, 12, 0, 0), format!("fixture-check: list http=200 bytes=12 run status={status} seen=0 checked=0 (no rows)"));
    }
    for preview in ["ok", "skipped", "failed (render failed)"] {
        let report = Report::new("partial", TESSELLATED_REASON, "test");
        assert_eq!(pair_line(42, &report, Duration::from_millis(1250), preview), format!("fixture-check: pair #42 -> partial ({TESSELLATED_REASON}) in 1.2s, preview {preview}"));
    }
    let report = Report::new("fail", &"x".repeat(301), "test");
    assert!(pair_line(1, &report, Duration::ZERO, "skipped")
        .contains(&format!("({}) in 0.0s", report.reason)));
    assert_eq!(report.reason.len(), 300);
}

#[tokio::test]
async fn unknown_formats_never_download_or_invoke_a_reader() {
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let config = Config {
        cadmpeg: root.0.join("must-not-run"),
        renderer: root.0.join("must-not-run-renderer"),
        scratch: root.0.clone(),
        state: root.0.clone(),
        timeout: Duration::from_secs(1),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    let portal = Portal {
        download_cap: DOWNLOAD_CAP,
        client: Client::new(),
        base: "http://127.0.0.1:0".into(),
        token: "test".into(),
    };
    for ext in [
        "newformat",
        "",
        "strange-extension",
        "sldasm",
        "par",
        "ad_prt",
    ] {
        // Without a STEP nothing is fetched; with one, only the STEP is (it can be previewed).
        let pair: Pair = serde_json::from_value(json!({"id":1,"native_ext":ext,
            "native_sha256":"abc","native_size":3,"has_step":false}))
        .unwrap();
        let (report, scratch, _, preview) = row(&portal, &config, &pair, "test").await.unwrap();
        assert_eq!(report.status, "unknown");
        let known = ["sldasm", "par", "ad_prt"].contains(&ext);
        assert_eq!(
            report.reason,
            if known { NO_CHECK } else { "unknown format" }
        );
        assert!(!preview);
        assert_eq!(fs::read_dir(&scratch.0).unwrap().count(), 0);
    }
}

#[tokio::test]
async fn native_decode_failure_keeps_step_metrics_and_scratch() {
    use std::os::unix::fs::PermissionsExt;
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let reader = root.0.join("reader");
    fs::write(
        &reader,
        r#"#!/bin/sh
if [ "$1" = convert ]; then
    # A STEP reference must name its output dialect (cadmpeg refuses an unknown source one).
    case "$2" in *.step) [ "$5 $6" = "--to step:ap214" ] || exit 1 ;; esac
    cp "$2" "$4"; exit
fi
if [ "$3" = native.ipt ]; then
    cat refusal.json
    exit 1
fi
cat "$1.json"
"#,
    )
    .unwrap();
    fs::set_permissions(&reader, fs::Permissions::from_mode(0o700)).unwrap();
    fs::write(
        root.0.join("evaluator"),
        "#!/bin/sh\ncp eval_fixture.json \"$4\"\n",
    )
    .unwrap();
    fs::set_permissions(root.0.join("evaluator"), fs::Permissions::from_mode(0o700)).unwrap();
    let config = Config {
        cadmpeg: reader,
        renderer: root.0.join("evaluator"),
        scratch: root.0.clone(),
        state: root.0.clone(),
        timeout: Duration::from_secs(2),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    for (has_step, program, code) in [
        (true, "Inventor", "decode_failed"),
        (false, "Inventor", "decode_failed"),
        (true, "Creo", "decode_failed"),
    ] {
        let scratch = Scratch::new(&root.0).unwrap();
        let path = scratch.0.clone();
        let (check, measure) = reports();
        fs::write(path.join("check.json"), check.to_string()).unwrap();
        fs::write(path.join("measure.json"), measure.to_string()).unwrap();
        fs::write(path.join("eval_fixture.json"), json!({"bodies":[{"volume_mm3":1000,"faces":6,"bbox":{"min":[0,0,0],"max":[10,10,10]}}]}).to_string()).unwrap();
        fs::write(
            path.join("refusal.json"),
            json!({"status":"refused", "refusal":{"stage":"decode","code":code}}).to_string(),
        )
        .unwrap();
        fs::write(path.join("reference.step"), "synthetic STEP").unwrap();
        let pair: Pair = serde_json::from_value(json!({"id":1,"native_ext":"ipt",
            "native_sha256":"abc","native_size":3,"has_step":has_step,"program":program}))
        .unwrap();
        let result = analyze_pair(&config, &pair, scratch, "native.ipt".into(), "test").await;
        if !has_step {
            assert!(matches!(result, Err(Error::File(s)) if s == "decode decode_failed"));
            assert!(!path.exists());
        } else {
            let (report, scratch, name, geometry) = result.unwrap();
            assert_eq!(name, "native.ipt");
            assert!(!geometry);
            assert!(scratch.0.join("reference.step").exists());
            if program == "Creo" {
                assert_eq!(report.status, "partial");
                assert_eq!(report.reason, NOT_CHECKABLE_REASON);
                assert!(report.metrics.is_empty());
            } else {
                assert_eq!(report.status, "fail");
                assert_eq!(report.reason, "decode decode_failed");
                assert_eq!(report.metrics["step_bodies"], 1.);
                assert_eq!(report.metrics["step_volume_mm3"], 1000.);
                assert!(!report.metrics.contains_key("native_bodies"));
            }
        }
    }
}

fn bwrap_works() -> bool {
    let works = std::process::Command::new("bwrap")
        .args([
            "--unshare-net",
            "--unshare-pid",
            "--ro-bind",
            "/",
            "/",
            "--proc",
            "/proc",
            "true",
        ])
        .stderr(std::process::Stdio::null())
        .status()
        .is_ok_and(|s| s.success());
    assert!(
        works || env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref() != Ok("1"),
        "bubblewrap can't create namespaces here, and FIXTURE_CHECK_REQUIRE_BWRAP=1"
    );
    if !works {
        eprintln!("SKIP sandbox: bwrap cannot create namespaces here");
    }
    works
}

#[test]
fn version_probe_reads_the_first_non_empty_stdout_line() {
    assert_eq!(
        first_version_line(b"\n  cadmpeg 0.6.7 \nmore\n").as_deref(),
        Some("cadmpeg 0.6.7")
    );
    assert_eq!(first_version_line(b""), None);
    assert_eq!(first_version_line(b" \n\t\n"), None);
}

// The public-pair worker, with a fake `gh` and a fake clock.
mod public_worker {
    use super::*;
    use crate::public::{check_pair, Checked, Clock, Gh, Request, POLL};
    use std::cell::{Cell, RefCell};

    struct FakeClock {
        now: Cell<Duration>,
        unix: u64,
        sleeps: RefCell<Vec<Duration>>,
    }
    impl FakeClock {
        fn new() -> Self {
            Self {
                now: Cell::new(Duration::ZERO),
                // 2026-11-24T21:41:00Z
                unix: 1_795_556_460,
                sleeps: RefCell::new(Vec::new()),
            }
        }
    }
    impl Clock for FakeClock {
        fn elapsed(&self) -> Duration {
            self.now.get()
        }
        fn unix_now(&self) -> u64 {
            self.unix
        }
        async fn sleep(&self, duration: Duration) {
            self.now.set(self.now.get() + duration);
            self.sleeps.borrow_mut().push(duration);
        }
    }

    /// GitHub as far as the worker sees it. The run finishes after `polls_until_done` run-list calls.
    struct FakeGh {
        calls: RefCell<Vec<Vec<String>>>,
        request: RefCell<String>,
        listed: Cell<u32>,
        polls_until_done: u32,
        result: RefCell<Value>,
        fail_dispatch: bool,
        /// Assets already on the `check-inputs` release, as GitHub lists them.
        on_release: Value,
    }
    impl FakeGh {
        fn new(result: Value) -> Self {
            Self {
                calls: RefCell::new(Vec::new()),
                request: RefCell::new(String::new()),
                listed: Cell::new(0),
                polls_until_done: 1,
                result: RefCell::new(result),
                fail_dispatch: false,
                on_release: json!([]),
            }
        }
        /// Ids of the assets the worker deleted.
        fn deleted(&self) -> Vec<u64> {
            self.calls
                .borrow()
                .iter()
                .filter(|c| c.join(" ").contains("--method DELETE"))
                .filter_map(|c| c.last()?.rsplit('/').next()?.parse().ok())
                .collect()
        }
        fn count(&self, first: &str) -> usize {
            self.calls
                .borrow()
                .iter()
                .filter(|c| c.join(" ").contains(first))
                .count()
        }
    }
    impl Gh for FakeGh {
        async fn run(&self, args: &[String]) -> Result<Vec<u8>> {
            self.calls.borrow_mut().push(args.to_vec());
            let line = args.join(" ");
            let ok = |v: Value| Ok(v.to_string().into_bytes());
            if line.contains("--paginate") {
                return ok(json!([{"id": 7, "tag_name": "check-inputs", "draft": true,
                    "assets": self.on_release.clone()}]));
            }
            if line.contains("--method POST") && line.contains("https://uploads.github.com") {
                let n = self
                    .calls
                    .borrow()
                    .iter()
                    .filter(|c| c.join(" ").contains("uploads.github.com"))
                    .count();
                return ok(json!({"id": 100 + n}));
            }
            if line.contains("--method DELETE") {
                return Ok(Vec::new());
            }
            if args.first().map(String::as_str) == Some("workflow") {
                if self.fail_dispatch {
                    return Err(Error::Retry("gh"));
                }
                let rid = args
                    .iter()
                    .find_map(|a| a.strip_prefix("request_id="))
                    .unwrap_or_default();
                *self.request.borrow_mut() = rid.to_owned();
                return Ok(Vec::new());
            }
            if line.starts_with("run list") {
                self.listed.set(self.listed.get() + 1);
                let done = self.listed.get() >= self.polls_until_done;
                return ok(json!([
                    {"databaseId": 1, "displayTitle": "pair 5 other", "status": "completed", "conclusion": "success"},
                    {"databaseId": 42, "displayTitle": format!("pair 5 {}", self.request.borrow()),
                     "status": if done { "completed" } else { "in_progress" }, "conclusion": null}
                ]));
            }
            if line.starts_with("run download") {
                let dir = args.last().cloned().unwrap_or_default();
                fs::write(
                    Path::new(&dir).join("result.json"),
                    self.result.borrow().to_string(),
                )?;
                let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
                png.extend(13u32.to_be_bytes());
                png.extend(b"IHDR");
                png.extend(1200u32.to_be_bytes());
                png.extend(800u32.to_be_bytes());
                png.resize(33, 0);
                fs::write(Path::new(&dir).join("preview.png"), png)?;
                return Ok(Vec::new());
            }
            Ok(Vec::new())
        }
    }

    const VM_CADMPEG: &str = "cadmpeg 0.4.1 (3f9a1c2d)";
    const VM_SOLIDCRAFT: &str = "solidcraft-cli 0.28.0";
    fn pair() -> Pair {
        Pair {
            id: 5,
            native_ext: "prt".into(),
            native_sha256: "ab".repeat(32),
            native_size: 4,
            has_step: true,
            step_sha256: Some("cd".repeat(32)),
            step_size: Some(4),
            _step_schema: None,
            program: "Synthetic CAD".into(),
            is_test: false,
            consent: "cc0".into(),
            privacy_hit: false,
            privacy_scan: Some(1),
        }
    }
    fn result() -> Value {
        json!({
            "schema": 1, "pair_id": 5, "outcome": "ok", "stopped": null,
            "native_sha256": "AB".repeat(32), "step_sha256": "cd".repeat(32),
            "tools": {"cadmpeg": VM_CADMPEG, "solidcraft_cli": VM_SOLIDCRAFT},
            "steps": [{"step": "native.check", "status": "ok"}],
            "preview": {"file": "preview.png", "source": "native"},
            "report": {"status": "pass", "reason": "reads the same as its STEP reference (bodies, faces, volume, box)", "cadmpeg_rev": "cadmpeg 0.4.1",
                       "metrics": {"native_bodies": 1, "native_volume_mm3": 1000.5}, "losses": ["a.b"],
                       "reader": VM_CADMPEG, "renderer": VM_SOLIDCRAFT}
        })
    }
    async fn check(gh: &FakeGh, clock: &FakeClock, limit: Duration) -> Result<Checked> {
        let scratch = Scratch::new(&std::env::temp_dir()).unwrap();
        let (native, step) = (
            scratch.0.join("native.prt"),
            scratch.0.join("reference.step"),
        );
        fs::write(&native, b"nat!").unwrap();
        fs::write(&step, b"stp!").unwrap();
        let pair = pair();
        let req = Request {
            pair: &pair,
            request_id: "0123456789abcdef".into(),
            native: &native,
            step: Some(&step),
            cadmpeg_rev: "3f9a1c2d".into(),
            solidcraft_version: "v0.28.0".into(),
            vm_cadmpeg: VM_CADMPEG.into(),
            vm_solidcraft: VM_SOLIDCRAFT.into(),
            timeout: Duration::from_secs(1800),
            limit,
        };
        check_pair(gh, clock, &req, &scratch.0).await
    }
    const LIMIT: Duration = Duration::from_secs(3 * 3600);

    #[test]
    fn versions_are_read_from_the_vm_lines() {
        assert_eq!(
            crate::public::hex_rev(VM_CADMPEG).as_deref(),
            Some("3f9a1c2d")
        );
        assert_eq!(crate::public::hex_rev("cadmpeg 0.4.1"), None);
        assert_eq!(
            crate::public::solidcraft_tag(VM_SOLIDCRAFT).as_deref(),
            Some("v0.28.0")
        );
        assert_eq!(crate::public::solidcraft_tag("solidcraft-cli"), None);
    }

    #[tokio::test]
    async fn a_verified_run_gives_the_report_and_removes_the_inputs() {
        let (gh, clock) = (FakeGh::new(result()), FakeClock::new());
        let checked = check(&gh, &clock, LIMIT).await.unwrap();
        let r = &checked.report;
        assert_eq!((r.status.as_str(), r.stopped_step), ("pass", None));
        assert_eq!(r.metrics["native_volume_mm3"], 1000.5);
        assert_eq!(r.reader.as_deref(), Some(VM_CADMPEG));
        assert_eq!(r.renderer.as_deref(), Some(VM_SOLIDCRAFT));
        assert_eq!(
            checked.preview.as_ref().map(|p| p.1.as_str()),
            Some("native")
        );
        let dispatch = gh
            .calls
            .borrow()
            .iter()
            .find(|c| c[0] == "workflow")
            .cloned()
            .unwrap();
        for input in [
            "cadmpeg_rev=3f9a1c2d",
            "solidcraft_version=v0.28.0",
            "timeout_secs=1800",
            "request_id=0123456789abcdef",
            "release_tag=check-inputs",
        ] {
            assert!(dispatch.contains(&input.to_owned()), "{input}");
        }
        assert_eq!(
            (gh.count("uploads.github.com"), gh.count("--method DELETE")),
            (2, 2)
        );
    }

    #[tokio::test]
    async fn polling_is_never_tighter_than_two_minutes() {
        let mut gh = FakeGh::new(result());
        gh.polls_until_done = 4;
        let clock = FakeClock::new();
        check(&gh, &clock, LIMIT).await.unwrap();
        assert_eq!(gh.count("run list"), 4);
        assert!(clock.sleeps.borrow().len() >= 4);
        assert!(clock
            .sleeps
            .borrow()
            .iter()
            .all(|d| *d >= POLL && *d >= Duration::from_secs(120)));
    }

    #[tokio::test]
    async fn a_run_that_outlasts_the_limit_is_cancelled_and_keeps_its_inputs() {
        let mut gh = FakeGh::new(result());
        gh.polls_until_done = u32::MAX;
        let clock = FakeClock::new();
        let outcome = check(&gh, &clock, Duration::from_secs(600)).await;
        assert!(matches!(outcome, Err(Error::Retry("timeout"))));
        assert_eq!(
            (gh.count("run cancel 42"), gh.count("--method DELETE")),
            (1, 0)
        );
        assert!(clock.elapsed() <= Duration::from_secs(600) + POLL);
    }

    #[tokio::test]
    async fn other_files_post_nothing() {
        let mut other = result();
        other["native_sha256"] = json!("00".repeat(32));
        let (gh, clock) = (FakeGh::new(other), FakeClock::new());
        assert!(matches!(
            check(&gh, &clock, LIMIT).await,
            Err(Error::Retry("hash mismatch"))
        ));
        assert_eq!(gh.count("--method DELETE"), 0);
        let mut other = result();
        other["step_sha256"] = Value::Null;
        let gh = FakeGh::new(other);
        assert!(matches!(
            check(&gh, &clock, LIMIT).await,
            Err(Error::Retry("hash mismatch"))
        ));
    }

    #[tokio::test]
    async fn large_public_results_post_only_the_summary() {
        let mut large = result();
        large["raw_geometry"] = json!(vec!["x".repeat(1000); 5000]);
        assert!(serde_json::to_vec(&large).unwrap().len() > 4 * 1024 * 1024);
        let (gh, clock) = (FakeGh::new(large), FakeClock::new());
        let checked = check(&gh, &clock, LIMIT).await.unwrap();
        assert_eq!(checked.report.status, "pass");
        assert!(checked.report.losses.contains("a.b"));
        assert!(serde_json::to_vec(&checked.report).unwrap().len() < STATUS_CAP);
    }

    #[tokio::test]
    async fn tools_that_differ_from_the_vms_post_nothing() {
        for (tool, line) in [
            ("cadmpeg", "cadmpeg 0.4.1 (aaaaaaa)"),
            ("solidcraft_cli", "solidcraft-cli 0.29.0"),
        ] {
            let mut other = result();
            other["tools"][tool] = json!(line);
            let (gh, clock) = (FakeGh::new(other), FakeClock::new());
            assert!(
                matches!(
                    check(&gh, &clock, LIMIT).await,
                    Err(Error::Retry("version mismatch"))
                ),
                "{tool}"
            );
            assert_eq!(gh.count("--method DELETE"), 0);
        }
    }

    #[tokio::test]
    async fn inputs_are_kept_when_the_run_cannot_start() {
        let mut gh = FakeGh::new(result());
        gh.fail_dispatch = true;
        let clock = FakeClock::new();
        assert!(matches!(
            check(&gh, &clock, LIMIT).await,
            Err(Error::Retry("gh"))
        ));
        assert_eq!(
            (gh.count("uploads.github.com"), gh.count("--method DELETE")),
            (2, 0)
        );
        assert_eq!(gh.count("run list"), 0);
    }

    #[tokio::test]
    async fn a_failed_check_keeps_its_inputs_for_a_rerun() {
        let mut other = result();
        other["native_sha256"] = json!("00".repeat(32));
        let (gh, clock) = (FakeGh::new(other), FakeClock::new());
        assert!(check(&gh, &clock, LIMIT).await.is_err());
        assert_eq!(gh.count("uploads.github.com"), 2);
        assert!(gh.deleted().is_empty());
    }

    #[tokio::test]
    async fn a_successful_check_deletes_exactly_its_own_inputs() {
        let (gh, clock) = (FakeGh::new(result()), FakeClock::new());
        check(&gh, &clock, LIMIT).await.unwrap();
        assert_eq!(gh.deleted(), vec![101, 102]);
    }

    #[tokio::test]
    async fn the_cleanup_deletes_failed_inputs_only_after_seven_days() {
        let mut gh = FakeGh::new(result());
        gh.on_release = json!([
            {"id": 11, "name": "pair-9-aa.f3d", "created_at": "2026-11-17T21:40:00Z"},
            {"id": 12, "name": "pair-9-aa-step.step", "created_at": "2026-11-17T21:42:00Z"},
            {"id": 13, "name": "pair-427-82c84f166c3e31d8.f3d", "created_at": "2026-11-24T20:41:00Z"},
            {"id": 14, "name": "pair-8-bb.prt"},
            {"id": 15, "name": "notes.txt", "created_at": "2026-01-01T00:00:00Z"}
        ]);
        let clock = FakeClock::new();
        check(&gh, &clock, LIMIT).await.unwrap();
        // 11: just over 7 days old, 14: no readable date; 12 and 13 are younger; 15 is not ours.
        let mut deleted = gh.deleted();
        deleted.sort_unstable();
        assert_eq!(deleted, vec![11, 14, 101, 102]);
    }

    #[test]
    fn github_timestamps_are_read() {
        let unix = crate::public::unix_of;
        assert_eq!(unix("1970-01-01T00:00:00Z"), Some(0));
        assert_eq!(unix("2026-11-24T21:41:00Z"), Some(1_795_556_460));
        assert_eq!(unix("2024-02-29T12:00:00Z"), Some(1_709_208_000));
        assert_eq!(unix("yesterday"), None);
        assert_eq!(unix("2026-13-01T00:00:00Z"), None);
    }

    #[tokio::test]
    async fn a_step_that_hit_a_limit_is_reported_like_the_large_file_worker() {
        let mut stopped = result();
        stopped["outcome"] = json!("memory_limit");
        stopped["stopped"] = json!("too large to check here");
        stopped["steps"] = json!([
            {"step": "version.cadmpeg", "status": "ok"},
            {"step": "native.check", "status": "ok"},
            {"step": "native.convert", "status": "memory_limit"},
            {"step": "preview.convert", "status": "ok"}
        ]);
        stopped["report"]["status"] = json!("fail");
        stopped["report"]["reason"] = json!("resource limit exceeded on the public runner");
        let (gh, clock) = (FakeGh::new(stopped), FakeClock::new());
        let checked = check(&gh, &clock, LIMIT).await.unwrap();
        let r = &checked.report;
        assert_eq!(
            (r.stopped_step, r.stopped_why),
            (Some("cadmpeg convert"), Some("memory_limit"))
        );
        assert_eq!(r.status, "fail");
        assert!(
            r.reason
                .starts_with("Too big to check for now: cadmpeg ran out of memory converting the"),
            "{}",
            r.reason
        );
        assert_eq!(r.metrics["native_bodies"], 1.);
    }
}

#[test]
fn the_vm_checker_hands_cc0_pairs_to_the_public_runner_and_keeps_private_ones() {
    let pair = |consent: &str, is_test: bool| Pair {
        id: 1,
        native_ext: "prt".into(),
        native_sha256: "a".repeat(64),
        native_size: 1,
        has_step: false,
        step_sha256: None,
        step_size: None,
        _step_schema: None,
        program: "Synthetic CAD".into(),
        is_test,
        consent: consent.into(),
        privacy_hit: false,
        privacy_scan: Some(1),
    };
    // A pair the portal's privacy scan flagged is never handed to the public runner, whatever its consent says.
    let flagged = Pair {
        privacy_hit: true,
        ..pair("cc0", false)
    };
    assert!(!hands_to_public(&flagged));
    // Not scanned yet, or a scan that stopped at a cap, is not released either.
    for scan in [None, Some(2), Some(0)] {
        let unscanned = Pair {
            privacy_scan: scan,
            ..pair("cc0", false)
        };
        assert!(!hands_to_public(&unscanned), "{scan:?}");
    }
    assert!(hands_to_public(&pair("cc0", false)));
    assert!(!hands_to_public(&pair("private", false)));
    assert!(!hands_to_public(&pair("cc0", true)));
    assert!(!hands_to_public(&pair("", false)));
}

// The public worker runs `gh` from a user unit, whose default PATH misses ~/.local/bin; without
// the unit's own PATH every claimed pair failed as a bare "io".
#[test]
fn public_unit_puts_user_bin_on_path() {
    let unit = include_str!("../../../deploy/fixtures-public-check.service");
    assert!(unit
        .lines()
        .any(|l| l.starts_with("Environment=PATH=") && l.contains("%h/.local/bin")));
}

// A timer start that lands while the previous check still runs must be a clean skip, not a failure
// (a bare `flock -n` exits 1 and alerts).
#[test]
fn worker_units_skip_cleanly_when_a_run_is_going() {
    for unit in [
        include_str!("../../../deploy/fixtures-large-check.service"),
        include_str!("../../../deploy/fixtures-public-check.service"),
    ] {
        let start = unit
            .lines()
            .find(|l| l.starts_with("ExecStart="))
            .unwrap_or("");
        assert!(start.starts_with("ExecStart=%h/.local/lib/fixtures-large/fixtures-once "));
    }
    let once = include_str!("../../../deploy/fixtures-once");
    assert!(once.contains("flock -n -E 75") && once.contains("skipped: previous run still going"));
}

#[test]
fn solidworks_checks_exact_geometry_and_typed_sheet_settings() {
    use crate::check::{solidworks as sw, Expect, Verdict};
    let dump = json!({"model":{"features":[
        {"id":"sheet","definition":{"kind":"Sheet-Metal"}},
        {"id":"raw","definition":{"kind":"Sheet-Metal"}},
        {"id":"bend","definition":{"kind":"EdgeBend"},"suppressed":true}],
        "parameters":[
        {"owner":"sheet","name":"Thickness","value":{"kind":"integer","value":2}},
        {"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}},
        {"owner":"sheet","name":"D2","value":{"kind":"real","value":0.44}},
        {"owner":"raw","name":"D1","value":{"kind":"real","value":0.00074}},
        {"owner":"bend","name":"D1","value":{"kind":"length","value":1}}]}});
    let mut r = sw::Readings {
        sheet: sw::read_sheet(&dump),
        ..Default::default()
    };
    assert_eq!(r.sheet.bend_radius, Some(0.74));
    sw::read_measure(
        &json!({"status":"ok","measure":{"document":{"bodies":1,"faces":6,
        "closed_volume":{"status":"measured","value":12000,"unit":"mm3"},
        "bbox":{"status":"measured","unit":"mm","min":{"x":0,"y":0,"z":0},"max":{"x":100,"y":60,"z":2}}}}}),
        &mut r,
    );
    let e: Expect = serde_json::from_value(json!({"volume":12000,"bbox":[[0,0,0],[100,60,2]],
        "solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44}}))
    .unwrap();
    let judge = |r: &sw::Readings| sw::judge("S01a", r, Some(&e), 1, &Default::default());
    let (v, _, notes) = judge(&r);
    assert_eq!(v, Verdict::Mismatch);
    assert!(notes.iter().any(|n| n.contains("bend radius is 0.74 mm")));
    r.sheet.bend_radius = Some(1.0);
    assert_eq!(judge(&r).0, Verdict::Match);
    r.volume = Some(12002.0);
    assert_eq!(judge(&r).0, Verdict::Mismatch, "existing volume tolerance");
    r.volume = None;
    assert_eq!(judge(&r).0, Verdict::Unchecked);
    assert!(judge(&r).1.contains("volume"));
    r.sheet.thickness = Some(3.0);
    assert_eq!(
        judge(&r).0,
        Verdict::Mismatch,
        "a known mismatch beats missing volume"
    );
    assert!(r.measured().is_none());
    let restored: sw::Readings = serde_json::from_str(&serde_json::to_string(&r).unwrap()).unwrap();
    assert_eq!(restored.sheet.thickness, Some(3.0));

    let mut flange = dump.clone();
    flange["model"]["features"][2]["suppressed"] = json!(false);
    assert_eq!(
        sw::read_sheet(&flange).bend_radius,
        Some(1.0),
        "bend overrides default"
    );
}

#[test]
fn solidworks_unavailable_measurements_stay_absent() {
    use crate::check::solidworks as sw;
    for volume in [
        json!({"status":"unavailable","reason":"volume.shell-open"}),
        json!({"status":"measured","value":0,"unit":"mm3"}),
        json!({"status":"measured","value":-1,"unit":"mm3"}),
        json!({"status":"measured","value":123,"unit":"m3"}),
    ] {
        let mut r = sw::Readings::default();
        sw::read_measure(
            &json!({"status":"ok","measure":{"document":{"bodies":1,
            "closed_volume":volume,"bbox":{"status":"measured","unit":"mm",
            "min":{"x":0,"y":0,"z":0},"max":{"x":1,"y":2,"z":3}}}}}),
            &mut r,
        );
        assert_eq!(r.volume, None);
        assert_eq!(r.bbox, Some([[0., 0., 0.], [1., 2., 3.]]));
        assert!(r.measured().is_none());
    }
}

#[test]
fn solidworks_decode_uses_native_measure_with_stderr_separate() {
    use std::os::unix::fs::PermissionsExt;
    if !bwrap_works() {
        return;
    }
    let root = Scratch::new(&env::temp_dir()).unwrap();
    let reader = root.0.join("reader");
    fs::write(
        &reader,
        r#"#!/bin/sh
case "$1" in
 dump) cp dump_fixture.json dump.json;;
 measure) echo 'decoder warning' >&2; cat measure_fixture.json;;
 *) exit 2;;
esac
"#,
    )
    .unwrap();
    fs::set_permissions(&reader, fs::Permissions::from_mode(0o700)).unwrap();
    fs::write(root.0.join("dump_fixture.json"), json!({"units":{"length":"millimeter"},"model":{
        "features":[{"id":"sheet","definition":{"kind":"operation","value":{"kind":"native","value":{"kind":"Sheet-Metal"}}}}],
        "parameters":[{"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}}]}}).to_string()).unwrap();
    fs::write(root.0.join("measure_fixture.json"), json!({"status":"ok","measure":{"document":{
        "bodies":1,"faces":6,"closed_volume":{"status":"measured","value":6000,"unit":"mm3"},
        "bbox":{"status":"measured","unit":"mm","min":{"x":-10,"y":-15,"z":0},"max":{"x":10,"y":15,"z":10}}}}}).to_string()).unwrap();
    let input = root.0.join("synthetic.sldprt");
    fs::write(&input, b"synthetic input").unwrap();
    let tools = check::Tools {
        cadmpeg_inventor: reader.clone(),
        cadmpeg_f3d: reader,
        solidcraft_cli: root.0.join("unused"),
        timeout_secs: 5,
    };
    let (r, log) = check::solidworks::decode(&tools, &input, &root.0).unwrap();
    assert_eq!(r.measured().unwrap().volume, 6000.0);
    assert_eq!(r.sheet.bend_radius, Some(0.74));
    assert!(log.contains("decoder warning"));
    let old: check::Outcome =
        serde_json::from_value(json!({"verdict":"unchecked","summary":"by hand",
        "notes":[],"measured":null,"internal":""}))
        .unwrap();
    assert!(old.solidworks.is_none());
}

#[test]
fn solidworks_conservative_box_cannot_make_a_false_mismatch() {
    let mut r = check::solidworks::Readings::default();
    check::solidworks::read_measure(
        &json!({"status":"ok","measure":{"document":{"bodies":1,
        "closed_volume":{"status":"measured","unit":"mm3","value":100},
        "bbox":{"status":"measured","unit":"mm","kind":"conservative",
            "min":{"x":0,"y":0,"z":-2},"max":{"x":10,"y":10,"z":12},
            "boundary":{"min":{"x":0,"y":0,"z":0},"max":{"x":10,"y":10,"z":10}}}}}}),
        &mut r,
    );
    assert_eq!(r.volume, Some(100.0));
    assert_eq!(r.bbox, None);
}

#[test]
fn solidworks_sheet_overrides_do_not_use_stale_or_untyped_dimensions() {
    use crate::check::solidworks as sw;
    let dump = json!({"model":{"features":[
        {"id":"sheet","definition":{"kind":"Sheet-Metal"}},
        {"id":"flange","definition":{"kind":"Edge-Flange"}},
        {"id":"bend","definition":{"kind":"EdgeBend"}}],"parameters":[
        {"owner":"sheet","name":"Thickness","value":{"kind":"integer","value":2}},
        {"owner":"sheet","name":"D7","value":{"kind":"real","value":0.003}},
        {"owner":"sheet","name":"D2","value":{"kind":"real","value":0.44}},
        {"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}},
        {"owner":"flange","name":"D1","value":{"kind":"length","value":1}},
        {"owner":"flange","name":"D2","expression":"0.44","value":null},
        {"owner":"bend","name":"D1","value":{"kind":"integer","value":30}},
        {"owner":"bend","name":"D2","value":{"kind":"integer","value":10}}]}});
    let sheet = sw::read_sheet(&dump);
    assert_eq!(sheet.thickness, None);
    assert_eq!(sheet.bend_radius, Some(1.0));
    assert_eq!(sheet.k_factor, Some(0.44));
    let mut r = sw::Readings {
        sheet,
        ..Default::default()
    };
    sw::read_measure(
        &json!({"status":"ok","measure":{"document":{"bodies":1,"faces":6,
        "closed_volume":{"status":"measured","value":18000,"unit":"mm3"},
        "bbox":{"status":"measured","unit":"mm","min":{"x":0,"y":0,"z":0},"max":{"x":100,"y":60,"z":3}}}}}),
        &mut r,
    );
    assert_eq!(r.sheet.thickness, Some(3.0));
}

#[test]
fn solidworks_does_not_compare_a_partial_sum_as_the_whole_part() {
    let mut r = check::solidworks::Readings::default();
    check::solidworks::read_measure(
        &json!({"status":"ok","measure":{
        "bodies":[{"kind":"solid","volume":{"status":"measured"}},
            {"kind":"solid","volume":{"status":"unavailable"}}],
        "document":{"bodies":2,"closed_volume":{"status":"measured","unit":"mm3","value":100}}}}),
        &mut r,
    );
    assert_eq!(r.volume, None);
}

#[test]
fn solidworks_a_visible_wrong_bend_is_not_hidden_by_other_bends() {
    use crate::check::{solidworks as sw, Expect, Verdict};
    let mut r: sw::Readings = serde_json::from_value(json!({"volume":null,"bbox":null,"bodies":1,"faces":0,
        "sheet":{"thickness":2,"bend_radius":null,"k_factor":null,"bend_radii":[1,2],"k_factors":[0.44,0.3]}})).unwrap();
    let e: Expect = serde_json::from_value(
        json!({"solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44}}),
    )
    .unwrap();
    let (verdict, _, notes) = sw::judge("S03a", &r, Some(&e), 1, &Default::default());
    assert_eq!(verdict, Verdict::Mismatch);
    assert!(notes.iter().any(|n| n.contains("bend radius is 2")));
    assert!(notes.iter().any(|n| n.contains("K-factor is 0.3")));
    r.sheet.bend_radii = vec![0.99, 1.01];
    r.sheet.k_factors = vec![0.43999, 0.44001];
    assert_eq!(
        sw::judge("S03a", &r, Some(&e), 1, &Default::default()).0,
        Verdict::Match
    );
    r.sheet.k_factor_incomplete = true;
    assert_eq!(
        sw::judge("S03a", &r, Some(&e), 1, &Default::default()).0,
        Verdict::Unchecked
    );
}

#[tokio::test]
async fn reports_spool_with_fixed_buffers_and_stop_at_the_disk_cap() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("report.json");
    // The reader refuses large read requests: spooling must use a fixed-size buffer.
    struct Chunks(u64);
    impl tokio::io::AsyncRead for Chunks {
        fn poll_read(
            mut self: std::pin::Pin<&mut Self>,
            _: &mut std::task::Context<'_>,
            buf: &mut tokio::io::ReadBuf<'_>,
        ) -> std::task::Poll<std::io::Result<()>> {
            assert!(buf.remaining() <= 8192);
            let n = (self.0 as usize).min(buf.remaining());
            buf.put_slice(&[b' '; 8192][..n]);
            self.0 -= n as u64;
            std::task::Poll::Ready(Ok(()))
        }
    }
    let head = spool(Chunks(5 * 1024 * 1024), &path, REPORT_DISK_CAP)
        .await
        .unwrap();
    assert_eq!(head.len(), LOG_CAP);
    assert_eq!(fs::metadata(&path).unwrap().len(), 5 * 1024 * 1024);
    // A small injected cap exercises the same boundary without writing half a GiB.
    let error = spool(Chunks(16385), &path, 16384).await.unwrap_err();
    assert_eq!(why_of(&error), Some(Why::OutputLimit));
    assert!(fs::metadata(&path).unwrap().len() <= 16384);
    let file = fs::File::create(&path).unwrap();
    file.set_len(REPORT_DISK_CAP + 1).unwrap();
    assert_eq!(
        why_of(&summary::read(&path, REPORT_DISK_CAP).unwrap_err()),
        Some(Why::OutputLimit)
    );
}

#[test]
fn report_parser_summarizes_large_arrays_and_ignores_geometry() {
    use std::io::Write;
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("report.json");
    let mut file = std::io::BufWriter::new(fs::File::create(&path).unwrap());
    write!(file, "{{\"check_report\":{{\"findings\":[").unwrap();
    for i in 0..100_000 {
        if i > 0 {
            write!(file, ",").unwrap();
        }
        write!(
            file,
            "{{\"severity\":\"warning\",\"message\":\"discard this diagnostic text\"}}"
        )
        .unwrap();
    }
    write!(file, "]}}}}").unwrap();
    file.flush().unwrap();
    assert!(fs::metadata(&path).unwrap().len() > 4 * 1024 * 1024);
    let check = summary::read(&path, REPORT_DISK_CAP).unwrap();
    assert!(serde_json::to_vec(&check).unwrap().len() < 200);
    let (_, measure) = reports();
    assert_eq!(parse(&check, &measure).unwrap().warnings, 100_000.);

    fs::write(&path, serde_json::to_vec(&json!({"bodies":[
        {"faces":6,"volume_mm3":1000,"bbox":{"min":[0,0,0],"max":[10,10,10]},"triangles":["discard"]},
        {"faces":8,"volume_mm3":2000,"bbox":{"min":[-1,0,0],"max":[10,10,10]}}
    ]})).unwrap()).unwrap();
    let eval = summary::read(&path, REPORT_DISK_CAP).unwrap();
    assert!(eval.get("bodies").is_none());
    let measured = parse(&check, &eval_measure(&eval).unwrap()).unwrap();
    assert_eq!(measured.bodies, 2.);
    assert_eq!(measured.faces, 14.);
    assert_eq!(measured.volume, Some(3000.));
    assert_eq!(measured.bbox, Some([11., 10., 10.]));
}

#[tokio::test]
async fn disk_limits_stop_tools_and_include_nested_scratch_files() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let config = Config {
        cadmpeg: "/bin/sh".into(),
        renderer: "/bin/sh".into(),
        scratch: env::temp_dir(),
        state: scratch.0.clone(),
        timeout: Duration::from_secs(1),
        memory: 1200 * 1024 * 1024,
        cap: 20,
        recheck: false,
        large: false,
        public: false,
        handoff: false,
        sandbox: false,
        running: Default::default(),
    };
    let error = invoke(&config, &scratch.0, &["-c", "kill -XFSZ $$"])
        .await
        .unwrap_err();
    assert_eq!(why_of(&error), Some(Why::OutputLimit));
    fs::create_dir(scratch.0.join("nested")).unwrap();
    fs::File::create(scratch.0.join("nested/huge"))
        .unwrap()
        .set_len(SCRATCH_DISK_CAP + 1)
        .unwrap();
    let error = watch_disk(&scratch.0).await.unwrap_err();
    assert_eq!(why_of(&error), Some(Why::OutputLimit));
}

#[test]
fn report_parser_bounds_individual_tokens_and_retained_fields() {
    let scratch = Scratch::new(&env::temp_dir()).unwrap();
    let path = scratch.0.join("report.json");
    fs::write(
        &path,
        format!("{{\"unused\":\"{}\"}}", "x".repeat(1024 * 1024 + 1)),
    )
    .unwrap();
    assert_eq!(
        why_of(&summary::read(&path, REPORT_DISK_CAP).unwrap_err()),
        Some(Why::OutputLimit)
    );
    // Unknown geometry is skipped, even when it contains thousands of objects.
    fs::write(
        &path,
        format!(
            "{{\"geometry\":[{}],\"check_report\":{{\"findings\":[]}}}}",
            vec![r#"{"faces":999,"bbox":{"min":[1,2,3]}}"#; 10000].join(",")
        ),
    )
    .unwrap();
    let value = summary::read(&path, REPORT_DISK_CAP).unwrap();
    assert!(value.get("geometry").is_none());
    assert!(serde_json::to_vec(&value).unwrap().len() < 200);
}

#[test]
fn solidworks_checks_exact_geometry_and_typed_sheet_settings_v11() {
    use crate::check::{solidworks as sw, Expect, Verdict};
    let dump = json!({"model":{"features":[
        {"id":"sheet","definition":{"kind":"Sheet-Metal"}},
        {"id":"raw","definition":{"kind":"Sheet-Metal"}},
        {"id":"bend","definition":{"kind":"EdgeBend"},"suppressed":true}],
        "parameters":[
        {"owner":"sheet","name":"Thickness","value":{"kind":"integer","value":2}},
        {"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}},
        {"owner":"sheet","name":"D2","value":{"kind":"real","value":0.44}},
        {"owner":"raw","name":"D1","value":{"kind":"real","value":0.00074}},
        {"owner":"bend","name":"D1","value":{"kind":"length","value":1}}]}});
    let mut r = sw::Readings {
        sheet: sw::read_sheet(&check::solidworks::v11_dump(dump.clone())),
        ..Default::default()
    };
    assert_eq!(r.sheet.bend_radius, Some(0.74));
    sw::read_measure(
        &json!({"status":"ok","measure":{"document":{"bodies":1,"faces":6,
        "closed_volume":{"status":"measured","value":12000,"unit":"mm3"},
        "bbox":{"status":"measured","unit":"mm","min":{"x":0,"y":0,"z":0},"max":{"x":100,"y":60,"z":2}}}}}),
        &mut r,
    );
    let e: Expect = serde_json::from_value(json!({"volume":12000,"bbox":[[0,0,0],[100,60,2]],
        "solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44}}))
    .unwrap();
    let judge = |r: &sw::Readings| sw::judge("S01a", r, Some(&e), 1, &Default::default());
    let (v, _, notes) = judge(&r);
    assert_eq!(v, Verdict::Mismatch);
    assert!(notes.iter().any(|n| n.contains("bend radius is 0.74 mm")));
    r.sheet.bend_radius = Some(1.0);
    assert_eq!(judge(&r).0, Verdict::Match);
    r.volume = Some(12002.0);
    assert_eq!(judge(&r).0, Verdict::Mismatch, "existing volume tolerance");
    r.volume = None;
    assert_eq!(judge(&r).0, Verdict::Unchecked);
    assert!(judge(&r).1.contains("volume"));
    r.sheet.thickness = Some(3.0);
    assert_eq!(
        judge(&r).0,
        Verdict::Mismatch,
        "a known mismatch beats missing volume"
    );
    assert!(r.measured().is_none());
    let restored: sw::Readings = serde_json::from_str(&serde_json::to_string(&r).unwrap()).unwrap();
    assert_eq!(restored.sheet.thickness, Some(3.0));

    let mut flange = dump.clone();
    flange["model"]["features"][2]["suppressed"] = json!(false);
    assert_eq!(
        sw::read_sheet(&check::solidworks::v11_dump(flange.clone())).bend_radius,
        Some(1.0),
        "bend overrides default"
    );
}

#[test]
fn solidworks_sheet_overrides_do_not_use_stale_or_untyped_dimensions_v11() {
    use crate::check::solidworks as sw;
    let dump = json!({"model":{"features":[
        {"id":"sheet","definition":{"kind":"Sheet-Metal"}},
        {"id":"flange","definition":{"kind":"Edge-Flange"}},
        {"id":"bend","definition":{"kind":"EdgeBend"}}],"parameters":[
        {"owner":"sheet","name":"Thickness","value":{"kind":"integer","value":2}},
        {"owner":"sheet","name":"D7","value":{"kind":"real","value":0.003}},
        {"owner":"sheet","name":"D2","value":{"kind":"real","value":0.44}},
        {"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}},
        {"owner":"flange","name":"D1","value":{"kind":"length","value":1}},
        {"owner":"flange","name":"D2","expression":"0.44","value":null},
        {"owner":"bend","name":"D1","value":{"kind":"integer","value":30}},
        {"owner":"bend","name":"D2","value":{"kind":"integer","value":10}}]}});
    let sheet = sw::read_sheet(&check::solidworks::v11_dump(dump.clone()));
    assert_eq!(sheet.thickness, None);
    assert_eq!(sheet.bend_radius, Some(1.0));
    assert_eq!(sheet.k_factor, Some(0.44));
    let mut r = sw::Readings {
        sheet,
        ..Default::default()
    };
    sw::read_measure(
        &json!({"status":"ok","measure":{"document":{"bodies":1,"faces":6,
        "closed_volume":{"status":"measured","value":18000,"unit":"mm3"},
        "bbox":{"status":"measured","unit":"mm","min":{"x":0,"y":0,"z":0},"max":{"x":100,"y":60,"z":3}}}}}),
        &mut r,
    );
    assert_eq!(r.sheet.thickness, Some(3.0));
}

#[test]
fn recheck_budget_stops_at_deadline_and_preserves_remaining_work() {
    let start = Instant::now();
    let budget = RecheckBudget {
        start,
        limit: Duration::from_secs(7 * 3600),
    };
    assert!(!budget.expired(start));
    assert!(!budget.expired(start + budget.limit - Duration::from_nanos(1)));
    assert!(budget.expired(start + budget.limit));
    assert!(budget.expired(start + budget.limit + Duration::from_secs(240)));

    // Each item finishes before the next budget check; the suffix stays stale for tomorrow.
    let ids = [10, 20, 30];
    let mut completed = Vec::new();
    let mut now = start;
    for id in ids {
        if budget.expired(now) {
            break;
        }
        completed.push(id);
        now += budget.limit;
    }
    assert_eq!(completed, [10]);
    assert_eq!(&ids[completed.len()..], &[20, 30]);
}
