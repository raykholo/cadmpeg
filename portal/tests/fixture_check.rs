//! Exercise the deployed binary with HTTP and a real child process, without CAD data.
#[path = "../src/test_wait.rs"]
mod test_wait;

use serde_json::{json, Value};
use sha2::{Digest, Sha256};
use std::{
    fs,
    io::{Read, Write},
    net::TcpListener,
    os::unix::fs::PermissionsExt,
    process::Command,
    sync::{
        atomic::{AtomicBool, Ordering},
        Arc, Mutex,
    },
    thread,
    time::Duration,
};

fn reference(mode: &str) -> &'static [u8] {
    match mode {
        "step_tessellated" => include_bytes!("fixtures/tessellated.step"),
        "step_bad" => b"fail",
        "step_memory" => b"signal",
        _ => b"pass",
    }
}

// A complete 1200x800, one-bit grayscale PNG with a stored-deflate zlib stream.
fn preview_png() -> Vec<u8> {
    fn crc(bytes: &[u8]) -> u32 {
        let mut crc = !0_u32;
        for byte in bytes {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                crc = (crc >> 1) ^ (0xedb88320_u32 & 0_u32.wrapping_sub(crc & 1));
            }
        }
        !crc
    }
    fn chunk(png: &mut Vec<u8>, kind: &[u8], data: &[u8]) {
        png.extend_from_slice(&(data.len() as u32).to_be_bytes());
        let start = png.len();
        png.extend_from_slice(kind);
        png.extend_from_slice(data);
        let checksum = crc(&png[start..]);
        png.extend_from_slice(&checksum.to_be_bytes());
    }
    let pixels = vec![0_u8; 151 * 800];
    let mut zlib = vec![0x78, 0x01];
    let blocks: Vec<_> = pixels.chunks(65535).collect();
    for (i, block) in blocks.iter().enumerate() {
        zlib.push(u8::from(i + 1 == blocks.len()));
        let len = block.len() as u16;
        zlib.extend_from_slice(&len.to_le_bytes());
        zlib.extend_from_slice(&(!len).to_le_bytes());
        zlib.extend_from_slice(block);
    }
    // All pixels and filter bytes are zero: Adler-32 has A=1 and B=length mod 65521.
    zlib.extend_from_slice(&(((pixels.len() as u32 % 65521) << 16) | 1).to_be_bytes());
    let mut png = b"\x89PNG\r\n\x1a\n".to_vec();
    let mut ihdr = Vec::new();
    ihdr.extend_from_slice(&1200_u32.to_be_bytes());
    ihdr.extend_from_slice(&800_u32.to_be_bytes());
    ihdr.extend_from_slice(&[1, 0, 0, 0, 0]);
    chunk(&mut png, b"IHDR", &ihdr);
    chunk(&mut png, b"IDAT", &zlib);
    chunk(&mut png, b"IEND", &[]);
    png
}

#[test]
fn pair_checker_http_and_children() {
    let root = std::env::temp_dir().join(format!("checker-integration-{}", std::process::id()));
    fs::create_dir(&root).unwrap();
    fs::set_permissions(&root, fs::Permissions::from_mode(0o700)).unwrap();
    let script = root.join("cadmpeg");
    fs::write(&script, r#"#!/bin/sh
if [ "$1" = --version ]; then echo 'cadmpeg 0.6.6+gtest'; exit; fi
if [ "$1" = convert ]; then cp "$2" "$4"; exit; fi
mode=$(cat "$3")
case "$mode" in
 timeout) sleep 30;;
 signal) kill -KILL $$;;
 allocation) echo "memory allocation of 999 bytes failed SECRET/PATH" >&2; exit 1;;
 large_report) head -c 5000000 /dev/zero | tr '\000' ' ';;
 large_log) head -c 5000000 /dev/zero >&2;;
 fail) echo '{"status":"refused","refusal":{"stage":"decode","code":"decode_failed","message":"SECRET/PATH"}}'; exit 2;;
esac
if [ "$mode" != "${mode#ISO-10303-21;}" ]; then
 if [ "$1" = check ]; then
  echo '{"status":"ok","check_report":{"entity_counts":{"bodies":0,"faces":0,"tessellations":1},"findings":[]},"decode_report":{"losses":[{"code":{"namespace":"step","code":"tessellation.item-body-unresolved"}}]}}'
 else
  echo '{"status":"ok","measure":{"document":{"bodies":0,"faces":0}}}'
 fi
 exit
fi
if [ "$1" = check ]; then
 echo '{"ir_version":"8","command":"check","status":"ok","decode_report":{"losses":[]},"check_report":{"findings":[],"losses":[]}}'
else
 volume=1000
 [ "$mode" = partial ] && volume=1002
 echo '{"ir_version":"8","command":"measure","status":"ok","measure":{"document":{"bodies":1,"faces":6,"closed_volume":{"status":"measured","value":'"$volume"',"unit":"mm³"},"bbox":{"status":"measured","min":{"x":0,"y":0,"z":0},"max":{"x":10,"y":10,"z":10},"unit":"mm"}}}}'
fi
"#).unwrap();
    fs::set_permissions(&script, fs::Permissions::from_mode(0o700)).unwrap();
    let png = preview_png();
    fs::write(root.join("valid.png"), &png).unwrap();
    let renderer = root.join("renderer");
    fs::write(
        &renderer,
        format!(
            r#"#!/bin/sh
if [ "$1" = --version ]; then echo 'solidcraft-cli 1'; exit; fi
if [ "$1" = eval ]; then
 [ "$*" = 'eval measure.step --json-out eval.json' ] || exit 1
 mode=$(cat "$2")
 if [ "$mode" != "${{mode#ISO-10303-21;}}" ]; then echo '{{"bodies":[]}}' > "$4"; exit; fi
 [ "$mode" = overflow ] && truncate -s 536870913 "$4" && exit
 [ "$mode" = large_report ] && head -c 5000000 /dev/zero | tr '\000' ' ' > "$4"
 volume=1000
 [ "$mode" = partial ] && volume=1002
 echo '{{"bodies":[{{"volume_mm3":'"$volume"',"faces":6,"bbox":{{"min":[0,0,0],"max":[10,10,10]}}}}]}}' >> "$4"
 exit
fi
case "$2" in preview.step|reference.step) ;; *) exit 1;; esac
[ "$*" = "snapshot $2 --out preview.png --width 1200 --height 800 --view iso --no-grid" ] || exit 1
[ "$SOLIDCRAFT_GPU" = cpu ] || exit 1
[ "$HOME" = "$PWD" ] && [ "$TMPDIR" = "$PWD" ] || exit 1
[ "$(ulimit -v)" = 2097152 ] || exit 1
[ "$(ps -o ni= -p $$ | tr -d ' ')" = {priority} ] || exit 1
if [ "$(cat "$2")" = render_fail ]; then echo SECRET/PATH >&2; exit 1; fi
cp '{}/valid.png' preview.png
"#,
            root.display(),
            priority = unsafe { libc::getpriority(libc::PRIO_PROCESS, 0) }.max(10)
        ),
    )
    .unwrap();
    fs::set_permissions(&renderer, fs::Permissions::from_mode(0o700)).unwrap();
    fs::write(root.join("token"), "test-only-token\n").unwrap();
    let modes = [
        "pass",
        "partial",
        "fail",
        "no_step",
        "mismatch",
        "timeout",
        "step_bad",
        "http",
        "overflow",
        "signal",
        "allocation",
        "step_memory",
        "step_tessellated",
        "render_fail",
        "internal",
        "large_report",
        "large_log",
    ];
    let listener = TcpListener::bind("127.0.0.1:0").unwrap();
    listener.set_nonblocking(true).unwrap();
    let addr = listener.local_addr().unwrap();
    let posts = Arc::new(Mutex::new(Vec::<(usize, Value)>::new()));
    let received = posts.clone();
    let previews = Arc::new(Mutex::new(Vec::new()));
    let uploaded = previews.clone();
    let done = Arc::new(AtomicBool::new(false));
    let stop = done.clone();
    let list_lengths = Arc::new(Mutex::new(Vec::new()));
    let listed_lengths = list_lengths.clone();
    let server = thread::spawn(move || {
        let mut http_failed = false;
        while !stop.load(Ordering::Relaxed) {
            let (mut stream, _) = match listener.accept() {
                Ok(s) => s,
                Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                    thread::sleep(Duration::from_millis(5));
                    continue;
                }
                Err(e) => panic!("{e}"),
            };
            stream
                .set_read_timeout(Some(Duration::from_secs(5)))
                .unwrap();
            let mut request = Vec::new();
            let end;
            loop {
                let mut buf = [0; 1024];
                let n = stream.read(&mut buf).unwrap();
                assert!(n > 0);
                request.extend_from_slice(&buf[..n]);
                if let Some(i) = request.windows(4).position(|b| b == b"\r\n\r\n") {
                    end = i + 4;
                    break;
                }
            }
            let headers = String::from_utf8(request[..end].to_vec()).unwrap();
            assert!(headers
                .to_ascii_lowercase()
                .contains("authorization: bearer test-only-token"));
            let length = headers
                .lines()
                .find_map(|s| {
                    s.to_ascii_lowercase()
                        .strip_prefix("content-length: ")
                        .and_then(|v| v.parse::<usize>().ok())
                })
                .unwrap_or(0);
            while request.len() < end + length {
                let mut buf = [0; 1024];
                let n = stream.read(&mut buf).unwrap();
                assert!(n > 0);
                request.extend_from_slice(&buf[..n]);
            }
            let path = headers
                .lines()
                .next()
                .unwrap()
                .split_whitespace()
                .nth(1)
                .unwrap();
            let mut status = "200 OK";
            let (route, query) = path.split_once('?').unwrap_or((path, ""));
            let body = if route == "/api/check/recipes/solidworks" {
                b"[101]".to_vec()
            } else if route == "/api/check/recipes/solidworks/101" {
                assert!(headers.starts_with("POST "));
                status = "204 No Content";
                Vec::new()
            } else if route == "/api/check/pairs" {
                if path.ends_with("status=new") {
                    serde_json::to_vec(&json!({"pairs":modes.iter().enumerate().map(|(i,mode)|json!({"id":i+1,"native_ext":"prt","native_size":mode.len(),"native_sha256":if *mode=="mismatch" { "0".repeat(64) } else {format!("{:x}",Sha256::digest(mode.as_bytes()))},"has_step":*mode!="no_step","step_sha256":format!("{:x}",Sha256::digest(reference(mode))),"step_size":reference(mode).len(),"step_schema":"AP242","is_test":*mode=="internal"})).collect::<Vec<_>>()})).unwrap()
                } else {
                    b"{\"pairs\":[]}".to_vec()
                }
            } else {
                let parts: Vec<_> = route.split('/').collect();
                let id: usize = parts[4].parse().unwrap();
                match parts[5] {
                    "status" => {
                        received.lock().unwrap().push((
                            id,
                            serde_json::from_slice(&request[end..end + length]).unwrap(),
                        ));
                        status = "204 No Content";
                        Vec::new()
                    }
                    "preview" => {
                        // The source, then how the picture was made: the reader's version line
                        // only for a render from the CAD file (the fake cadmpeg reports one).
                        let want = if matches!(id, 3 | 14) {
                            "source=step"
                        } else {
                            "source=native"
                        };
                        assert!(
                            query == want || query.starts_with(&format!("{want}&")),
                            "{query}"
                        );
                        assert_eq!(
                            query.contains("reader=cadmpeg"),
                            want == "source=native",
                            "{query}"
                        );
                        assert!(headers
                            .to_ascii_lowercase()
                            .contains("content-type: image/png"));
                        assert_eq!(&request[end..end + length], png.as_slice());
                        let posts = received.lock().unwrap();
                        let last = posts.iter().rev().find(|(row, _)| *row == id).unwrap();
                        assert!(matches!(
                            last.1["status"].as_str(),
                            Some("pass" | "partial" | "fail")
                        ));
                        uploaded.lock().unwrap().push(id);
                        // Exercise a rejected upload without changing the posted verdict.
                        status = if id == 2 {
                            "400 Bad Request"
                        } else {
                            "204 No Content"
                        };
                        Vec::new()
                    }
                    "native" => {
                        if modes[id - 1] == "http" && !http_failed {
                            http_failed = true;
                            status = "503 Unavailable";
                        }
                        modes[id - 1].as_bytes().to_vec()
                    }
                    "step" => reference(modes[id - 1]).to_vec(),
                    _ => panic!("unknown path"),
                }
            };
            if route == "/api/check/pairs" {
                listed_lengths.lock().unwrap().push(body.len());
            }
            write!(
                stream,
                "HTTP/1.1 {status}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                body.len()
            )
            .unwrap();
            stream.write_all(&body).unwrap();
        }
    });
    for run in 0..3 {
        let output = Command::new(env!("CARGO_BIN_EXE_fixture-check"))
            .arg("--recheck")
            .env("FIXTURE_CADMPEG", &script)
            .env("FIXTURE_SOLIDCRAFT_CLI", &renderer)
            .env("FIXTURE_CHECK_URL", format!("http://{addr}"))
            .env("FIXTURE_CHECK_TOKEN_FILE", root.join("token"))
            .env("FIXTURE_CHECK_SCRATCH", &root)
            .env("FIXTURE_CHECK_STATE", root.join("state"))
            .env("FIXTURE_CHECK_TIMEOUT_SECS", "3")
            .output()
            .unwrap();
        let stderr = String::from_utf8_lossy(&output.stderr);
        assert!(!stderr.contains("SECRET"));
        assert!(!stderr.contains("test-only-token"));
        assert!(!stderr.contains(root.to_str().unwrap()));
        let lengths = list_lengths.lock().unwrap();
        for (offset, status) in ["new", "partial", "fail", "unknown"].iter().enumerate() {
            let counts = if offset == 0 {
                format!("seen={} checked={}", modes.len(), modes.len())
            } else {
                "seen=0 checked=0 (no rows)".into()
            };
            assert!(
                stderr.lines().any(|line| line
                    == format!(
                        "fixture-check: list http=200 bytes={} run status={status} {counts}",
                        lengths[run * 4 + offset]
                    )),
                "{stderr}"
            );
        }
        let posts = posts.lock().unwrap();
        for id in 1..=modes.len() {
            let report = &posts.iter().rev().find(|(row, _)| *row == id).unwrap().1;
            let prefix = format!(
                "fixture-check: pair #{id} -> {} ({}) in ",
                report["status"].as_str().unwrap(),
                report["reason"].as_str().unwrap()
            );
            let line = stderr
                .lines()
                .find_map(|line| line.strip_prefix(&prefix))
                .unwrap_or_else(|| panic!("missing {prefix} in {stderr}"));
            let (seconds, preview) = line.split_once("s, preview ").unwrap();
            assert!(seconds.parse::<f64>().unwrap() >= 0.0);
            assert_eq!(seconds.split_once('.').unwrap().1.len(), 1);
            let expected_preview = if id == 15
                || (report["status"] == "fail" && id != 3)
                || report["status"] == "new"
                || report["status"] == "large"
            {
                "skipped"
            } else if id == 2 {
                "failed (upload failed)"
            } else {
                "ok"
            };
            assert_eq!(preview, expected_preview);
        }
        assert_eq!(
            stderr
                .lines()
                .filter(|line| line.starts_with("fixture-check: pair #"))
                .count(),
            modes.len()
        );
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
    }
    done.store(true, Ordering::Relaxed);
    server.join().unwrap();
    let posts = posts.lock().unwrap();
    let expected = [
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)",
        ),
        ("partial", "volume_mm3:"),
        ("fail", "decode decode_failed"),
        ("pass", "no STEP reference"),
        ("fail", "download mismatch"),
        ("new", "requeued 1/3: timeout"),
        ("partial", "STEP unreadable"),
        ("new", "requeued 1/3: http"),
        ("fail", "output limit"),
        ("large", "too large to check here"),
        ("large", "too large to check here"),
        ("large", "too large to check here"),
        ("partial", "tessellated STEP: no exact geometry to compare"),
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)",
        ),
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)",
        ),
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)",
        ),
        (
            "pass",
            "reads the same as its STEP reference (bodies, faces, volume, box)",
        ),
    ];
    for (i, (status, reason)) in expected.iter().enumerate() {
        let row: Vec<_> = posts
            .iter()
            .filter(|(id, _)| *id == i + 1)
            .map(|(_, v)| v)
            .collect();
        assert_eq!(row.len(), 6, "row {}", i + 1);
        assert_eq!(row[0]["status"], "checked");
        assert_eq!(row[1]["status"], *status);
        assert!(
            row[1]["reason"].as_str().unwrap().starts_with(reason),
            "{}",
            row[1]
        );
        assert!(row[1]["metrics"]
            .as_object()
            .unwrap()
            .values()
            .all(Value::is_number));
        assert!(!row[1].to_string().contains("SECRET"));
        assert!(row[1].get("step_schema").is_none());
        if i + 1 == 3 {
            assert_eq!(row[1]["metrics"]["step_bodies"], 1.0);
            assert!(row[1]["metrics"].get("native_bodies").is_none());
        }
        if i + 1 == 13 {
            assert_eq!(
                row[1]["reason"],
                "tessellated STEP: no exact geometry to compare"
            );
            assert_eq!(row[1]["metrics"]["native_bodies"], 1.0);
            assert_eq!(row[1]["metrics"]["step_bodies"], 0.0);
        }
    }
    let previews = previews.lock().unwrap();
    for id in [1, 2, 3, 4, 7, 13, 14, 16, 17] {
        assert_eq!(previews.iter().filter(|row| **row == id).count(), 3);
    }
    assert_eq!(previews.iter().filter(|row| **row == 8).count(), 2);
    assert_eq!(previews.len(), 29); // Includes rejected uploads and STEP fallbacks; excludes Internal pairs.
    let timeout: Vec<_> = posts
        .iter()
        .filter(|(id, _)| *id == 6)
        .map(|(_, v)| v)
        .collect();
    assert_eq!(timeout[1]["metrics"]["requeues"].as_f64(), Some(1.0));
    assert_eq!(timeout[3]["status"], "new");
    assert_eq!(timeout[3]["reason"], "requeued 2/3: timeout");
    assert_eq!(timeout[3]["metrics"]["requeues"].as_f64(), Some(2.0));
    assert_eq!(timeout[5]["status"], "large");
    assert_eq!(timeout[5]["reason"], "timed out 3 times");
    assert_eq!(timeout[5]["metrics"]["requeues"].as_f64(), Some(3.0));
    assert!(!fs::read_dir(&root).unwrap().any(|e| e
        .unwrap()
        .file_name()
        .to_string_lossy()
        .starts_with("fixture-check-")));
    fs::remove_dir_all(root).unwrap();
}

#[test]
fn large_checker_claims_before_download_and_requires_matching_versions() {
    let root = std::env::temp_dir().join(format!("large-checker-{:032x}", rand::random::<u128>()));
    fs::create_dir(&root).unwrap();
    fs::write(root.join("token"), "large-test-token\n").unwrap();
    fs::write(root.join("valid.png"), preview_png()).unwrap();
    let cadmpeg = root.join("cadmpeg");
    let cadmpeg_script = r#"#!/bin/sh
if [ "$1" = --version ]; then echo 'cadmpeg 1'; exit; fi
if [ "$1" = convert ]; then cp "$2" "$4"; exit; fi
case "$(cat "$3")" in
 signal) kill -KILL $$;;
 timeout) sleep 30;;
esac
echo '{"status":"ok","check_report":{"findings":[]}}'
"#;
    let renderer = root.join("solidcraft-cli");
    let renderer_script = format!(
        r#"#!/bin/sh
if [ "$1" = --version ]; then echo 'solidcraft-cli 1'; exit; fi
if [ "$1" = eval ]; then
 echo '{{"bodies":[{{"volume_mm3":1000,"faces":6,"bbox":{{"min":[0,0,0],"max":[10,10,10]}}}}]}}' >> "$4"
else
 cp '{}/valid.png' preview.png
fi
"#,
        root.display()
    );
    fs::write(&cadmpeg, cadmpeg_script).unwrap();
    fs::write(&renderer, &renderer_script).unwrap();
    for script in [&cadmpeg, &renderer] {
        fs::set_permissions(script, fs::Permissions::from_mode(0o700)).unwrap();
    }
    let listener = TcpListener::bind("127.0.0.1:0").unwrap();
    listener.set_nonblocking(true).unwrap();
    let addr = listener.local_addr().unwrap();
    let done = Arc::new(AtomicBool::new(false));
    let stop = done.clone();
    let requests = Arc::new(Mutex::new(Vec::<String>::new()));
    let received = requests.clone();
    let results = Arc::new(Mutex::new(Vec::<(usize, Value)>::new()));
    let reports = results.clone();
    let server = thread::spawn(move || {
        let modes = ["signal", "timeout", "pass", "claimed"];
        while !stop.load(Ordering::Relaxed) {
            let (mut stream, _) = match listener.accept() {
                Ok(s) => s,
                Err(e) if e.kind() == std::io::ErrorKind::WouldBlock => {
                    thread::sleep(Duration::from_millis(5));
                    continue;
                }
                Err(e) => panic!("{e}"),
            };
            stream
                .set_read_timeout(Some(Duration::from_secs(5)))
                .unwrap();
            let mut request = Vec::new();
            let end = loop {
                let mut buf = [0; 1024];
                let n = stream.read(&mut buf).unwrap();
                assert!(n > 0);
                request.extend_from_slice(&buf[..n]);
                if let Some(i) = request.windows(4).position(|b| b == b"\r\n\r\n") {
                    break i + 4;
                }
            };
            let headers = String::from_utf8(request[..end].to_vec()).unwrap();
            assert!(headers
                .to_ascii_lowercase()
                .contains("authorization: bearer large-test-token"));
            let length = headers
                .lines()
                .find_map(|s| {
                    s.to_ascii_lowercase()
                        .strip_prefix("content-length: ")
                        .and_then(|v| v.parse::<usize>().ok())
                })
                .unwrap_or(0);
            while request.len() < end + length {
                let mut buf = [0; 1024];
                let n = stream.read(&mut buf).unwrap();
                assert!(n > 0);
                request.extend_from_slice(&buf[..n]);
            }
            let line = headers.lines().next().unwrap();
            let parts: Vec<_> = line.split_whitespace().collect();
            let mut status = "200 OK";
            received.lock().unwrap().push(format!(
                "{} {}",
                parts[0],
                parts[1].split('?').next().unwrap()
            ));
            let body = if parts[1] == "/api/check/pairs?status=large" {
                assert_eq!(parts[0], "GET");
                serde_json::to_vec(&json!({
                    "versions":{"cadmpeg":"cadmpeg 1","solidcraft_cli":"solidcraft-cli 1"},
                    "pairs":modes.iter().enumerate().map(|(i,mode)|json!({"id":i+7,"native_ext":"prt","native_size":mode.len(),"native_sha256":format!("{:x}",Sha256::digest(mode.as_bytes())),"has_step":false})).collect::<Vec<_>>()
                })).unwrap()
            } else {
                let route: Vec<_> = parts[1].split('?').next().unwrap().split('/').collect();
                let id: usize = route[4].parse().unwrap();
                match (parts[0], route[5]) {
                    ("POST", "claim") => {
                        status = if id == 10 {
                            "409 Conflict"
                        } else {
                            "204 No Content"
                        };
                        Vec::new()
                    }
                    ("GET", "native") => modes[id - 7].as_bytes().to_vec(),
                    ("POST", "preview") => {
                        assert_eq!(id, 9);
                        assert_eq!(&request[end..end + length], preview_png().as_slice());
                        status = "204 No Content";
                        Vec::new()
                    }
                    ("POST", "status") => {
                        reports.lock().unwrap().push((
                            id,
                            serde_json::from_slice(&request[end..end + length]).unwrap(),
                        ));
                        status = "204 No Content";
                        Vec::new()
                    }
                    _ => panic!("unexpected request {line}"),
                }
            };
            write!(
                stream,
                "HTTP/1.1 {status}\r\nContent-Length: {}\r\nConnection: close\r\n\r\n",
                body.len()
            )
            .unwrap();
            stream.write_all(&body).unwrap();
        }
    });
    for mismatch in ["", "cadmpeg", "solidcraft-cli"] {
        fs::write(
            &cadmpeg,
            cadmpeg_script.replace(
                "cadmpeg 1",
                if mismatch == "cadmpeg" {
                    "cadmpeg 2"
                } else {
                    "cadmpeg 1"
                },
            ),
        )
        .unwrap();
        fs::write(
            &renderer,
            renderer_script.replace(
                "solidcraft-cli 1",
                if mismatch == "solidcraft-cli" {
                    "solidcraft-cli 2"
                } else {
                    "solidcraft-cli 1"
                },
            ),
        )
        .unwrap();
        requests.lock().unwrap().clear();
        let output = Command::new(env!("CARGO_BIN_EXE_fixture-check"))
            .args(["--large", "--recheck"])
            // Containers (CI) can't create bubblewrap's namespaces; the build host can, and runs it sandboxed.
            .env(
                "FIXTURE_CHECK_SANDBOX",
                if bwrap_works() { "on" } else { "off" },
            )
            .env("FIXTURE_CADMPEG", &cadmpeg)
            .env("FIXTURE_SOLIDCRAFT_CLI", &renderer)
            .env("FIXTURE_CHECK_URL", format!("http://{addr}"))
            .env("FIXTURE_LARGE_CHECK_TOKEN_FILE", root.join("token"))
            .env("FIXTURE_CHECK_TOKEN_FILE", root.join("absent"))
            .env("FIXTURE_CHECK_SCRATCH", &root)
            .env("FIXTURE_CHECK_STATE", root.join("state"))
            .env("FIXTURE_CHECK_TIMEOUT_SECS", "1")
            .output()
            .unwrap();
        let stderr = String::from_utf8_lossy(&output.stderr);
        assert_eq!(output.status.success(), mismatch.is_empty(), "{stderr}");
        let paths = requests.lock().unwrap();
        if !mismatch.is_empty() {
            assert_eq!(*paths, ["GET /api/check/pairs"]);
            assert!(
                stderr.contains(&format!("{mismatch} version mismatch")),
                "{stderr}"
            );
            assert!(stderr.contains(&format!("local={mismatch} 2 VM={mismatch} 1")));
        } else {
            assert_eq!(
                *paths,
                [
                    "GET /api/check/pairs",
                    "POST /api/check/pairs/7/claim",
                    "GET /api/check/pairs/7/native",
                    "POST /api/check/pairs/7/status",
                    "POST /api/check/pairs/8/claim",
                    "GET /api/check/pairs/8/native",
                    "POST /api/check/pairs/8/status",
                    "POST /api/check/pairs/9/claim",
                    "GET /api/check/pairs/9/native",
                    "POST /api/check/pairs/9/preview",
                    "POST /api/check/pairs/9/status",
                    "POST /api/check/pairs/10/claim"
                ]
            );
            let reports = results.lock().unwrap();
            assert_eq!(reports.len(), 3);
            for ((id, report), (expected_id, status, reason)) in reports.iter().zip([
                // A stopped step names itself and why, in a sentence that starts the same way.
                (
                    7,
                    "fail",
                    "Too big to check for now: cadmpeg ran out of memory",
                ),
                (
                    8,
                    "fail",
                    "Too big to check for now: cadmpeg did not finish",
                ),
                (9, "pass", "no STEP reference"),
            ]) {
                assert_eq!(*id, expected_id);
                assert_eq!(report["status"], status);
                let text = report["reason"].as_str().unwrap();
                assert!(text.starts_with(reason), "{text}");
                assert_eq!(report["reader"], "cadmpeg 1");
                assert_eq!(report["renderer"], "solidcraft-cli 1");
            }
        }
    }
    done.store(true, Ordering::Relaxed);
    server.join().unwrap();
    assert!(!fs::read_dir(&root).unwrap().any(|e| e
        .unwrap()
        .file_name()
        .to_string_lossy()
        .starts_with("fixture-check-")));
    fs::remove_dir_all(root).unwrap();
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
    if !works && std::env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref() == Ok("1") {
        panic!("bubblewrap can't create namespaces here, and FIXTURE_CHECK_REQUIRE_BWRAP=1");
    }
    if !works {
        eprintln!("SKIP sandbox: bwrap cannot create namespaces here; running --large unsandboxed");
    }
    works
}

#[tokio::test]
async fn recheck_updates_stored_solidworks_recipe_outcomes() {
    if !Command::new("bwrap")
        .args(["--ro-bind", "/", "/", "--unshare-all", "true"])
        .stderr(std::process::Stdio::null())
        .status()
        .is_ok_and(|s| s.success())
    {
        assert_ne!(
            std::env::var("FIXTURE_CHECK_REQUIRE_BWRAP").as_deref(),
            Ok("1")
        );
        return;
    }
    // The upload sandbox masks /tmp. Keep the fake executable outside it, like the
    // deployed tools in /opt, so it remains visible when only the work folder is bound.
    let root = std::path::Path::new(env!("CARGO_MANIFEST_DIR"))
        .join(format!(".sw-recipes-{:032x}", rand::random::<u128>()));
    fs::create_dir(&root).unwrap();
    let reader = root.join("reader");
    // Thickness must carry length units after the sheet reader fix.
    fs::write(&reader, r#"#!/bin/sh
case "$1" in
 --version) echo 'cadmpeg 0.6.12+gtest';;
 dump) cat > dump.json <<'JSON'
{"units":{"length":"millimeter"},"model":{"features":[{"id":"sheet","definition":{"kind":"Sheet-Metal"}}],"parameters":[{"owner":"sheet","name":"Thickness","value":{"kind":"length","value":2}},{"owner":"sheet","name":"D1","value":{"kind":"length","value":0.74}},{"owner":"sheet","name":"D2","value":{"kind":"real","value":0.44}}]}}
JSON
 ;;
 measure) echo '{"status":"ok","measure":{"document":{"bodies":1,"faces":6,"closed_volume":{"status":"measured","value":12000,"unit":"mm3"},"bbox":{"status":"measured","unit":"mm","min":{"x":0,"y":0,"z":0},"max":{"x":100,"y":60,"z":2}}}}}';;
 *) exit 1;;
esac
"#).unwrap();
    fs::set_permissions(&reader, fs::Permissions::from_mode(0o700)).unwrap();
    let manifest = std::path::Path::new(env!("CARGO_MANIFEST_DIR"));
    // Keep this synthetic case's answer values local to the case. buildq copies the
    // portal subdirectory, so a worker's parent answer key can belong to another checkout.
    let mut expected: Value =
        serde_json::from_str(&fs::read_to_string(manifest.join("../expect.json")).unwrap())
            .unwrap();
    expected["files"]["S01a"] = json!({"volume":12000,"bbox":[[0,0,0],[100,60,2]],
        "solidworks_sheet":{"thickness":2,"bend_radius":1,"k_factor":0.44}});
    fs::write(root.join("expect.json"), expected.to_string()).unwrap();
    let command = || {
        let mut cmd = Command::new(env!("CARGO_BIN_EXE_fixture-portal"));
        cmd.env("FH_DATA", &root)
            .env("FH_BOOKLET", manifest.join("../recipes.html"))
            .env("FH_EXPECT", root.join("expect.json"))
            .env("FH_CADMPEG_INVENTOR", &reader)
            .env("FH_CADMPEG_F3D", &reader)
            .env("FH_SOLIDCRAFT_CLI", &reader)
            .env("FIXTURE_CHECK_TOKEN", "synthetic-secret")
            .env("FIXTURE_LARGE_CHECK_TOKEN", "synthetic-large")
            .env_remove("FIXTURE_BOT_TOKEN")
            .env_remove("FIXTURE_BOT_PING_URL");
        cmd
    };
    assert!(command()
        .args(["invite", "synthetic"])
        .output()
        .unwrap()
        .status
        .success());
    let db = rusqlite::Connection::open(root.join("portal.db")).unwrap();
    let prior =
        json!({"verdict":"unchecked","summary":"We check SolidWorks files by hand for now.",
        "notes":[],"measured":null,"internal":""})
        .to_string();
    for (id, step, name) in [
        (1, "solidworks-2023:S01a", "S01a.sldprt"),
        (2, "solidworks-2023:A01a", "A01a.sldasm"),
    ] {
        fs::write(root.join(name), b"synthetic input").unwrap();
        db.execute("INSERT INTO uploads(id,volunteer_id,step,original_name,stored_path,sha256,size,created,verdict,outcome,rev) VALUES(?1,1,?2,?3,?3,'synthetic',15,1,'unchecked',?4,1)", rusqlite::params![id,step,name,prior]).unwrap();
    }
    let listener = TcpListener::bind("127.0.0.1:0").unwrap();
    let addr = listener.local_addr().unwrap();
    drop(listener);
    struct Server(std::process::Child);
    impl Drop for Server {
        fn drop(&mut self) {
            let _ = self.0.kill();
            let _ = self.0.wait();
        }
    }
    let server = Server(
        command()
            .args(["serve", &addr.to_string()])
            .stdout(std::process::Stdio::null())
            .stderr(std::process::Stdio::null())
            .spawn()
            .unwrap(),
    );
    let client = reqwest::Client::builder().no_proxy().build().unwrap();
    let url = format!("http://{addr}/api/check/recipes/solidworks");
    let wait = test_wait::Wait::new("fixture-check HTTP server readiness");
    loop {
        if client.get(&url).send().await.is_ok() {
            break;
        }
        wait.poll().await;
    }
    for token in [None, Some("wrong"), Some("synthetic-large")] {
        let mut req = client.get(&url);
        if let Some(token) = token {
            req = req.bearer_auth(token);
        }
        assert_eq!(req.send().await.unwrap().status(), 404);
    }
    fs::write(root.join("token"), "synthetic-secret").unwrap();
    let output = Command::new(env!("CARGO_BIN_EXE_fixture-check"))
        .arg("--recheck")
        .env("FIXTURE_CADMPEG", &reader)
        .env("FIXTURE_SOLIDCRAFT_CLI", &reader)
        .env("FIXTURE_CHECK_URL", format!("http://{addr}"))
        .env("FIXTURE_CHECK_TOKEN_FILE", root.join("token"))
        .env("FIXTURE_CHECK_SCRATCH", &root)
        .env("FIXTURE_CHECK_STATE", root.join("state"))
        .output()
        .unwrap();
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let (verdict, outcome): (String, String) = db
        .query_row("SELECT verdict,outcome FROM uploads WHERE id=1", [], |r| {
            Ok((r.get(0)?, r.get(1)?))
        })
        .unwrap();
    assert_eq!(verdict, "mismatch");
    let o: Value = serde_json::from_str(&outcome).unwrap();
    assert_eq!(o["solidworks"]["sheet"]["bend_radius"], 0.74);
    assert_eq!(o["measured"]["volume"], 12000.0);
    assert!(o["notes"]
        .as_array()
        .unwrap()
        .iter()
        .any(|n| n.as_str().unwrap().contains("bend radius")));
    let outcome: String = db
        .query_row("SELECT outcome FROM uploads WHERE id=2", [], |r| r.get(0))
        .unwrap();
    assert!(outcome.contains("no assembly view"));
    drop(db);
    drop(server);
    fs::remove_dir_all(root).unwrap();
}
