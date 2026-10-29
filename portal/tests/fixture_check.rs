//! Exercise the deployed binary with HTTP and a real child process, without CAD data.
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
 overflow) head -c 5000000 /dev/zero; exit;;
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
case "$2" in preview.step|reference.step) ;; *) exit 1;; esac
[ "$*" = "snapshot $2 --out preview.png --width 1200 --height 800 --view iso --no-grid" ] || exit 1
[ "$SOLIDCRAFT_GPU" = cpu ] || exit 1
[ "$HOME" = "$PWD" ] && [ "$TMPDIR" = "$PWD" ] || exit 1
[ "$(ulimit -v)" = 2097152 ] || exit 1
[ "$(ps -o ni= -p $$ | tr -d ' ')" = 10 ] || exit 1
if [ "$(cat "$2")" = render_fail ]; then echo SECRET/PATH >&2; exit 1; fi
cp '{}/valid.png' preview.png
"#,
            root.display()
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
            let body = if route == "/api/check/pairs" {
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
            .env("FIXTURE_CHECK_TIMEOUT_SECS", "1")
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
            let expected_preview =
                if id == 15 || (report["status"] == "fail" && id != 3) || report["status"] == "new"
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
        ("pass", "matches STEP reference"),
        ("partial", "volume_mm3:"),
        ("fail", "decode decode_failed"),
        ("pass", "no STEP reference"),
        ("fail", "download mismatch"),
        ("new", "requeued 1/3: timeout"),
        ("partial", "STEP unreadable"),
        ("new", "requeued 1/3: http"),
        ("fail", "output limit"),
        ("fail", "too large to check here"),
        ("fail", "too large to check here"),
        ("fail", "too large to check here"),
        ("partial", "tessellated STEP: no exact geometry to compare"),
        ("pass", "matches STEP reference"),
        ("pass", "matches STEP reference"),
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
    for id in [1, 2, 3, 4, 7, 13, 14] {
        assert_eq!(previews.iter().filter(|row| **row == id).count(), 3);
    }
    assert_eq!(previews.iter().filter(|row| **row == 8).count(), 2);
    assert_eq!(previews.len(), 23); // Includes rejected uploads and STEP fallbacks; excludes Internal pairs.
    let timeout: Vec<_> = posts
        .iter()
        .filter(|(id, _)| *id == 6)
        .map(|(_, v)| v)
        .collect();
    assert_eq!(timeout[1]["metrics"]["requeues"].as_f64(), Some(1.0));
    assert_eq!(timeout[3]["status"], "new");
    assert_eq!(timeout[3]["reason"], "requeued 2/3: timeout");
    assert_eq!(timeout[3]["metrics"]["requeues"].as_f64(), Some(2.0));
    assert_eq!(timeout[5]["status"], "fail");
    assert_eq!(timeout[5]["reason"], "timed out 3 times");
    assert_eq!(timeout[5]["metrics"]["requeues"].as_f64(), Some(3.0));
    assert!(!fs::read_dir(&root).unwrap().any(|e| e
        .unwrap()
        .file_name()
        .to_string_lossy()
        .starts_with("fixture-check-")));
    fs::remove_dir_all(root).unwrap();
}
