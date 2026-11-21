//! Read reports incrementally, dropping geometry, messages and other unused fields.
use super::*;
use serde::de::{DeserializeSeed, IgnoredAny, MapAccess, SeqAccess, Visitor};
use std::{
    cell::Cell,
    fmt,
    io::{self, BufReader, Read},
};
const SUMMARY_MEMORY_CAP: usize = 256 * 1024;
const JSON_TOKEN_CAP: usize = 1024 * 1024;

// serde buffers individual strings, including map keys. Bound that scratch space too.
struct Tokens<R> {
    inner: R,
    quoted: bool,
    escaped: bool,
    length: usize,
}
impl<R: Read> Read for Tokens<R> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        let n = self.inner.read(buf)?;
        for &b in &buf[..n] {
            if self.quoted {
                self.length += 1;
                if self.length > JSON_TOKEN_CAP {
                    return Err(io::Error::other("output limit"));
                }
                if self.escaped {
                    self.escaped = false;
                } else if b == b'\\' {
                    self.escaped = true;
                } else if b == b'"' {
                    self.quoted = false;
                }
            } else if b == b'"' {
                self.quoted = true;
                self.length = 0;
            } else if b.is_ascii_whitespace() || b"{}[],:".contains(&b) {
                self.length = 0;
            } else {
                self.length += 1;
                if self.length > JSON_TOKEN_CAP {
                    return Err(io::Error::other("output limit"));
                }
            }
        }
        Ok(n)
    }
}
fn decode_error(e: serde_json::Error) -> Error {
    Error::File(
        if e.to_string().contains("output limit") {
            "output limit"
        } else {
            "decode invalid_json"
        }
        .into(),
    )
}

pub(super) fn read(path: &Path, cap: u64) -> Result<Value> {
    let file = fs::File::open(path)?;
    if file.metadata()?.len() > cap {
        return Err(Error::File("output limit".into()));
    }
    let tokens = Tokens {
        inner: file,
        quoted: false,
        escaped: false,
        length: 0,
    };
    let mut decoder = serde_json::Deserializer::from_reader(BufReader::new(tokens));
    let budget = Cell::new(SUMMARY_MEMORY_CAP);
    let value = Fields("", &budget)
        .deserialize(&mut decoder)
        .map_err(decode_error)?;
    decoder.end().map_err(decode_error)?;
    Ok(value)
}

struct Fields<'a>(&'a str, &'a Cell<usize>);
impl Fields<'_> {
    fn charge<E: serde::de::Error>(&self, n: usize) -> std::result::Result<(), E> {
        let remaining = self
            .1
            .get()
            .checked_sub(n)
            .ok_or_else(|| E::custom("output limit"))?;
        self.1.set(remaining);
        Ok(())
    }
}
impl<'de> DeserializeSeed<'de> for Fields<'_> {
    type Value = Value;
    fn deserialize<D: serde::Deserializer<'de>>(
        self,
        d: D,
    ) -> std::result::Result<Value, D::Error> {
        d.deserialize_any(self)
    }
}
impl<'de> Visitor<'de> for Fields<'_> {
    type Value = Value;
    fn expecting(&self, f: &mut fmt::Formatter) -> fmt::Result {
        f.write_str("report fields")
    }
    fn visit_unit<E: serde::de::Error>(self) -> std::result::Result<Value, E> {
        Ok(Value::Null)
    }
    fn visit_bool<E: serde::de::Error>(self, v: bool) -> std::result::Result<Value, E> {
        Ok(v.into())
    }
    fn visit_u64<E: serde::de::Error>(self, v: u64) -> std::result::Result<Value, E> {
        Ok(v.into())
    }
    fn visit_i64<E: serde::de::Error>(self, v: i64) -> std::result::Result<Value, E> {
        Ok(v.into())
    }
    fn visit_f64<E: serde::de::Error>(self, v: f64) -> std::result::Result<Value, E> {
        Ok(serde_json::json!(v))
    }
    fn visit_str<E: serde::de::Error>(self, v: &str) -> std::result::Result<Value, E> {
        if v.len() > 1024 {
            return Err(E::custom("output limit"));
        }
        self.charge::<E>(v.len() + 32)?;
        Ok(v.into())
    }
    fn visit_map<M: MapAccess<'de>>(self, mut map: M) -> std::result::Result<Value, M::Error> {
        let mut out = serde_json::Map::new();
        while let Some(key) = map.next_key::<String>()? {
            let keep = matches!(
                key.as_str(),
                "generator"
                    | "status"
                    | "refusal"
                    | "stage"
                    | "code"
                    | "namespace"
                    | "kind"
                    | "check_report"
                    | "decode_report"
                    | "findings"
                    | "losses"
                    | "severity"
                    | "entity_counts"
                    | "bodies"
                    | "faces"
                    | "tessellations"
                    | "volume_mm3"
                    | "measure"
                    | "document"
                    | "closed_volume"
                    | "volume"
                    | "value"
                    | "visible"
                    | "bbox"
                    | "min"
                    | "max"
                    | "x"
                    | "y"
                    | "z"
                    | "schema"
                    | "pair_id"
                    | "native_sha256"
                    | "step_sha256"
                    | "tools"
                    | "cadmpeg"
                    | "solidcraft_cli"
                    | "report"
                    | "reason"
                    | "cadmpeg_rev"
                    | "metrics"
                    | "outcome"
                    | "stopped"
                    | "steps"
                    | "step"
                    | "preview"
                    | "file"
                    | "source"
            ) || self.0 == "metrics";
            if keep && out.len() < 64 {
                self.charge::<M::Error>(key.len() + 64)?;
                let mode = if self.0 == "measure" && key == "bodies" {
                    "native_bodies"
                } else if self.0 == "report" && key == "losses" {
                    "report_losses"
                } else {
                    &key
                };
                let value = map.next_value_seed(Fields(mode, self.1))?;
                if key == "findings" && value.is_object() {
                    out.insert("error_count".into(), value["errors"].clone());
                    out.insert("warning_count".into(), value["warnings"].clone());
                    out.insert(key, serde_json::json!([]));
                } else if key == "bodies" && mode != "native_bodies" && value.is_object() {
                    out.insert("document_summary".into(), value);
                } else {
                    out.insert(key, value);
                }
            } else {
                map.next_value::<IgnoredAny>()?;
            }
        }
        Ok(Value::Object(out))
    }
    fn visit_seq<S: SeqAccess<'de>>(self, mut seq: S) -> std::result::Result<Value, S::Error> {
        if self.0 == "native_bodies" {
            let mut visible = check::VisibleBodies::default();
            let budget = self.1.get();
            while let Some(body) = seq.next_element_seed(Fields("body", self.1))? {
                visible.add(&body);
                self.1.set(budget);
            }
            return Ok(serde_json::json!(visible.finish()));
        }
        if self.0 == "findings" {
            let (mut errors, mut warnings) = (0_u64, 0_u64);
            let budget = self.1.get();
            while let Some(item) = seq.next_element_seed(Fields("finding", self.1))? {
                errors += u64::from(item["severity"] == "error");
                warnings += u64::from(item["severity"] == "warning");
                self.1.set(budget);
            }
            return Ok(serde_json::json!({"errors":errors,"warnings":warnings}));
        }
        if self.0 == "bodies" {
            let (mut count, mut faces) = (0_u64, 0_u64);
            let mut volume = Some(0.0);
            let mut min = [f64::INFINITY; 3];
            let mut max = [f64::NEG_INFINITY; 3];
            let budget = self.1.get();
            while let Some(body) = seq.next_element_seed(Fields("body", self.1))? {
                let invalid = || serde::de::Error::custom("invalid body");
                faces = faces
                    .checked_add(body["faces"].as_u64().ok_or_else(invalid)?)
                    .ok_or_else(invalid)?;
                count += 1;
                self.1.set(budget);
                volume = volume
                    .zip(finite(&body["volume_mm3"]))
                    .map(|(a, b)| a + b)
                    .filter(|n| n.is_finite());
                for i in 0..3 {
                    let lo = finite(&body["bbox"]["min"][i]).ok_or_else(invalid)?;
                    let hi = finite(&body["bbox"]["max"][i]).ok_or_else(invalid)?;
                    if hi < lo {
                        return Err(invalid());
                    }
                    min[i] = min[i].min(lo);
                    max[i] = max[i].max(hi);
                }
            }
            return Ok(serde_json::json!({"measure":{"document":{
                "bodies":count,"faces":faces,
                "closed_volume":volume.map(|v| serde_json::json!({"status":"measured","value":v})),
                "bbox":if count == 0 { Value::Null } else { serde_json::json!({"status":"measured","min":min,"max":max}) }
            }}}));
        }
        let mut out = Vec::new();
        // Scan every loss, but retain at most 50 distinct codes, including late codes.
        let mut codes = BTreeSet::new();
        loop {
            let budget = self.1.get();
            let Some(item) = seq.next_element_seed(Fields("item", self.1))? else {
                break;
            };
            if self.0 == "losses" {
                let wrapper = serde_json::json!({"decode_report":{"losses":[item]}});
                losses(&wrapper, &mut codes);
                self.1.set(budget);
            } else if out.len() < if self.0 == "report_losses" { 51 } else { 50 } {
                self.charge::<S::Error>(64)?;
                out.push(item);
            } else {
                self.1.set(budget);
            }
        }
        if self.0 == "losses" {
            out = codes
                .into_iter()
                .map(|code| serde_json::json!({"code":code}))
                .collect();
        }
        Ok(Value::Array(out))
    }
}
