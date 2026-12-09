//! Best-effort embedded previews. No renderer, external process, or upload failure.
use super::{Temporary, MAX_PREVIEW_BYTES};
use std::{
    cell::Cell,
    fs::File,
    io::{self, Cursor, Read, Seek, SeekFrom, Write},
    path::{Path, PathBuf},
    rc::Rc,
};

const MAX_ENTRIES: usize = 2000;
const MAX_COMPRESSED: u64 = 4 * 1024 * 1024;
const MAX_ENTRY: usize = 16 * 1024 * 1024;
// Bound CFB metadata allocation too; larger OLE documents are skipped.
const MAX_OLE: usize = 32 * 1024 * 1024;
const MAX_READ: u64 = 64 * 1024 * 1024;
static WORKER: tokio::sync::Semaphore = tokio::sync::Semaphore::const_new(1);

// Register synchronously so tests can join even jobs still waiting for WORKER.
#[cfg(test)]
static TEST_JOBS: std::sync::Mutex<Vec<(PathBuf, tokio::task::JoinHandle<()>)>> =
    std::sync::Mutex::new(Vec::new());

#[cfg(test)]
pub(crate) async fn wait_for_tests(data: &Path) {
    let jobs = {
        let mut pending = TEST_JOBS.lock().unwrap();
        let mut jobs = Vec::new();
        let mut i = 0;
        while i < pending.len() {
            if pending[i].0 == data {
                jobs.push(pending.swap_remove(i).1);
            } else {
                i += 1;
            }
        }
        jobs
    };
    for job in jobs {
        job.await.unwrap();
    }
}

pub(super) fn schedule(data: PathBuf, id: i64, ext: String) {
    let dir = data.join("pairs").join(id.to_string());
    if let Ok(runtime) = tokio::runtime::Handle::try_current() {
        let job = runtime.spawn(async move {
            let Ok(_permit) = WORKER.acquire().await else {
                return;
            };
            let _ = tokio::task::spawn_blocking(move || run(&dir, &ext)).await;
        });
        #[cfg(test)]
        TEST_JOBS.lock().unwrap().push((data, job));
        #[cfg(not(test))]
        drop(job);
    } else {
        // Synchronous bundle tests; production bundle processing has a Tokio handle.
        run(&dir, &ext);
    }
}

pub(crate) fn run(dir: &Path, ext: &str) {
    let dest = dir.join("preview.png");
    if dest.exists() || dir.join("embedded-preview.txt").exists() {
        return;
    }
    // Create staging before reading. If bundle recovery removes/reuses this pair ID,
    // its staging directory disappears too, so an old job cannot publish into it.
    let temp = Temporary(dir.join(format!(".embedded-{:032x}", rand::random::<u128>())));
    if std::fs::create_dir(&temp.0).is_err() {
        return;
    }
    let result = std::panic::catch_unwind(|| extract(&dir.join(format!("native.{ext}")), ext))
        .ok()
        .flatten();
    let status = match result {
        Some(bytes) => {
            // Publish a complete file without replacing a checker preview that won the race.
            let publish = || -> io::Result<()> {
                use std::os::unix::fs::OpenOptionsExt;
                let path = temp.0.join("preview.png");
                let mut out = std::fs::OpenOptions::new()
                    .write(true)
                    .create_new(true)
                    .mode(0o600)
                    .open(&path)?;
                out.write_all(&bytes)?;
                out.flush()?;
                std::fs::hard_link(path, &dest)
            };
            if publish().is_ok() || dest.exists() {
                "embedded thumbnail saved\n"
            } else {
                "no embedded thumbnail\n"
            }
        }
        None => "no embedded thumbnail\n",
    };
    // Diagnostic only: never change pair/check status or make an upload fail.
    let outcome = temp.0.join("outcome");
    if std::fs::write(&outcome, status).is_ok() {
        let _ = std::fs::hard_link(outcome, dir.join("embedded-preview.txt"));
    }
}

fn extract(path: &Path, ext: &str) -> Option<Vec<u8>> {
    let bytes = match ext {
        "fcstd" | "f3d" | "f3z" => {
            let file = File::open(path).ok()?;
            let mut input = Budget::new(file).ok()?;
            let mut remaining = MAX_ENTRIES;
            zip_thumbnail(&mut input, ext, &mut remaining)??
        }
        "sldprt" | "sldasm" | "slddrw" | "ipt" | "iam" | "idw" => {
            let file = File::open(path).ok()?;
            if file.metadata().ok()?.len() > MAX_OLE as u64 {
                return None;
            }
            let bytes = bounded(file, MAX_OLE)?;
            // Reject impossible sector counts before the CFB reader allocates tables.
            let sector = match u16_at(&bytes, 30)? {
                9 => 512usize,
                12 => 4096usize,
                _ => return None,
            };
            let sectors = bytes.len() / sector;
            for offset in [40, 44, 64, 72] {
                if u32_at(&bytes, offset)? as usize > sectors {
                    return None;
                }
            }
            let input = Budget::new(Cursor::new(bytes)).ok()?;
            let mut ole = cfb::CompoundFile::open(input).ok()?;
            let inventor = matches!(ext, "ipt" | "iam" | "idw");
            let name = if inventor {
                "/\u{5}SummaryInformation"
            } else {
                "/PreviewPNG"
            };
            let stream = ole.open_stream(name).ok()?;
            let bytes = bounded(stream, MAX_ENTRY)?;
            if inventor {
                summary_thumbnail(&bytes)?
            } else {
                bytes
            }
        }
        _ => return None,
    };
    valid_png(&bytes).then_some(bytes)
}

fn bounded(reader: impl Read, cap: usize) -> Option<Vec<u8>> {
    let mut bytes = Vec::new();
    reader.take(cap as u64 + 1).read_to_end(&mut bytes).ok()?;
    (bytes.len() <= cap).then_some(bytes)
}

/// Both total I/O and seek offsets are bounded, including parser retries on malformed ZIPs.
struct Budget<R> {
    inner: R,
    len: u64,
    left: u64,
    mask_before: Rc<Cell<u64>>,
}
impl<R: Read + Seek> Budget<R> {
    fn new(mut inner: R) -> io::Result<Self> {
        let len = inner.seek(SeekFrom::End(0))?;
        inner.seek(SeekFrom::Start(0))?;
        Ok(Self {
            inner,
            len,
            left: MAX_READ,
            mask_before: Rc::new(Cell::new(0)),
        })
    }
}
impl<R: Read + Seek> Read for Budget<R> {
    fn read(&mut self, buf: &mut [u8]) -> io::Result<usize> {
        if self.left == 0 {
            return Err(io::Error::other("thumbnail read budget"));
        }
        let len = buf.len().min(self.left as usize);
        let pos = self.inner.stream_position()?;
        let n = if pos < self.mask_before.get() {
            let n = len.min((self.mask_before.get() - pos) as usize);
            buf[..n].fill(0);
            self.inner.seek(SeekFrom::Current(n as i64))?;
            n
        } else {
            self.inner.read(&mut buf[..len])?
        };
        self.left -= n as u64;
        Ok(n)
    }
}
impl<R: Read + Seek> Seek for Budget<R> {
    fn seek(&mut self, pos: SeekFrom) -> io::Result<u64> {
        let offset = match pos {
            SeekFrom::Start(n) => i128::from(n),
            SeekFrom::End(n) => i128::from(self.len) + i128::from(n),
            SeekFrom::Current(n) => i128::from(self.inner.stream_position()?) + i128::from(n),
        };
        if offset < 0 || offset > i128::from(self.len) {
            return Err(io::Error::other("thumbnail seek budget"));
        }
        self.inner.seek(SeekFrom::Start(offset as u64))
    }
}

/// Preflight ZIP32 directory counts and bytes BEFORE zip allocates its directory.
/// ZIP64 and self-extracting archives are deliberately unsupported for thumbnails.
fn directory<R: Read + Seek>(input: &mut Budget<R>, remaining: &mut usize) -> Option<u64> {
    let tail_len = input.len.min(65557) as usize;
    input.seek(SeekFrom::End(-(tail_len as i64))).ok()?;
    let mut tail = vec![0; tail_len];
    input.read_exact(&mut tail).ok()?;
    let pos = tail.windows(4).rposition(|s| s == b"PK\x05\x06")?;
    let end = tail.get(pos..)?;
    if end.len() != 22 + usize::from(u16_at(end, 20)?)
        || u32_at(end, 4)? != 0
        || u16_at(end, 8)? != u16_at(end, 10)?
    {
        return None;
    }
    let count = usize::from(u16_at(end, 10)?);
    if count == 0 || count > *remaining {
        return None;
    }
    *remaining -= count;
    let size = u32_at(end, 12)? as usize;
    let start = u64::from(u32_at(end, 16)?);
    if size > 2 * 1024 * 1024 || start + size as u64 != input.len - end.len() as u64 {
        return None;
    }
    input.seek(SeekFrom::Start(start)).ok()?;
    let mut cd = vec![0; size];
    input.read_exact(&mut cd).ok()?;
    // No alternative EOCD/ZIP64 records for zip's error recovery to interpret.
    if cd
        .windows(4)
        .chain(end[4..].windows(4))
        .any(|s| s == b"PK\x05\x06" || s == b"PK\x06\x06" || s == b"PK\x06\x07")
    {
        return None;
    }
    let mut at = 0usize;
    for _ in 0..count {
        let h = cd.get(at..at.checked_add(46)?)?;
        if &h[..4] != b"PK\x01\x02" || u16_at(h, 34)? != 0 {
            return None;
        }
        let name = usize::from(u16_at(h, 28)?);
        let extra = usize::from(u16_at(h, 30)?);
        let comment = usize::from(u16_at(h, 32)?);
        at = at.checked_add(46 + name + extra + comment)?;
        // Reject ZIP64 extra fields, which can override the preflighted counts/sizes.
        let mut fields = cd.get(at.checked_sub(extra + comment)?..at.checked_sub(comment)?)?;
        while !fields.is_empty() {
            if u16_at(fields, 0)? == 1 {
                return None;
            }
            fields = fields.get(4 + usize::from(u16_at(fields, 2)?)..)?;
        }
        cd.get(..at)?;
    }
    (at == size).then_some(start)
}

fn zip_thumbnail<R: Read + Seek>(
    input: &mut Budget<R>,
    ext: &str,
    remaining: &mut usize,
) -> Option<Option<Vec<u8>>> {
    let start = directory(input, remaining)?;
    // During directory parsing, hide file data from zip's EOCD error recovery.
    // Only the preflighted directory/footer can supply parser metadata.
    let mask = Rc::clone(&input.mask_before);
    mask.set(start);
    let config = zip::read::Config {
        archive_offset: zip::read::ArchiveOffset::Known(0),
    };
    let mut archive = zip::ZipArchive::with_config(config, &mut *input).ok()?;
    mask.set(0);
    let mut largest = None;
    let mut nested = None;
    for i in 0..archive.len() {
        let f = archive.by_index(i).ok()?;
        let name = f.name().to_ascii_lowercase();
        if ext == "f3z" && nested.is_none() && name.ends_with(".f3d") {
            nested = Some(i);
        }
        let candidate = if ext == "fcstd" {
            name == "thumbnails/thumbnail.png"
        } else {
            name.ends_with(".png") && (name.contains("thumb") || name.contains("preview"))
        };
        if candidate && largest.is_none_or(|(_, size)| f.size() > size) {
            largest = Some((i, f.size()));
        }
    }
    let read_entry = |archive: &mut zip::ZipArchive<&mut Budget<R>>, i| {
        let f = archive.by_index(i).ok()?;
        if f.compressed_size() > MAX_COMPRESSED || f.size() > MAX_ENTRY as u64 {
            return None;
        }
        bounded(f, MAX_ENTRY)
    };
    let mut best = match largest {
        Some((i, _)) => Some(read_entry(&mut archive, i)?),
        None => None,
    };
    if let Some(i) = nested {
        let bytes = read_entry(&mut archive, i)?;
        let mut nested = Budget::new(Cursor::new(bytes)).ok()?;
        if let Some(bytes) = zip_thumbnail(&mut nested, "f3d", remaining)? {
            if best.as_ref().is_none_or(|b| bytes.len() > b.len()) {
                best = Some(bytes);
            }
        }
    }
    Some(best)
}

fn valid_png(bytes: &[u8]) -> bool {
    if bytes.len() > MAX_PREVIEW_BYTES || !bytes.starts_with(b"\x89PNG\r\n\x1a\n") {
        return false;
    }
    let mut decoder = png::Decoder::new(bytes);
    decoder.set_limits(png::Limits { bytes: MAX_ENTRY });
    decoder
        .read_header_info()
        .is_ok_and(|info| (1..=4096).contains(&info.width) && (1..=4096).contains(&info.height))
}

fn u16_at(bytes: &[u8], at: usize) -> Option<u16> {
    Some(u16::from_le_bytes(
        bytes.get(at..at.checked_add(2)?)?.try_into().ok()?,
    ))
}
fn u32_at(bytes: &[u8], at: usize) -> Option<u32> {
    Some(u32::from_le_bytes(
        bytes.get(at..at.checked_add(4)?)?.try_into().ok()?,
    ))
}

fn summary_thumbnail(bytes: &[u8]) -> Option<Vec<u8>> {
    // MS-OLEPS: property set header, FMTID_SummaryInformation, section table.
    const FMTID: [u8; 16] = [
        0xe0, 0x85, 0x9f, 0xf2, 0xf9, 0x4f, 0x68, 0x10, 0xab, 0x91, 0x08, 0x00, 0x2b, 0x27, 0xb3,
        0xd9,
    ];
    if u16_at(bytes, 0)? != 0xfffe {
        return None;
    }
    let sets = u32_at(bytes, 24)? as usize;
    if sets > 16 {
        return None;
    }
    for i in 0..sets {
        let entry = 28 + i * 20;
        if bytes.get(entry..entry + 16)? != FMTID {
            continue;
        }
        let offset = u32_at(bytes, entry + 16)? as usize;
        let size = u32_at(bytes, offset)? as usize;
        let section = bytes.get(offset..offset.checked_add(size)?)?;
        let count = u32_at(section, 4)? as usize;
        if count > 2000 || 8 + count * 8 > section.len() {
            return None;
        }
        for j in 0..count {
            let entry = 8 + j * 8;
            if u32_at(section, entry)? != 17 {
                continue;
            }
            let offset = u32_at(section, entry + 4)? as usize;
            let value = section.get(offset..)?;
            if u32_at(value, 0)? != 71 {
                return None; // VT_CF
            }
            let size = u32_at(value, 4)? as usize;
            let clip = value.get(8..8usize.checked_add(size)?)?;
            // ClipboardData includes the four-byte format; -1 means a Windows format ID.
            let (format, payload) = if u32_at(clip, 0)? == u32::MAX {
                (Some(u32_at(clip, 4)?), clip.get(8..)?)
            } else {
                (None, clip.get(4..)?)
            };
            if payload.starts_with(b"\x89PNG\r\n\x1a\n") {
                return Some(payload.to_vec());
            }
            if matches!(format, Some(2 | 8)) || matches!(u32_at(clip, 0)?, 2 | 8) {
                return dib_png(payload);
            }
            return None;
        }
    }
    None
}

/// Uncompressed Windows BITMAPINFOHEADER/V4/V5, indexed or BGR/BGRX pixels.
/// Other clipboard formats and compressed/bitfield DIBs are safely skipped.
fn dib_png(dib: &[u8]) -> Option<Vec<u8>> {
    let header = u32_at(dib, 0)? as usize;
    if !matches!(header, 40 | 108 | 124) || u16_at(dib, 12)? != 1 || u32_at(dib, 16)? != 0 {
        return None;
    }
    let width = u32_at(dib, 4)? as i32;
    let signed_height = u32_at(dib, 8)? as i32;
    let height = signed_height.checked_abs()?;
    if !(1..=4096).contains(&width) || !(1..=4096).contains(&height) {
        return None;
    }
    let (width, height) = (width as usize, height as usize);
    let bits = usize::from(u16_at(dib, 14)?);
    if !matches!(bits, 1 | 4 | 8 | 24 | 32) {
        return None;
    }
    let used = u32_at(dib, 32)? as usize;
    let colors = if bits <= 8 {
        if used == 0 {
            1 << bits
        } else {
            used
        }
    } else {
        used
    };
    if colors > 256 || (bits <= 8 && colors > 1 << bits) {
        return None;
    }
    let palette = dib.get(header..header + colors * 4)?;
    let stride = (width * bits).div_ceil(32) * 4;
    let start = header + colors * 4;
    let pixels = dib.get(start..start.checked_add(stride * height)?)?;
    // At most 48 MiB, one worker at a time; no image decompression is needed.
    let mut rgb = vec![0; width * height * 3];
    for y in 0..height {
        let source_y = if signed_height > 0 { height - 1 - y } else { y };
        let row = &pixels[source_y * stride..(source_y + 1) * stride];
        for x in 0..width {
            let bgr = if bits <= 8 {
                let index = match bits {
                    1 => (row[x / 8] >> (7 - x % 8)) & 1,
                    4 => (row[x / 2] >> (4 * (1 - x % 2))) & 15,
                    _ => row[x],
                } as usize;
                palette.get(index * 4..index * 4 + 3)?
            } else {
                let offset = x * (bits / 8);
                row.get(offset..offset + 3)?
            };
            rgb[(y * width + x) * 3..(y * width + x + 1) * 3]
                .copy_from_slice(&[bgr[2], bgr[1], bgr[0]]);
        }
    }
    let mut out = CappedPng(Vec::new());
    {
        let mut encoder = png::Encoder::new(&mut out, width as u32, height as u32);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        encoder.set_compression(png::Compression::Fast);
        let mut writer = encoder.write_header().ok()?;
        writer.write_image_data(&rgb).ok()?;
    }
    valid_png(&out.0).then_some(out.0)
}

struct CappedPng(Vec<u8>);
impl Write for CappedPng {
    fn write(&mut self, bytes: &[u8]) -> io::Result<usize> {
        if bytes.len() > MAX_PREVIEW_BYTES.saturating_sub(self.0.len()) {
            return Err(io::Error::other("thumbnail PNG size limit"));
        }
        self.0.extend_from_slice(bytes);
        Ok(bytes.len())
    }
    fn flush(&mut self) -> io::Result<()> {
        Ok(())
    }
}

#[cfg(test)]
pub(crate) fn fixture_png(width: u32, height: u32) -> Vec<u8> {
    let mut bytes = Vec::new();
    {
        let mut encoder = png::Encoder::new(&mut bytes, width, height);
        encoder.set_color(png::ColorType::Rgb);
        encoder.set_depth(png::BitDepth::Eight);
        let mut writer = encoder.write_header().unwrap();
        writer
            .write_image_data(&vec![42; width as usize * height as usize * 3])
            .unwrap();
    }
    bytes
}

#[cfg(test)]
pub(crate) fn fixture_zip(files: &[(&str, &[u8])]) -> Vec<u8> {
    let mut zip = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, bytes) in files {
        zip.start_file(*name, zip::write::SimpleFileOptions::default())
            .unwrap();
        zip.write_all(bytes).unwrap();
    }
    zip.finish().unwrap().into_inner()
}
