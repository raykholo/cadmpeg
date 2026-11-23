#!/usr/bin/env python3
"""Strip a private identity from local Fusion archives; never overwrite inputs.

Python 3.14, stdlib only. Diagnostics contain status/exception types, never values.
Nested streams must fit their original byte spans or the candidate is rejected.
"""
import argparse
import copy
from compression import zstd
from contextlib import nullcontext
import io
import json
from pathlib import Path
import re
import struct
import subprocess
import sys
import zipfile
import zlib

try:
    from . import f3d_privacy_scan as scan
except ImportError:
    import f3d_privacy_scan as scan


class StripError(Exception):
    pass


class ResidualIdentityError(StripError):
    pass


def frame_options(frame):
    """FCS is present for single-segment frames or a nonzero FCS field flag."""
    if frame[:4] != b'\x28\xb5\x2f\xfd' or len(frame) < 6:
        raise StripError()
    descriptor = frame[4]
    info = zstd.get_frame_info(frame)
    if info.dictionary_id:
        raise StripError()
    return {zstd.CompressionParameter.content_size_flag: int(bool(descriptor & 0xe0)),
            zstd.CompressionParameter.checksum_flag: int(bool(descriptor & 4)),
            zstd.CompressionParameter.compression_level: 3}


class EncodedTerms(list):
    """Encoded replacements with the shared scanner's text matching rules."""
    def __init__(self, pairs, patterns):
        super().__init__(pairs)
        self.patterns = patterns


def encoded_terms(identity, generic=None, ignored=None):
    terms, patterns = set(), []
    for field, text, part in scan.identity_terms(identity, generic, ignored):
        patterns.append((field, scan.term_pattern(text, part)))
        for encoding in ('utf-8', 'utf-16le'):
            raw = text.encode(encoding)
            neutral = b'x\x00' * (len(raw)//2) if encoding == 'utf-16le' else b'x'*len(raw)
            terms.add((raw, neutral))
    # Neutralize the user-directory prefix as well as its account component.
    # Leaving /Users/ or C:\Users\ would still trigger the strict path scanner.
    patterns.append(('local_path', re.compile(
        r"(?:[a-z]:[\\/]Users[\\/]|/(?:Users|home)/)[^\\/\s\x00<>\"']+", re.I)))
    return EncodedTerms(sorted(terms, key=lambda pair: -len(pair[0])), patterns)


def replace(data, terms):
    # Match on original decoded text, preserving byte/code-unit lengths.
    result = bytearray(data)
    for start, end, field, encoding in scan.spans(data, terms.patterns):
        fill = b'x\x00' if encoding == 'utf-16le' else b'x'
        replacement = bytearray(fill*((end-start)//len(fill)))
        if field == 'local_path':
            # Preserve path separators, drive syntax and every byte offset.
            unit = len(fill)
            separators = {c.encode(encoding) for c in '/\\:'}
            for offset in range(start, end, unit):
                if data[offset:offset+unit] in separators:
                    replacement[offset-start:offset-start+unit] = data[offset:offset+unit]
        result[start:end] = replacement
    return bytes(result)


def deflate_exact(data, mode, target):
    """Use empty DEFLATE blocks to preserve the compressed span, never junk bytes."""
    levels = (6, 5, 7, 4, 8, 9, 3, 2, 1, 0)
    # Other memory levels and strategies make different, equally valid streams of other lengths.
    variants = [(level, 8, zlib.Z_DEFAULT_STRATEGY) for level in levels]
    variants += [(level, mem, strategy) for strategy in (zlib.Z_DEFAULT_STRATEGY, zlib.Z_FILTERED, zlib.Z_RLE, zlib.Z_FIXED)
                 for mem in (8, 9, 7, 6, 5, 4, 3, 2, 1) for level in levels if (level, mem, strategy) not in variants]
    for level, mem, strategy in variants:
        c = zlib.compressobj(level, zlib.DEFLATED, mode, mem, strategy)
        packed = c.compress(data)+c.flush()
        if len(packed) == target:
            return packed
    # Flushing before the end adds a small empty block first, which lengthens the stream by one to a few bytes.
    for flushes in ((zlib.Z_PARTIAL_FLUSH,), (zlib.Z_BLOCK,), (zlib.Z_SYNC_FLUSH,), (zlib.Z_FULL_FLUSH,)):
        for level, mem, strategy in variants:
            c = zlib.compressobj(level, zlib.DEFLATED, mode, mem, strategy)
            packed = c.compress(data)
            for flush in flushes:
                packed += c.flush(flush)
            packed += c.flush()
            if len(packed) == target and zlib.decompress(packed, mode) == data:
                return packed
    # Z_SYNC_FLUSH ends on a byte boundary with BFINAL=0. Append empty
    # fixed blocks (10 bits each) then a final empty stored block and Adler32.
    for level, mem, strategy in variants:
        c = zlib.compressobj(level, zlib.DEFLATED, mode, mem, strategy)
        prefix = c.compress(data)+c.flush(zlib.Z_SYNC_FLUSH)
        trailer = struct.pack('>I', zlib.adler32(data)) if mode == 15 else b''
        room = target-len(prefix)-len(trailer)
        if room < 5:
            continue
        # Only a few counts can produce the requested byte length.
        for count in range(max(0, (8*(room-5)-3)//10-1), max(0, 8*(room-4)//10)+1):
            bit_count = count*10+3
            size = (bit_count+7)//8+4
            if size != room:
                continue
            bits = bytearray(size-4)
            for n in range(count):
                bit = n*10+1  # nonfinal fixed block: 0,1,0; EOB: seven zero bits
                bits[bit//8] |= 1 << (bit%8)
            bit = count*10  # final stored block: 1,0,0
            bits[bit//8] |= 1 << (bit%8)
            packed = prefix+bytes(bits)+b'\x00\x00\xff\xff'+trailer
            if zlib.decompress(packed, mode) == data:
                return packed
    # A gap of 2 to 4 bytes (too small for the stored final block above) is filled with empty fixed blocks,
    # the last one BFINAL=1 (10 bits each: 3 header bits, then the 7-bit end-of-block code).
    for level, mem, strategy in variants:
        c = zlib.compressobj(level, zlib.DEFLATED, mode, mem, strategy)
        prefix = c.compress(data)+c.flush(zlib.Z_SYNC_FLUSH)
        trailer = struct.pack('>I', zlib.adler32(data)) if mode == 15 else b''
        room = target-len(prefix)-len(trailer)
        for count in range(1, 5):
            if (10*count+7)//8 != room:
                continue
            bits = bytearray(room)
            for n in range(count):
                bit = n*10
                if n == count-1:
                    bits[bit//8] |= 1 << (bit%8)   # BFINAL
                bits[(bit+1)//8] |= 1 << ((bit+1)%8)   # BTYPE 01: fixed codes
            packed = prefix+bytes(bits)+trailer
            try:
                if zlib.decompress(packed, mode) == data:
                    return packed
            except zlib.error:
                pass
    raise StripError()


def zstd_exact(data, original):
    options = frame_options(original)
    for level in (3, 2, 4, 5, 6, 7, 8, 9, 1):
        packed = zstd.compress(data, options={**options, zstd.CompressionParameter.compression_level: level})
        gap = len(original)-len(packed)
        if gap == 0:
            return packed
        if gap >= 8:
            # A standard skippable frame fills the original framed stream span.
            return packed+b'\x50\x2a\x4d\x18'+struct.pack('<I', gap-8)+bytes(gap-8)
    raise StripError()


def strip_nested_zip(data, terms, depth, budget):
    """Edit nested ZIPs in place, preserving spans and repairing both CRCs."""
    cleaned = bytearray(replace(data, terms))
    with zipfile.ZipFile(io.BytesIO(data)) as archive:
        central = archive.start_dir
        names = set()
        for info in archive.infolist():
            renamed = member_name(info.filename, terms)
            if renamed in names:
                raise StripError()
            names.add(renamed)
            name = renamed.encode('utf-8' if info.flag_bits & 0x800 else 'cp437')
            local = info.header_offset
            if data[local:local+4] != b'PK\x03\x04' or data[central:central+4] != b'PK\x01\x02':
                raise StripError()
            local_name, local_extra = struct.unpack_from('<HH', data, local+26)
            central_name, central_extra, central_comment = struct.unpack_from('<HHH', data, central+28)
            if len(name) != local_name or len(name) != central_name:
                raise StripError()
            start = local+30+local_name+local_extra
            end = start+info.compress_size
            original = archive.read(info)
            child = strip_blob(original, terms, depth+1, budget)
            if child == original:
                packed = data[start:end]
            elif info.compress_type == zipfile.ZIP_STORED:
                packed = child
            elif info.compress_type == zipfile.ZIP_DEFLATED:
                packed = deflate_exact(child, -15, info.compress_size)
            elif info.compress_type == zipfile.ZIP_ZSTANDARD:
                packed = zstd_exact(child, data[start:end])
            else:
                raise StripError()
            if len(packed) != info.compress_size:
                raise StripError()
            cleaned[start:end] = packed
            cleaned[local+30:local+30+local_name] = name
            cleaned[central+46:central+46+central_name] = name
            crc = zlib.crc32(child)
            struct.pack_into('<I', cleaned, central+16, crc)
            if info.flag_bits & 8:
                descriptor = end+4 if data[end:end+4] == b'PK\x07\x08' else end
                struct.pack_into('<I', cleaned, descriptor, crc)
            else:
                struct.pack_into('<I', cleaned, local+14, crc)
            central += 46+central_name+central_extra+central_comment
    result = bytes(cleaned)
    with zipfile.ZipFile(io.BytesIO(result)) as archive:
        if archive.testzip() is not None:
            raise StripError()
    return result


def strip_blob(data, terms, depth=0, budget=None):
    if budget is None:
        budget = [0, {}]
    if data in budget[1]:
        return budget[1][data]
    budget[0] += len(data)
    if depth > scan.MAX_DEPTH or len(data) > scan.MAX_BYTES or budget[0] > scan.MAX_TOTAL:
        raise StripError()
    if zipfile.is_zipfile(io.BytesIO(data)):
        cleaned = strip_nested_zip(data, terms, depth, budget)
        budget[1][data] = cleaned
        return cleaned
    view = scan.png_view(data)
    if view is not None:
        # A PNG that checks out exactly and has nothing to strip outside its compressed IDAT bytes is left byte for
        # byte alone (editing deflate output would corrupt it; see scan.png_view). Otherwise the general path.
        masked, raster = view
        budget[0] += len(raster)
        if not scan.spans(masked, terms.patterns) and not scan.spans(raster, terms.patterns):
            # Streams carried by other chunks (iCCP, zTXt, ...) must need no edit either.
            if all(strip_blob(inflated, terms, depth+1, budget) == inflated
                   for _, _, _, inflated in scan.embedded_streams(masked)):
                budget[1][data] = data
                return data
    edits = []
    for start, end, mode, inflated in scan.embedded_streams(data):
        if edits and start < edits[-1][1]:
            continue
        child = strip_blob(inflated, terms, depth+1, budget)
        if child != inflated:
            packed = zstd_exact(child, data[start:end]) if mode == 'zstd' else deflate_exact(child, mode, end-start)
            edits.append((start, end, packed))
    cleaned = replace(data, terms)
    for start, end, packed in reversed(edits):
        cleaned = cleaned[:start]+packed+cleaned[end:]
    if len(cleaned) != len(data):
        raise StripError()
    budget[1][data] = cleaned
    return cleaned


class FrameCompressor:
    def __init__(self, options):
        self.options, self.parts = options, []

    def compress(self, data):
        self.parts.append(bytes(data))
        return b''

    def flush(self):
        return zstd.compress(b''.join(self.parts), options=self.options)


class FrameZipFile(zipfile.ZipFile):
    """Use ZipFile's CRC/header writer with a frame-aware stdlib compressor."""
    zstd_options = None

    def _open_to_write(self, info, force_zip64=False):
        writer = super()._open_to_write(info, force_zip64=force_zip64)
        if info.compress_type == zipfile.ZIP_ZSTANDARD and self.zstd_options is not None:
            writer._compressor = FrameCompressor(self.zstd_options)
        return writer


def compressed_member(path, info):
    with (nullcontext(path) if hasattr(path, 'read') else open(path, 'rb')) as stream:
        stream.seek(info.header_offset+26)
        name_len, extra_len = struct.unpack('<HH', stream.read(4))
        stream.seek(info.header_offset+30+name_len+extra_len)
        return stream.read(info.compress_size)


def member_name(name, terms):
    renamed = replace(name.encode('utf-8'), terms).decode('utf-8')
    # A name must agree with its references in both supported encodings.
    # Reject incompatible Unicode byte/code-unit widths rather than break links.
    if renamed.encode('utf-16le') != replace(name.encode('utf-16le'), terms):
        raise StripError()
    return renamed


def reference_counts(data, needles, depth=0, budget=None):
    """Count references in a blob and all decoded embedded streams, bounded."""
    if budget is None:
        budget = [0, {}]
    if depth > scan.MAX_DEPTH:
        raise StripError()
    if data in budget[1]:
        return budget[1][data]
    budget[0] += len(data)
    if len(data) > scan.MAX_BYTES or budget[0] > scan.MAX_TOTAL:
        raise StripError()
    counts = [data.count(needle) for needle in needles]
    for _, _, _, inflated in scan.embedded_streams(data):
        child = reference_counts(inflated, needles, depth+1, budget)
        counts = [a+b for a, b in zip(counts, child)]
    budget[1][data] = counts
    return counts


def check_renamed_references(before, after, renamed):
    """Compare each ZIP surface independently, including nested references."""
    if not renamed:
        return
    for encoding in ('utf-8', 'utf-16le'):
        old_names = [old.encode(encoding) for old, _ in renamed]
        new_names = [new.encode(encoding) for _, new in renamed]
        old_budget, new_budget = [0, {}], [0, {}]
        def check(old_data, new_data):
            a = reference_counts(old_data, old_names, budget=old_budget)
            b = reference_counts(new_data, old_names+new_names, budget=new_budget)
            if any(b[:len(old_names)]) or a != b[len(old_names):]:
                raise StripError()
        check(before.comment, after.comment)
        for old, new in zip(before.infolist(), after.infolist()):
            check(old.filename.encode(encoding), new.filename.encode(encoding))
            check(old.extra, new.extra)
            check(old.comment, new.comment)
            check(before.read(old), after.read(new))
    # Also reject old names in physical headers or compressed output bytes.
    after.fp.seek(0)
    raw = after.fp.read()
    if any(old.encode(encoding) in raw for old, _ in renamed
           for encoding in ('utf-8', 'utf-16le')):
        raise StripError()


def self_check(original, candidate, terms=None):
    with zipfile.ZipFile(original) as before, zipfile.ZipFile(candidate) as after:
        a, b = before.infolist(), after.infolist()
        if len(a) != len(b):
            raise StripError()
        renamed = []
        for old, new in zip(a, b):
            if (old.file_size, old.compress_type) != (new.file_size, new.compress_type):
                raise StripError()
            if terms is not None and member_name(old.filename, terms) != new.filename:
                raise StripError()
            if old.filename != new.filename:
                renamed.append((old.filename, new.filename))
            old_data, new_data = before.read(old), after.read(new)
            if len(old_data) != len(new_data):
                raise StripError()
            if zipfile.is_zipfile(io.BytesIO(old_data)):
                self_check(io.BytesIO(old_data), io.BytesIO(new_data), terms)
            if old.compress_type == zipfile.ZIP_ZSTANDARD:
                if frame_options(compressed_member(original, old)) != frame_options(compressed_member(candidate, new)):
                    raise StripError()
        if after.testzip() is not None:
            raise StripError()
        check_renamed_references(before, after, renamed)


def measure_equal(original, candidate):
    executable = Path.home()/'.local/lib/fixtures-large/cadmpeg'
    if not executable.exists():
        return False
    results = []
    for path in (original, candidate):
        run = subprocess.run([str(executable), 'measure', '--json', '--limits', 'service', str(path)], capture_output=True, timeout=180)
        if run.returncode:
            raise StripError()
        results.append(json.loads(run.stdout))
    def metrics(value):
        measure = value['measure']
        document = measure['document']
        if (value['status'] != 'ok' or document['closed_volume']['status'] != 'measured'
                or document['closed_volume']['unit'] != 'mm3'
                or len(measure['bodies']) != document['bodies']):
            raise StripError()
        return (document['bodies'], document['faces'], document['closed_volume']['value'],
                [(body['faces'], body['volume']['value']) for body in measure['bodies']])
    a, b = map(metrics, results)
    if a != b:
        raise StripError()
    return True


def strip_archive(source, destination, identity, measure=True, generic=None):
    slot = scan._acquire_slot()
    try:
        return _strip_archive(source, destination, identity, measure, generic)
    finally:
        slot.close()


def _strip_archive(source, destination, identity, measure=True, generic=None):
    source, destination = Path(source), Path(destination)
    if source.resolve() == destination.resolve() or destination.exists():
        raise StripError()
    terms = encoded_terms(identity, generic)
    patterns = scan.identity_patterns(identity, generic)
    created = False
    try:
        with zipfile.ZipFile(source) as archive, FrameZipFile(destination, 'x') as out:
            created = True
            budget = [0, {}]
            names = set()
            out.comment = replace(archive.comment, terms)
            for old in archive.infolist():
                info = copy.copy(old)
                info.filename = member_name(old.filename, terms)
                info.orig_filename = info.filename
                if info.filename in names:
                    raise StripError()
                names.add(info.filename)
                # Preserve structural ZIP extras; only replace identity bytes.
                info.extra = replace(old.extra, terms)
                info.comment = replace(old.comment, terms)
                if old.compress_type == zipfile.ZIP_ZSTANDARD:
                    out.zstd_options = frame_options(compressed_member(source, old))
                elif old.compress_type not in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED):
                    raise StripError()
                out.writestr(info, strip_blob(archive.read(old), terms, budget=budget))
        self_check(source, destination, terms)
        if scan.scan_archive(destination, patterns):
            raise ResidualIdentityError()
        return measure_equal(source, destination) if measure else False
    except BaseException:
        if created:
            destination.unlink(missing_ok=True)
        raise


def main(argv=None):
    scan.hold_slot_for_process()   # shared 2-slot memory cap with the scans (11-22 fleet low-memory)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--identity', required=True, type=Path)
    parser.add_argument('--generic', action='append', type=Path, default=[],
                        help='other-account .f3d corpus directory (repeatable)')
    parser.add_argument('--output-dir', '--strip', required=True, type=Path)
    parser.add_argument('paths', nargs='+', type=Path)
    args = parser.parse_args(argv)
    try:
        identity = json.loads(args.identity.read_text())
        if not isinstance(identity, dict) or not identity:
            raise StripError()
        generic = scan.generic_corpus(args.generic) if args.generic else None
        ignored = {}
        encoded_terms(identity, generic, ignored)
        scan.report_ignored(ignored)
        args.output_dir.mkdir(parents=True, exist_ok=True)
        if len({p.name for p in args.paths}) != len(args.paths):
            raise StripError()
        for index, path in enumerate(args.paths, 1):
            measured = strip_archive(path, args.output_dir/path.name, identity, generic=generic)
            print(f'archive {index} PASS scan, ZIP, member lengths; geometry ' + ('equal' if measured else 'unavailable'))
        return 0
    except Exception as exc:
        print('FAIL '+type(exc).__name__, file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
