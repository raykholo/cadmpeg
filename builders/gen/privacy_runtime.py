# ---------------------------------------------------------------- privacy: scrub, scan, refuse (shared text)
# This block is embedded verbatim by emit_freecad.py and emit_fusion.py (one source, so the two builders cannot drift).
# Python standard library only. Nothing here ever prints or stores matched text: only counts, kinds and file names.
# Rule of the block: fail closed. A file that cannot be read, scanned or cleaned is treated as leaking and is not kept.
import io
import sys
import time as _privacy_time
import traceback
import zlib

PRIVACY_REASON = 'a file still contains your user folder path; it was not kept'
PRIVACY_TEXT_EXT = ('.step', '.stp', '.log', '.json', '.txt', '.dxf', '.xml', '.svg', '.csv', '.ini', '.config', '.html', '.table')
# Fusion keeps a CAM message log inside the .f3d (Toolpath/Iron.MessageLog/<n>.messagelog) that names the CAM kernel's install
# folder under the user's home; it is scrubbed like any text member (and emptied when it is not text this block can read)
PRIVACY_LOG_EXT = ('.messagelog',)
PRIVACY_ZIP_EXT = ('.fcstd', '.f3d', '.f3z', '.zip')
# Binary zip members that are a display cache, where a profile path step is masked at the same length (privacy_scrub_binary)
# instead of the file being dropped: Fusion's OGS scene cache records the folder Fusion runs from. Any other binary member
# holding a path still fails its row.
PRIVACY_BINARY_CACHE = ('/OGS/',)
PRIVACY_NEUTRAL = 'Fixture Builder'
# document properties that hold a person's name (FreeCAD: CreatedBy, LastModifiedBy, Company; Fusion metadata: author and account fields)
PRIVACY_NAME_PROPS = ('CreatedBy', 'LastModifiedBy', 'Company', 'Author', 'Creator', 'Owner', 'LastSavedBy', 'ModifiedBy', 'UserName',
                      'AccountName', 'Manager')
# folders every account shares (C:\Users\Public, /Users/Shared): never one person's own, so never scrubbed, refused or counted
PRIVACY_EXEMPT_NAMES = ('public', 'shared', 'default', 'all users')
# words too common to count as a user name inside a longer folder name (D:\work-files is not a leak for a user called "work")
PRIVACY_COMMON_WORDS = frozenset(('user', 'users', 'admin', 'administrator', 'test', 'tester', 'root', 'work', 'home', 'data', 'temp',
                                  'guest', 'owner', 'demo', 'build', 'cad', 'design', 'model', 'models', 'parts', 'part', 'files',
                                  'file', 'local', 'student', 'engineer', 'office', 'laptop', 'desktop', 'person', 'default'))
_P_CHARS = r"[^\\/\s'\"<>:*?|]"                        # one character of a folder name
_P_SHARED = r"(?:Public|Default|All Users|Shared)(?![\w~-]|\.\w)"        # Public.bob is somebody's folder; "Public." ending a sentence is not
# one path segment: a middle one may hold spaces and brackets (Dropbox (Acme Corp)); the last one ends at a space or sentence punctuation
_P_UNC = (r"(?<![\\\w:])\\{2,4}\?\\{1,2}UNC\\{1,2}[^\\/\s'\"<>:*?|]+\\{1,2}[^\\/\s'\"<>:*?|]+",
          r"(?<![\\\w:])\\{2,4}(?!\?)[^\\/\s'\"<>:*?|]+\\{1,2}[^\\/\s'\"<>:*?|]+",
          r"(?:(?<![\w/])smb:|(?<![:\w/]))//[^\\/\s'\"<>:*?|]+/[^\\/\s'\"<>:*?|]+")   # \\server\share, \\?\UNC\server\share, //server/share, smb://server/share
_P_SEG = (r"(?:[^\\/'\"<>|*?\r\n]+(?=[\\/])|[^\s\\/'\"<>|*?]+?(?=[.,;:!?)\]]*(?:[\s'\"<>]|$)))")
_P_TAIL = r"(?P<tail>(?:[\\/]+" + _P_SEG + r")*)"        # everything below a user or home folder: no folder name there is kept
class PrivacyRefusal(RuntimeError):
    """A refusal to start whose message is written to hold no private text, so the entry-point guard shows it as it is."""


PRIVACY_RUN = {}                                          # the run folder in progress, so a crash can still sweep it


def privacy_identity():
    """The account facts the scrub and the scan look for: home folder and the other roots of the profile (USERPROFILE, relocated
    OneDrive, redirected Documents), user name, the profile folder's leaf name, the machine name, platform."""
    import getpass
    import socket
    try:
        user = getpass.getuser() or ''
    except Exception:
        user = ''
    home = str(Path.home())
    windows = sys.platform.startswith('win')
    roots = []
    for key in ('USERPROFILE', 'OneDrive', 'OneDriveCommercial', 'OneDriveConsumer', 'APPDATA', 'LOCALAPPDATA', 'HOME'):
        roots.append(os.environ.get(key) or '')
    roots.append((os.environ.get('HOMEDRIVE') or '') + (os.environ.get('HOMEPATH') or ''))
    if windows:
        try:
            import winreg
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r'Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders') as key:
                for name in ('Personal', 'Desktop', 'My Pictures', 'My Video', 'My Music'):
                    try:
                        roots.append(os.path.expandvars(str(winreg.QueryValueEx(key, name)[0])))
                    except OSError:
                        pass
        except Exception:
            pass
    roots = sorted({r for r in roots if len(r) >= 6 and r != home and not re.fullmatch(r'[A-Za-z]:[\\/]*', r)})
    leaf = Path(home).name
    try:
        host = os.environ.get('COMPUTERNAME') or socket.gethostname().split('.')[0]
    except Exception:
        host = ''
    good = lambda n: len(n) >= 3 and n.lower() not in PRIVACY_EXEMPT_NAMES and n.lower() not in PRIVACY_COMMON_WORDS
    names = []
    for n in (user, leaf):
        if len(n) >= 3 and n.lower() not in PRIVACY_EXEMPT_NAMES and n not in names:
            names.append(n)
    if len(user) < 3 or user.lower() in PRIVACY_EXEMPT_NAMES:
        user = ''
    return {'home': home, 'roots': roots, 'user': user, 'names': names, 'windows': windows,
            'host': host if good(host) and host.lower() != 'localhost' else ''}


def privacy_names(ident, host=True):
    """The names to find as words: the user name, the profile folder's leaf (often not the same), and the machine name."""
    names = list(ident['names']) if ident.get('names') is not None and 'names' in ident else ([ident['user']] if ident.get('user') else [])
    if host and ident.get('host'):
        names.append(ident['host'])
    return sorted({n for n in names if n and n.lower() not in PRIVACY_COMMON_WORDS}, key=len, reverse=True)


def privacy_component_names(ident, host=False):
    """The names long and uncommon enough to count inside a longer folder name (sam-work, alice2023)."""
    return [n for n in privacy_names(ident, host) if len(n) >= 4 and n.lower() not in PRIVACY_COMMON_WORDS]


def privacy_default_parent(ident, posix_default):
    """Windows: C:\\Users\\Public\\FixtureOut (no user name in it). Mac and Linux: the existing default inside the home folder."""
    if ident['windows']:
        return Path(os.environ.get('PUBLIC') or 'C:\\Users\\Public') / 'FixtureOut'
    return posix_default


def privacy_check_output(parent, ident, safe_default):
    """Refuse (RuntimeError) a chosen output folder whose path carries the user name or profile folder name (as a word or inside
    a folder name) or OneDrive. C:\\Users\\Public and /Users/Shared are exempt. On Mac and Linux the home folder itself is the safe
    default, so only the part below it is checked there. The message never repeats the path."""
    text = str(parent)
    home = ident['home']
    if not ident['windows'] and home and (text == home or text.startswith(home.rstrip('/') + '/')):
        text = text[len(home):]
    text = re.sub(r'^[A-Za-z]:[\\/]+Users[\\/]+Public(?![\w~-]|\.\w)', '', text, flags=re.I)
    text = re.sub(r'^/Users/Shared(?![\w~-]|\.\w)', '', text)
    bad = bool(re.search('onedrive', text, re.I))
    for name in privacy_names(ident, host=False):
        bad = bad or bool(re.search(privacy_word(name), text, re.I))
    for name in privacy_component_names(ident):
        bad = bad or name.lower() in text.lower()
    if ident['windows'] and home and text.lower().startswith(home.lower()):
        bad = True
    if bad:
        shown = str(safe_default)
        if home and shown.startswith(home):
            shown = ('%USERPROFILE%' if ident['windows'] else '~') + shown[len(home):]
        raise PrivacyRefusal('The output folder you chose has your user name or a cloud-synced folder in its path, so every file written there '
                           'would carry it. Nothing was started. Unset FIXTURE_OUTPUT to use the safe default, ' + shown
                           + ', or choose a folder whose path has neither.')


def _privacy_home_forms(home):
    forms = {home, home.replace('\\', '/'), home.replace('/', '\\'), home.replace('\\', '\\\\')}
    return sorted((f for f in forms if f), key=len, reverse=True)


def _privacy_root_forms(ident):
    forms = {f for root in [ident['home']] + list(ident.get('roots') or []) for f in _privacy_home_forms(root)}
    return sorted(forms, key=len, reverse=True)


def privacy_scrub_text(text, ident):
    """Replace the home folder, the other profile roots (relocated OneDrive, redirected Documents) and every C:\\Users\\<name>
    (8.3 short names, names with spaces) or /home/<name> or /Users/<name>, AND the whole path below it, with %USERPROFILE%
    (Windows) or ~ plus <path>, so no company or project folder name survives; \\\\server\\share prefixes; any OneDrive folder;
    the user name, profile folder name and machine name as words and, when long and uncommon, inside folder names.
    C:\\Users\\Public and /Users/Shared stay."""
    token = '%USERPROFILE%' if ident['windows'] else '~'
    sep = '\\' if ident['windows'] else '/'
    flags = re.I if ident['windows'] else 0
    forms = _privacy_root_forms(ident)
    heads = []
    if forms:
        heads.append(('(?:' + '|'.join(re.escape(f) for f in forms) + r')(?![\w~-])', flags))
    heads.append((r'(?<![A-Za-z0-9])(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!' + _P_SHARED + ')', re.I))
    heads.append((r'(?<![A-Za-z0-9])/home/(?!' + _P_SHARED + ')', re.I))

    def bare(m):
        return token + (sep + '<path>' if m.group('tail') else '')
    for head, fl in heads:                      # below a user folder everything to the end of the line (or a quote, <, >, |) goes
        text = re.sub(head + r"(?P<tail>[^'\"<>|\r\n]*)", bare, text, flags=fl)
    for unc in _P_UNC:
        text = re.sub(unc + r"(?P<tail>[^'\"<>|\r\n]*)", lambda m: '\\\\<server>\\<share>' + ('\\<path>' if m.group('tail') else ''), text)
    text = re.sub(r"(?<=[\\/])OneDrive[^\\/'\"<>\r\n]*", 'cloud-folder', text, flags=re.I)
    text = re.sub(r'OneDrive', 'cloud-folder', text, flags=re.I)
    for name in privacy_component_names(ident, host=True):
        text = re.sub(r'(?<=[\\/])' + r"[^\\/'\"<>|*?\r\n]*" + re.escape(name) + r"[^\\/'\"<>|*?\r\n]*", 'user-folder', text, flags=re.I)
    for name in privacy_names(ident):
        text = re.sub(privacy_word(name), 'user', text, flags=re.I)
    return text


def privacy_neutral_properties(text):
    """Set the properties that hold a person's name to 'Fixture Builder' (FreeCAD's Company to empty): XML elements and attributes
    and JSON members named CreatedBy, LastModifiedBy, Company, Author, Owner, UserName and so on."""
    names = '|'.join(PRIVACY_NAME_PROPS)

    def value(name):
        return '' if name == 'Company' else PRIVACY_NEUTRAL
    text = re.sub(r'(name="(' + names + r')"[^>]*>\s*<String value=")([^"]*)(")',
                  lambda m: m.group(1) + value(m.group(2)) + m.group(4), text)
    text = re.sub(r'(<(' + names + r')(?:\s[^>]*)?>)([^<]*)(</\2>)', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    text = re.sub(r'(\b(' + names + r')=")([^"]*)(")', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    text = re.sub(r'("(' + names + r')"\s*:\s*")([^"]*)(")', lambda m: m.group(1) + value(m.group(2)) + m.group(4), text, flags=re.I)
    return text


def privacy_scrub_bytes(data, ident, props=False):
    """privacy_scrub_text on bytes (utf-8 or ascii, or utf-16 with a BOM), byte-exact where nothing changes. props: also set
    the name properties to the neutral value."""
    fix = (lambda t: privacy_neutral_properties(privacy_scrub_text(t, ident))) if props else (lambda t: privacy_scrub_text(t, ident))
    if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
        try:
            text = data.decode('utf-16')
        except Exception:
            return data
        new = fix(text)
        if new == text:
            return data
        return data[:2] + new.encode('utf-16-le' if data[:2] == b'\xff\xfe' else 'utf-16-be')
    try:
        text, enc = data.decode('utf-8'), 'utf-8'
    except UnicodeDecodeError:
        text, enc = data.decode('latin-1'), 'latin-1'
    new = fix(text)
    return data if new == text else new.encode(enc)


def privacy_scrub_binary(data, ident):
    """A binary member (Fusion's display cache, OGS/DefaultScene/world, holds the path Fusion runs from, under the profile folder):
    the step Users\\<profile folder> becomes Public\\xxx..., and home/<name> becomes Shared/xx..., in UTF-8 and UTF-16 (either byte
    order), the same number of bytes, so the member keeps every length and offset; Public and Shared are the folders the scan
    already exempts. Only that path step changes: a name anywhere else stays, and the scan after this still finds it (fail closed)."""
    names = [n for n in privacy_names(ident, host=False) if n]
    leaf = re.split(r'[\\/]', (ident.get('home') or '').rstrip('\\/'))[-1]
    if leaf and leaf not in names:
        names.append(leaf)
    if not names or not data:
        return data
    out = data
    for enc in ('utf-8', 'utf-16-le', 'utf-16-be'):
        e = lambda t: t.encode(enc, 'surrogatepass')
        unit = len(e('x'))
        sep = b'(?:' + re.escape(e('\\')) + b'|' + re.escape(e('/')) + b')'
        for name in sorted(names, key=len, reverse=True):
            for word, neutral in (('Users', 'Public'), ('home', 'Shared')):
                pat = re.compile(b'(' + re.escape(e(word)) + b')(' + sep + b'+)' + re.escape(e(name)) + b'(?=' + sep + b')', re.I)

                def swap(m, neutral=neutral):
                    size = len(m.group(0))
                    head = e(neutral) + m.group(2)
                    fill = size - len(head)
                    if fill < 0 or fill % unit:
                        return m.group(0)            # cannot keep the length: left as it was, so the scan refuses the file
                    return head + e('x') * (fill // unit)
                out = pat.sub(swap, out)
    return out


def _privacy_profile_value(value, ident):
    return privacy_scrub_text(value, ident) != value or bool(re.search('onedrive', value, re.I))


def privacy_bare_paths(text, ident):
    """XML: the document's own FileName becomes a bare file name, and so does any attribute value that is a path into the
    user's profile (links, templates). Everything else is left exactly as it was."""
    def bare(value):
        parts = [p for p in re.split(r'[\\/]+', value) if p]
        return parts[-1] if parts else ''
    text = re.sub(r'(\bFileName=")([^"]*)(")', lambda m: m.group(1) + bare(m.group(2)) + m.group(3), text)
    text = re.sub(r'(name="FileName"[^>]*>\s*<String value=")([^"]*)(")', lambda m: m.group(1) + bare(m.group(2)) + m.group(3), text)

    def attr(m):
        value = m.group(2)
        return m.group(1) + (bare(value) if re.search(r'[\\/]', value) and _privacy_profile_value(value, ident) else value) + m.group(3)
    return re.sub(r'(\b[A-Za-z_][\w:.-]*=")([^"]*)(")', attr, text)


def _privacy_is_text(name, data):
    if data[:2] in (b'\xff\xfe', b'\xfe\xff'):
        return True
    if name.lower().endswith(PRIVACY_LOG_EXT):
        return b'\0' not in data
    return name.lower().endswith(PRIVACY_TEXT_EXT) and b'\0' not in data


def _privacy_dos(dt):
    return (dt[3] << 11) | (dt[4] << 5) | (dt[5] // 2), ((dt[0] - 1980) << 9) | (dt[1] << 5) | dt[2]


def privacy_clean_zip(path, ident, fcstd=False):
    """Rewrite a zip (an .FCStd, .f3d, .f3z or a zip of exports) with its readable text members scrubbed and their name
    properties neutral. Every other member, including one this Python cannot read (a compression it lacks), is copied as its raw
    packed bytes, so it keeps its bytes, order, dates and compression; a member that cannot be read is not scrubbed (the scan
    notes it). FCStd: Document.xml's FileName and any profile-path attribute become bare file names first. Returns True when
    rewritten."""
    import struct
    path = Path(path)
    try:
        src = zipfile.ZipFile(path)
    except Exception:
        return False
    changed, entries = False, []
    with src, open(path, 'rb') as raw:
        for info in src.infolist():
            name = privacy_scrub_text(info.filename, ident)
            new = None
            if not info.is_dir():
                try:
                    data = src.read(info)
                except Exception:
                    data = None                 # unreadable here: its packed bytes are copied untouched
                if data and info.filename.lower().endswith(PRIVACY_LOG_EXT) and not _privacy_is_text(info.filename, data):
                    new, changed = b'', True        # a log in a form this block cannot scrub (binary, utf-16 without a mark) is emptied
                elif data and any(c in '/' + info.filename for c in PRIVACY_BINARY_CACHE) and not _privacy_is_text(info.filename, data):
                    new = privacy_scrub_binary(data, ident)  # same length: a binary member keeps its layout
                    if new == data:
                        new = None
                    else:
                        changed = True
                elif data is not None and _privacy_is_text(info.filename, data):
                    new = data
                    if fcstd and info.filename.lower().endswith('.xml'):
                        text = data.decode('utf-8', errors='surrogateescape')
                        new = privacy_bare_paths(text, ident).encode('utf-8', errors='surrogateescape')
                    new = privacy_scrub_bytes(new, ident, props=True)
                    if new == data:
                        new = None
                    else:
                        changed = True
            if name != info.filename:
                changed = True
            if new is None:
                raw.seek(info.header_offset)
                head = raw.read(30)
                nlen, elen = struct.unpack('<HH', head[26:30])
                raw.seek(info.header_offset + 30 + nlen + elen)
                packed = raw.read(info.compress_size)
                entries.append((name, info, info.compress_type, info.CRC, info.compress_size, info.file_size, packed))
            else:
                co = zlib.compressobj(6, zlib.DEFLATED, -15)
                packed = co.compress(new) + co.flush()
                entries.append((name, info, zipfile.ZIP_DEFLATED, zlib.crc32(new) & 0xffffffff, len(packed), len(new), packed))
    if not changed:
        return False
    tmp = path.with_name(path.name + '.privacy.tmp')
    try:
        out, central, offset = bytearray(), bytearray(), 0
        for name, info, ctype, crc, csize, usize, packed in entries:
            if max(csize, usize, offset) >= 0xffffffff:
                return False
            raw_name = name.encode('utf-8')
            flags = (info.flag_bits & ~0x8) | (0x800 if not name.isascii() else 0)
            if ctype != info.compress_type:
                flags &= ~0x6                      # the old method's option bits do not apply to deflate
            dtime, ddate = _privacy_dos(info.date_time)
            version = max(info.extract_version, 20)
            local = struct.pack('<4sHHHHHIIIHH', b'PK\x03\x04', version, flags, ctype, dtime, ddate, crc, csize, usize, len(raw_name), 0)
            central += struct.pack('<4sHHHHHHIIIHHHHHII', b'PK\x01\x02', info.create_version, version, flags, ctype, dtime, ddate, crc,
                                   csize, usize, len(raw_name), 0, 0, 0, info.internal_attr, info.external_attr, offset) + raw_name
            out += local + raw_name + packed
            offset = len(out)
        end = struct.pack('<4sHHHHIIH', b'PK\x05\x06', 0, 0, len(entries), len(entries), len(central), len(out), 0)
        tmp.write_bytes(bytes(out) + bytes(central) + end)
        tmp.replace(path)
    finally:
        privacy_remove(tmp)
    return True


def privacy_clean_file(path, ident, fcstd=False):
    """Scrub one kept file: a text file in place, a zip member by member."""
    path = Path(path)
    low = path.name.lower()
    if low.endswith(PRIVACY_ZIP_EXT):
        privacy_clean_zip(path, ident, fcstd=fcstd or low.endswith('.fcstd'))
    elif low.endswith(PRIVACY_TEXT_EXT):
        data = path.read_bytes()
        new = privacy_scrub_bytes(data, ident, props=low.endswith(('.xml', '.json')) and path.name != 'results.json')
        if new != data:
            path.write_bytes(new)


def privacy_step_entity(text, name):
    """(start, end) of the first `NAME( ... );` in STEP text, found with a quote-aware scan (a ');' inside a string does not end
    it; '' is an escaped quote), or None."""
    m = re.search(r'\b' + name + r'\s*\(', text)
    if not m:
        return None
    i, depth, quoted = m.end(), 1, False
    while i < len(text):
        c = text[i]
        if quoted:
            if c == "'":
                if text[i + 1:i + 2] == "'":
                    i += 1
                else:
                    quoted = False
        elif c == "'":
            quoted = True
        elif c == '(':
            depth += 1
        elif c == ')':
            depth -= 1
            if depth == 0:
                j = i + 1
                while text[j:j + 1].isspace():
                    j += 1
                return (m.start(), j + 1) if text[j:j + 1] == ';' else None
        i += 1
    return None


def privacy_remove(path):
    """Make sure a file does not stay: unlink, retry (a virus scanner may hold it for a moment), then empty it. True when it is gone
    or empty. Never raises."""
    path = Path(path)
    for attempt in range(4):
        try:
            path.unlink(missing_ok=True)
        except Exception:
            _privacy_time.sleep(0.05 * (attempt + 1))
        try:
            if not path.exists():
                return True
        except Exception:
            pass
    try:
        with open(path, 'wb'):
            pass
        return True
    except Exception:
        return False


def privacy_word(name):
    return r'(?<![^\W_])' + re.escape(name) + r'(?![^\W_])'


def _privacy_variants(literal):
    """Every byte form a text value can take in a file: UTF-8 and UTF-16 little and big endian, each in its own case. The
    builders write UTF-8 (a program may write UTF-16); legacy ANSI code pages are not searched. An encode error is never skipped:
    it raises, and the file counts as a leak."""
    out = set()
    for text in {literal, literal.lower(), literal.upper(), literal.title()}:
        for enc in ('utf-8', 'utf-16-le', 'utf-16-be'):
            out.add(text.encode(enc, 'surrogatepass'))
    return sorted((v for v in out if v), key=len, reverse=True)


def privacy_patterns(ident):
    """[(kind, needles, regex, exact)]: patterns built from TEXT, so non-latin names and folders match as UTF-8 and UTF-16 bytes at
    any alignment. A regex runs only on data that holds one of its literal needles (lowercase for ASCII ones), so a big file costs a
    few memory scans, not a regex pass per pattern. The home folder and the other profile roots, the user name, the profile folder
    name and the machine name are all looked for; an ASCII name counts as a word only with printable text around it (three letters
    inside compressed or binary data are not a name), and inside a folder name only when long and uncommon."""
    pats = []
    homes = [v for form in _privacy_root_forms(ident) for v in _privacy_variants(form)]
    if homes:
        pats.append(('home', homes, re.compile(b'|'.join(re.escape(h) for h in homes), re.I), True))
    pats.append(('win-users', [b'users'], re.compile(
        rb'(?<![A-Za-z0-9])(?:[A-Za-z]:)?[\\/]+Users[\\/]+(?!(?:Public|Default|All Users|Shared)(?![\w~-]|\.\w))[^\\/\0\s]', re.I), False))
    pats.append(('posix-home', [b'/home/', b'/users/'], re.compile(
        rb'/home/(?!(?:Public|Default|All Users|Shared)(?![\w~-]|\.\w))[^/\0\s]{1,64}'), False))
    pats.append(('onedrive', [b'onedrive'], re.compile(rb'OneDrive', re.I), False))
    # A server name starts with a letter or digit and holds a letter, and the share starts with a printable character: binary data
    # (mesh floats, preview pixels) is full of '//--/,' and '//-0/-', which are no server.
    pats.append(('unc', [b'\\\\', b'//'], re.compile(
        rb'(?:(?<![\\\w:])\\{2,4}(?:\?\\{1,2}UNC\\{1,2})?(?=[A-Za-z0-9._$-]*[A-Za-z])[A-Za-z0-9][A-Za-z0-9._$-]+\\{1,2}[\x21-\x5b\x5d-\x7e\x80-\xff]'
        rb'|(?:(?<![\w/])smb:|(?<![:\w/]))//(?=[A-Za-z0-9._-]*[A-Za-z])[A-Za-z0-9][A-Za-z0-9._-]+/[\x21-\x2e\x30-\x7e\x80-\xff])'), False))
    components = {n.lower() for n in privacy_component_names(ident, host=True)}
    for name in privacy_names(ident):
        kind = 'host-name' if name == ident.get('host') and name != ident.get('user') else 'user-name'
        if name.isascii():
            u = name.encode('ascii')
            if len(u) >= 4:
                pats.append((kind, [u.lower()], re.compile(rb'(?<![A-Za-z0-9])' + re.escape(u) + rb'(?![A-Za-z0-9])', re.I), False))
            else:
                pats.append((kind, [u.lower()], re.compile(
                    rb'(?<=[\x20-\x7e]{3})(?<![A-Za-z0-9])' + re.escape(u) + rb'(?![A-Za-z0-9])(?=[\x20-\x7e\0\r\n])', re.I), False))
            if name.lower() in components:
                pats.append(('user-folder', [u.lower()], re.compile(rb'[\\/][^\\/\0\s]*' + re.escape(u) + rb'[^\\/\0\s]*', re.I), False))
        else:
            names = _privacy_variants(name)
            pats.append((kind, names, re.compile(b'|'.join(re.escape(n) for n in names)), True))
    return pats


def privacy_kinds(buf, pats):
    """Which pattern kinds occur in buf, as ascii and as utf-16 (little or big endian, any alignment: the NULs are dropped)."""
    out = set()
    views = [buf]
    if b'\0' in buf:
        views.append(buf.replace(b'\0', b''))
    for view in views:
        low = view.lower()
        for kind, needles, pat, exact in pats:
            if kind in out:
                continue
            if any(n in (view if exact else low) for n in needles) and pat.search(view):
                out.add(kind)
    return out


_ZLIB_HEADER = re.compile(rb'\x78[\x01\x5e\x9c\xda]')
PRIVACY_RAW_MAX = 64 << 20         # headerless deflate is hunted in blobs up to this size; a bigger binary blob is a scan cap
PRIVACY_OUT_MAX = 1 << 26          # inflated bytes read from one stream (64 MB: a big preview image inflates past 8 MB); more is a scan cap
PRIVACY_SECONDS = 120              # time one file's scan may take; longer is a scan cap


def _privacy_texty(data):
    """Mostly printable text (NULs count: utf-16): no hidden deflate stream worth hunting."""
    sample = data[:65536] + data[len(data) // 2:len(data) // 2 + 65536]
    if not sample:
        return True
    ok = sum(1 for b in sample if 32 <= b < 127 or b in (0, 9, 10, 13) or b >= 128)
    return ok >= 0.97 * len(sample) and sum(1 for b in sample if b >= 128) <= 0.3 * len(sample)


def privacy_streams(data, state, limit=1 << 22):
    """Yield the output of every zlib stream (found by its header; never capped) and every raw deflate stream inside data (tried
    at each byte that can start a block, only in blobs up to PRIVACY_RAW_MAX that are not mostly text). Slices are views, never
    copies; a found stream is skipped over. Anything left unchecked is recorded as state['capped'] (a scan cap), which the caller
    reports as a hit: too big a binary blob for the raw hunt, a stream that inflates past PRIVACY_OUT_MAX, or the time running out."""
    view = memoryview(data)
    n = len(data)
    zl = [m.start() for m in _ZLIB_HEADER.finditer(data)]
    raw = True
    if _privacy_texty(data):
        raw = False                      # text holds no hidden deflate stream (utf-16 text is text too)
    elif n > PRIVACY_RAW_MAX and not data.startswith(b'%PDF'):
        state['capped'] = True           # a big binary blob: the raw hunt would not finish, so say so
        raw = False
    i = 0
    zl_i = 0
    steps = 0
    while i < n - 2:
        found = False
        while zl_i < len(zl) and zl[zl_i] < i:
            zl_i += 1
        if not raw:
            if zl_i >= len(zl):
                break
            i = zl[zl_i]
        steps += 1
        if steps % 4096 == 0 and _privacy_time.monotonic() > state['deadline']:
            state['capped'] = True
            break
        attempts = []
        if zl_i < len(zl) and zl[zl_i] == i:
            attempts.append(15)
        b0 = data[i]
        if raw and (b0 & 6) != 6:
            if (b0 & 6) == 4:
                bits = b0 | (data[i + 1] << 8)
                if ((bits >> 3) & 31) <= 29 and ((bits >> 8) & 31) <= 29:
                    attempts.append(-15)
            elif (b0 & 7) == 3:
                attempts.append(-15)
        for wbits in attempts:
            try:
                d = zlib.decompressobj(wbits)
                head = view[i:i + 512]
                out = d.decompress(head)
                fed = len(head)
                if not d.eof and len(head) == 512:
                    tail = view[i + 512:i + limit]
                    out += d.decompress(tail, PRIVACY_OUT_MAX)
                    fed += len(tail)
                    if len(out) >= PRIVACY_OUT_MAX or (len(tail) == limit - 512 and not d.eof):
                        state['capped'] = True
                if len(out) >= 16 and (d.eof or len(out) > 256):
                    yield out
                    # Skip past the stream only when it was real (>= 1 KiB out): a tiny chance block made of a few
                    # random bytes must not hide a real stream that starts right behind it.
                    if len(out) >= 1024:
                        i += max(fed - len(d.unused_data), 1)
                        found = True
                    break
            except Exception:
                pass
        if not found:
            i += 1


def _privacy_scan_blob(data, pats, depth, state):
    hit = privacy_kinds(data, pats)
    for stream in privacy_streams(data, state):
        hit |= privacy_kinds(stream, pats)
    if data[:2] == b'PK':
        if depth >= 3:
            state['capped'] = True
            return hit
        try:
            z = zipfile.ZipFile(io.BytesIO(data))
        except Exception:
            return hit
        hit |= _privacy_scan_zip(z, pats, depth + 1, state)
    return hit


def _privacy_scan_zip(z, pats, depth, state):
    hit = set()
    with z:
        for info in z.infolist():
            hit |= privacy_kinds(info.filename.encode('utf-8', 'surrogatepass'), pats)
            if info.is_dir():
                continue
            if info.file_size > (1 << 28):
                state['capped'] = True
                continue
            try:
                data = z.read(info)
            except Exception:
                state['unread'] += 1
                continue
            hit |= _privacy_scan_blob(data, pats, depth, state)
    return hit


def privacy_scan_file(path, ident):
    """(kinds, unread): the pattern kinds found in the file's raw bytes, in every inflated stream inside it and in every zip
    member (nested zips too), and how many zip members could not be read here (a compression this Python lacks). A scan that hit a
    cap and so did not look at everything reports the kind 'scan-cap': a cap is a hit, never clean. Only kinds and counts come
    back, never the matched text."""
    pats = privacy_patterns(ident)
    state = {'unread': 0, 'capped': False, 'deadline': _privacy_time.monotonic() + PRIVACY_SECONDS}
    data = Path(path).read_bytes()
    hit = _privacy_scan_blob(data, pats, 1, state)
    if state['capped']:
        hit = hit | {'scan-cap'}
    return hit, state['unread']


def _privacy_check_file(path, ident):
    """Scrub then scan one file. (leaks, unread). Any error counts as a leak: a file this builder cannot vouch for is not kept."""
    try:
        privacy_clean_file(path, ident)
    except Exception:
        pass
    try:
        kinds, unread = privacy_scan_file(path, ident)
        return bool(kinds), unread
    except Exception:
        return True, 0


def privacy_finish(out, results, ident=None):
    """Run before the zip is made. Sweep EVERY file in the run folder (rows' files, partial exports, temp files, logs, json):
    scrub it, then byte-scan it (raw, inflated streams, zip members, ascii and utf-16). A row whose file still holds the user's
    folder path, name or OneDrive, or whose file could not be checked, fails (all its files removed); a file no row lists is
    removed. A file that cannot be unlinked is emptied. The whole list is always finished. results.json is written last, scrubbed
    and scanned like the rest. Returns the number of rows failed. Never raises for one bad file."""
    ident = ident or privacy_identity()
    out = Path(out)
    rel = lambda p: p.relative_to(out).as_posix()
    try:
        files = sorted(p for p in out.rglob('*') if p.is_file() and rel(p) not in ('run.log', 'results.json'))
    except Exception:
        raise PrivacyRefusal('The files in the run folder could not be listed to check them for your user folder path, so nothing was '
                             'packed and no zip was made. Close any program that has the run folder open, then run the builder again.')
    bad, unread = set(), {}
    for path in files:
        try:
            leaks, miss = _privacy_check_file(path, ident)
        except Exception:
            leaks, miss = True, 0
        if leaks:
            bad.add(rel(path))
        elif miss:
            unread[rel(path)] = miss
    failed = 0
    for row in results:
        names = [n.replace('\\', '/') for n in row.get('files') or [] if isinstance(n, str)]
        if row.get('status') == 'ok' and any(n in bad for n in names):
            failed += 1
            for n in names:
                privacy_remove(out / n)
                bad.discard(n)
            row.update(status='failed', error=PRIVACY_REASON, files=[])
            row.pop('observations', None)
        elif row.get('status') == 'ok' and any(n in unread for n in names):
            count = sum(unread[n] for n in names if n in unread)
            row.setdefault('observations', []).append('privacy scan: %d archive member(s) use a compression this Python cannot read, '
                                                      'so they were checked only in their packed form' % count)
    for name in sorted(bad):
        privacy_remove(out / name)      # not listed by a row, or listed by a row that had already failed
    results_path = out / 'results.json'
    try:
        results_path.write_text(json.dumps(results, indent=2) + '\n', encoding='utf-8')
        leaks, _ = _privacy_check_file(results_path, ident)
    except Exception:
        leaks = True
    if leaks:
        privacy_remove(results_path)
    PRIVACY_RUN['finished'] = True
    return failed


def privacy_guard(func, *args, **kwargs):
    """Run the entry point. An uncaught error prints a traceback with the home folder, user name and OneDrive scrubbed, and is
    raised again with a scrubbed message and no traceback of its own. Whatever happens (an error, a stop), the run folder is swept
    in a finally, so a crash never leaves a raw file behind."""
    PRIVACY_RUN.clear()
    try:
        return func(*args, **kwargs)
    except PrivacyRefusal as exc:
        raise exc.with_traceback(None) from None
    except Exception as exc:
        try:
            ident = privacy_identity()
            sys.stderr.write(privacy_scrub_text(traceback.format_exc(), ident))
            message = privacy_scrub_text(str(exc), ident)
        except Exception:
            message = 'the run stopped with an error'
        try:
            new = type(exc)(message)
        except Exception:
            new = RuntimeError(message)
        raise new.with_traceback(None) from None
    finally:
        out = PRIVACY_RUN.get('out')
        if out is not None and not PRIVACY_RUN.get('finished'):
            try:
                privacy_finish(out, PRIVACY_RUN.get('results') or [], PRIVACY_RUN.get('ident'))
            except BaseException:
                pass
