# Alibre Design Fixture Builder runtime (AlibreScript: IronPython 2.7 inside Alibre Design). It runs only inside Alibre: open Alibre's
# Script window, open this file, press Run. No PowerShell, no command window, no second program. Everything below the DESIGNS
# line is fixed code; the designs are data.
#
# Privacy: Alibre stores the full path of the folder a document is saved to inside the document (VERSION, CONSTITUENTS, PROP_DATA and
# STEP_DATA streams), so nothing the run keeps may name the person running it. Everything printed or logged goes through scrub(),
# the output folder is always the neutral C:\Users\Public\FixtureOut, every saved file is scanned, and at the end every file in the
# run folder is swept again. Only the finished, checked zip is copied to the Desktop (a place Windows resolves; the file
# carries no name), and the only real path a person sees is that file's path in their own final box.
#
# Run settings (environment variables; none is needed for an ordinary run):
#   FIXTURE_UNATTENDED=1  no boxes (a test run); FIXTURE_PART=<k>|all  which part; FIXTURE_ONLY=A12a,A15b  only those recipes and what they place;
#   FIXTURE_OUTPUT=<folder>  an output folder (still inside FixtureOut); FIXTURE_RETRY_OVER_BUDGET=1  try the recipes an earlier run gave up on again.
from __future__ import print_function
import sys
import os
import io
import re
import json
import math
import time
import ntpath
import zipfile
import traceback
from collections import OrderedDict

try:
    import clr
    import System
    HAVE_NET = True
except ImportError:
    HAVE_NET = False
try:
    basestring
except NameError:
    basestring = str
try:
    unicode
except NameError:
    unicode = str

# @@HEAD@@

PI = math.pi
MM_PER_UNIT = 10.0     # AlibreX lengths are centimeters; volumes are cm3. Every length crosses the API through mm() and these two names.
PART_SIZE = 20         # recipes (scripted designs) in one part of a run in parts: about five minutes
BUDGET_SECONDS = 120   # per recipe, checked between steps
RECIPE_KEY = re.compile(r'"(?:recipe|base)":"([A-Za-z0-9]+)"')


# ---------------------------------------------------------------------------------------------------------------- environment

def text(x):
    """A value as text that never raises (IronPython: str() of non-ASCII .NET text can)."""
    try:
        return unicode(x)
    except Exception:
        return repr(x)


def env(name):
    v = os.environ.get(name)
    return v if v else ''


def net_folder(special):   # a special folder as the operating system resolves it
    if not HAVE_NET:
        return ''
    try:
        return text(System.Environment.GetFolderPath(getattr(System.Environment.SpecialFolder, special)))
    except Exception:
        return ''


PUBLIC = env('PUBLIC') or 'C:\\Users\\Public'
OUT_ROOT = ntpath.join(PUBLIC, 'FixtureOut')
UNATTENDED = env('FIXTURE_UNATTENDED') == '1'

# ---------------------------------------------------------------------------------------------------------------- privacy
# Private words (user name, profile folder name, computer name, domain, logon server) are matched as words only when long enough and not a
# common word (a user named "admin" or a computer named "pc" would match everywhere).
PRIV_COMMON = ('admin', 'administrator', 'user', 'users', 'owner', 'public', 'shared', 'guest', 'test', 'home', 'default', 'work', 'data', 'temp', 'office',
               'design', 'alibre', 'fixture', 'builder', 'step', 'part', 'workgroup', 'desktop', 'laptop', 'computer', 'server', 'domain', 'local', 'windows')
# A private path is replaced whole, to the end of the path (a quote, a bracket, a bar or the line end): the folders after a user's folder
# can name a person or a company too (C:\Users\John Smith\Dropbox (Acme Corp)\x).
PATH_TAIL = r'''[^\r\n"'<>|]*'''
USERS_DIR_RX = re.compile(r'''(?i)(?:\b[a-z]:)?(?:\\\\|\\|/)+users(?:\\\\|\\|/)+(?!(?:public|shared|default|default user|all users)(?:\\\\|\\|/|[\r\n"'<>|]|$))''' + PATH_TAIL)
ONEDRIVE_RX = re.compile(r'''(?i)(?:\b[a-z]:|(?<![\w%])[\\/])[^\r\n"'<>|]*?onedrive''' + PATH_TAIL)
UNC_RX = re.compile(r'''(?<![:\\/\w])(?:\\\\\\\\|\\\\|//)[^\\/\s"'<>|%]+(?:\\\\|\\|/)[^\\/\s"'<>|]+''' + PATH_TAIL)
ONEDRIVE_WORD_RX = re.compile('(?i)onedrive')

PRIV = {'user': '', 'user_ok': False, 'words': [], 'roots': [], 'root_rx': [], 'word_rx': []}


def priv_word_ok(w):
    return len(w) >= 3 and w.lower() not in PRIV_COMMON


def init_privacy(extra_roots=()):
    """(Re)build the private words and folders from the environment (called once at the start, and by the tests)."""
    user = env('USERNAME')
    prof = env('USERPROFILE')
    leaf = ntpath.basename(prof.rstrip('\\')) if prof else ''
    words = []
    for w in (user, leaf, env('COMPUTERNAME'), env('USERDOMAIN'), env('LOGONSERVER').lstrip('\\')):
        if w and priv_word_ok(w) and w.lower() not in [x.lower() for x in words]:
            words.append(w)
    roots = []
    for r in (prof, env('OneDrive'), env('OneDriveCommercial'), env('OneDriveConsumer'), net_folder('MyDocuments'), net_folder('DesktopDirectory')) + tuple(extra_roots):
        r = (r or '').rstrip('\\')
        if len(r) > 3 and r.lower() not in [x.lower() for x in roots]:
            roots.append(r)
    roots.sort(key=lambda x: -len(x))
    PRIV['user'] = user
    PRIV['user_ok'] = priv_word_ok(user)
    PRIV['words'] = words
    PRIV['roots'] = roots
    PRIV['root_rx'] = [re.compile(re.escape(form) + PATH_TAIL, re.I) for r in roots for form in (r, r.replace('\\', '\\\\'), r.replace('\\', '/'))]
    PRIV['word_rx'] = [re.compile(r'(?i)(?<![a-z0-9])' + re.escape(w) + r'(?![a-z0-9])') for w in words]


def scrub(t):
    """Private folders and any user's folder (whole path), network shares, OneDrive, and the private words, out of a text."""
    if not t:
        return t
    t = u'%s' % t
    for rx in PRIV['root_rx']:
        t = rx.sub('<private path>', t)
    t = UNC_RX.sub('<network path>', t)
    t = USERS_DIR_RX.sub('<private path>', t)
    t = ONEDRIVE_RX.sub('<private path>', t)
    t = ONEDRIVE_WORD_RX.sub('cloud drive', t)
    for rx in PRIV['word_rx']:
        t = rx.sub('<name>', t)
    return t


def private_path_reason(p):
    """Why a folder may not hold the output, or '' when it may."""
    full = ntpath.normpath(ntpath.abspath(p)).rstrip('\\')
    prof = env('USERPROFILE').rstrip('\\')
    if prof and (full.lower() == prof.lower() or full.lower().startswith(prof.lower() + '\\')):
        return 'it is inside your user profile'
    m = re.match(r'(?i)^(?:[a-z]:|\\\\[^\\]+\\[^\\]+)\\users\\([^\\]+)', full)
    if m and not re.match(r'(?i)^(public|shared|default|default user|all users)$', m.group(1)):
        return "it is inside a user's folder (C:\\Users\\<name>)"
    if re.search('(?i)onedrive', full):
        return 'it is in a OneDrive folder'
    # Alibre writes the output folder into every file, so only the neutral folder may hold it (a custom folder can name a company, a drive label or a share)
    root = OUT_ROOT.rstrip('\\')
    if not full.lower().startswith(root.lower() + '\\'):
        return 'it is not inside ' + root + ' (Alibre writes the output folder into every file it saves)'
    if PRIV['user_ok']:
        for seg in full.split('\\'):
            if re.search(r'(?i)(?<![a-z0-9])' + re.escape(PRIV['user']) + r'(?![a-z0-9])', seg):
                return 'it contains your user name'
    return ''


# The byte-level scanner is C#, compiled in Alibre's own process by AlibreScript's CSharp class (Roslyn): scanning a few hundred files for
# six text encodings and for compressed streams is far too slow in IronPython. It needs no file, no other program.
PRIVACY_CS = r'''
using System; using System.IO; using System.IO.Compression; using System.Text; using System.Text.RegularExpressions; using System.Collections.Generic;
public static class FixturePrivacy {
  // Text is compared lower-case with CR/LF removed (STEP wraps lines mid-path) and every backslash run read as one '/'.
  static string Norm(string s) { return Regex.Replace(s.ToLowerInvariant().Replace("\r", "").Replace("\n", ""), @"[\\/]+", "/"); }
  static Regex[] pats; static string[] kinds;
  public static void SetNeedles(string[] roots, string[] words) {
    var p = new List<Regex>(); var k = new List<string>();
    // the private folders (profile, Documents, Desktop, OneDrive), without the drive: Alibre also writes ":/Users/..."
    foreach (string root in roots) {
      string np = Norm(root ?? "").TrimEnd('/'); if (np.Length > 2 && np[1] == ':') np = np.Substring(2);
      if (np.Length > 3) { p.Add(new Regex(Regex.Escape(np) + "(?![a-z0-9])")); k.Add("a private folder path (profile, Documents, Desktop or OneDrive)"); }
    }
    // any user's folder (long or 8.3 name) but Public, Shared, Default, Default User and All Users
    p.Add(new Regex(@"/users/(?!(?:public|shared|default|default user|all users)(?![a-z0-9._~$ -]))[^/\s""'<>|:*?\x00-\x1f]")); k.Add("a user's folder path");
    // the user, profile-folder, computer and domain names: as a word anywhere (start of file, own line, after a tab, a quote or a
    // length byte) when four or more characters long, else inside a path
    foreach (string w in words) {
      if (string.IsNullOrEmpty(w)) continue; string e = Regex.Escape(w.ToLowerInvariant());
      p.Add(w.Length >= 4 ? new Regex("(?<![a-z0-9])" + e + "(?![a-z0-9])") : new Regex(@"[/:][^/\x00-\x1f""'<>|*?]*?(?<![a-z0-9])" + e + "(?![a-z0-9])"));
      k.Add("your user or computer name");
    }
    p.Add(new Regex("onedrive")); k.Add("a cloud-sync folder path");
    pats = p.ToArray(); kinds = k.ToArray();
  }
  // a file or folder name (relative to the run folder) with a private word or path
  public static string CheckName(string s) { string t = Norm("/" + s); for (int i = 0; i < pats.Length; i++) if (pats[i].IsMatch(t)) return kinds[i] + " (in its name)"; return null; }
  // 0: Latin-1 (any byte), 1 and 2: UTF-16LE at both byte alignments, 3: UTF-8 (a non-Latin name is found in every form),
  // 4 and 5: UTF-16BE at both alignments
  static string Text(byte[] b, int enc) {
    if (enc == 0) return Encoding.GetEncoding(28591).GetString(b);
    if (enc == 3) return Encoding.UTF8.GetString(b);
    int a = (enc == 2 || enc == 5) ? 1 : 0;
    if (b.Length < 2 + a) return "";
    return (enc >= 4 ? Encoding.BigEndianUnicode : Encoding.Unicode).GetString(b, a, (b.Length - a) & ~1);
  }
  static string Check(byte[] b) {
    for (int enc = 0; enc < 6; enc++) {
      // twice: line breaks removed (STEP wraps a path mid-name) and line breaks as spaces (a name alone on its line stays a word)
      string raw = Text(b, enc), t = Norm(raw), t2 = Regex.Replace(raw.ToLowerInvariant().Replace('\r', ' ').Replace('\n', ' '), @"[\\/]+", "/");
      for (int i = 0; i < pats.Length; i++) if (pats[i].IsMatch(t) || pats[i].IsMatch(t2)) return kinds[i];
    }
    return null;
  }
  // A deflate start is tried only if its first block header and first symbols decode (zlib's puff, no exceptions):
  // a stored block's length check, a dynamic block's complete code tables, and no back-reference before the start.
  sealed class Bits { public byte[] d; public long bit, end; public int Get(int n) { int v = 0; for (int i = 0; i < n; i++) { if (bit >= end) return -1; v |= ((d[bit >> 3] >> (int)(bit & 7)) & 1) << i; bit++; } return v; } }
  sealed class Huff { public short[] count = new short[16]; public short[] sym; }
  static int Build(Huff h, short[] len, int off, int n) {
    h.sym = new short[n]; for (int i = 0; i < 16; i++) h.count[i] = 0;
    for (int i = 0; i < n; i++) h.count[len[off + i]]++;
    if (h.count[0] == n) return 0;
    int left = 1; for (int l = 1; l < 16; l++) { left <<= 1; left -= h.count[l]; if (left < 0) return left; }
    var offs = new short[16]; for (int l = 1; l < 15; l++) offs[l + 1] = (short)(offs[l] + h.count[l]);
    for (int i = 0; i < n; i++) if (len[off + i] != 0) h.sym[offs[len[off + i]]++] = (short)i;
    return left;
  }
  static int Decode(Bits b, Huff h) {
    int code = 0, first = 0, index = 0;
    for (int l = 1; l < 16; l++) { int x = b.Get(1); if (x < 0) return -1; code |= x; int c = h.count[l]; if (code - c < first) return h.sym[index + (code - first)]; index += c; first += c; first <<= 1; code <<= 1; }
    return -2;
  }
  static readonly short[] LBase = {3,4,5,6,7,8,9,10,11,13,15,17,19,23,27,31,35,43,51,59,67,83,99,115,131,163,195,227,258};
  static readonly short[] LExt = {0,0,0,0,0,0,0,0,1,1,1,1,2,2,2,2,3,3,3,3,4,4,4,4,5,5,5,5,0};
  static readonly short[] DBase = {1,2,3,4,5,7,9,13,17,25,33,49,65,97,129,193,257,385,513,769,1025,1537,2049,3073,4097,6145,8193,12289,16385,24577};
  static readonly short[] DExt = {0,0,0,0,1,1,2,2,3,3,4,4,5,5,6,6,7,7,8,8,9,9,10,10,11,11,12,12,13,13};
  static readonly short[] Order = {16,17,18,0,8,7,9,6,10,5,11,4,12,3,13,2,14,1,15};
  static Huff fixL, fixD;
  static bool Plausible(byte[] d, int s) {
    var b = new Bits { d = d, bit = (long)s * 8, end = (long)d.Length * 8 };
    int last = b.Get(1), type = b.Get(2); if (type < 0) return false;
    if (type == 0) { int p = s + 1; if (p + 4 > d.Length) return false; int len = d[p] | d[p + 1] << 8, nlen = d[p + 2] | d[p + 3] << 8; return len == (~nlen & 0xFFFF) && len > 0; }
    if (type == 3) return false;
    Huff lh, dh;
    if (type == 1) {
      if (fixL == null) { var l = new short[318]; int i = 0; for (; i < 144; i++) l[i] = 8; for (; i < 256; i++) l[i] = 9; for (; i < 280; i++) l[i] = 7; for (; i < 288; i++) l[i] = 8; for (; i < 318; i++) l[i] = 5;
        var a = new Huff(); Build(a, l, 0, 288); var c = new Huff(); Build(c, l, 288, 30); fixD = c; fixL = a; }
      lh = fixL; dh = fixD;
    } else {
      int nlen = b.Get(5) + 257, ndist = b.Get(5) + 1, ncode = b.Get(4) + 4; if (ncode < 4 || nlen > 286 || ndist > 30) return false;
      var lengths = new short[320]; for (int i = 0; i < ncode; i++) { int v = b.Get(3); if (v < 0) return false; lengths[Order[i]] = (short)v; }
      var ch = new Huff(); if (Build(ch, lengths, 0, 19) != 0) return false;
      int idx = 0; var ll = new short[320];
      while (idx < nlen + ndist) {
        int sym = Decode(b, ch); if (sym < 0) return false;
        if (sym < 16) { ll[idx++] = (short)sym; continue; }
        int len = 0, rep;
        if (sym == 16) { if (idx == 0) return false; len = ll[idx - 1]; rep = b.Get(2); if (rep < 0) return false; rep += 3; }
        else if (sym == 17) { rep = b.Get(3); if (rep < 0) return false; rep += 3; } else { rep = b.Get(7); if (rep < 0) return false; rep += 11; }
        if (idx + rep > nlen + ndist) return false; while (rep-- > 0) ll[idx++] = (short)len;
      }
      if (ll[256] == 0) return false;
      lh = new Huff(); int e1 = Build(lh, ll, 0, nlen); if (e1 < 0 || (e1 > 0 && nlen - lh.count[0] != 1)) return false;
      dh = new Huff(); int e2 = Build(dh, ll, nlen, ndist); if (e2 < 0 || (e2 > 0 && ndist - dh.count[0] != 1)) return false;
    }
    long outn = 0;
    for (int k = 0; k < 64; k++) {
      int sym = Decode(b, lh); if (sym < 0) return false;
      if (sym < 256) { outn++; continue; }
      if (sym == 256) return outn > 0;
      sym -= 257; if (sym >= 29) return false;
      int ex = b.Get(LExt[sym]); if (ex < 0) return false;
      int ds = Decode(b, dh); if (ds < 0 || ds >= 30) return false;
      int dx = b.Get(DExt[ds]); if (dx < 0) return false;
      if (DBase[ds] + dx > outn) return false;
      outn += LBase[sym] + ex;
    }
    return true;
  }
  static bool capped, broken;
  static byte[] Inflate(byte[] d, int start) {
    var outp = new MemoryStream(); var buf = new byte[4096];
    try { using (var z = new DeflateStream(new MemoryStream(d, start, d.Length - start, false), CompressionMode.Decompress)) {
      int n; while ((n = z.Read(buf, 0, buf.Length)) > 0) { outp.Write(buf, 0, n); if (outp.Length > (8 << 20)) { capped = true; break; } } } }
    catch { }
    return outp.Length >= 4 ? outp.ToArray() : null;
  }
  // Every zlib header (CMF/FLG check) and every raw deflate start whose first block type is valid.
  static string CheckInflated(byte[] d, string where) {
    for (int i = 0; i + 2 < d.Length; i++) {
      bool zl = (d[i] & 0x0F) == 8 && (d[i] >> 4) <= 7 && ((d[i] << 8) | d[i + 1]) % 31 == 0;
      int s = zl ? i + 2 : i;
      if (!Plausible(d, s)) continue;
      capped = false; byte[] o = Inflate(d, s); if (o == null) continue;
      string k = Check(o); if (k != null) return k + " (in a compressed stream" + where + ")";
      if (capped) return "a compressed stream too large to check whole" + where;   // a scan cap is a hit, never clean
    }
    return null;
  }
  static uint U32(byte[] b, long o) { return BitConverter.ToUInt32(b, (int)o); }
  // The streams of an OLE compound file (.AD_PRT / .AD_ASM), read through its FAT so a path split across sectors is whole again.
  static List<KeyValuePair<string, byte[]>> CfbStreams(byte[] f) {
    var res = new List<KeyValuePair<string, byte[]>>(); broken = false;
    if (f.Length < 512 || U32(f, 0) != 0xE011CFD0u || U32(f, 4) != 0xE11AB1A1u) return res;
    broken = true;   // until every stream has been read whole
    int ss = 1 << BitConverter.ToUInt16(f, 30), ms = 1 << BitConverter.ToUInt16(f, 32);
    uint nFat = U32(f, 44), dir0 = U32(f, 48), cutoff = U32(f, 56), mfat0 = U32(f, 60), difat0 = U32(f, 68);
    var fatSecs = new List<uint>();
    for (int i = 0; i < 109 && fatSecs.Count < nFat; i++) fatSecs.Add(U32(f, 76 + 4 * i));
    uint ds = difat0; int guard = 0;
    while (ds < 0xFFFFFFFA && fatSecs.Count < nFat && guard++ < 100000) {
      long o = (long)(ds + 1) * ss; if (o + ss > f.Length) return res;
      for (int i = 0; i < ss / 4 - 1 && fatSecs.Count < nFat; i++) fatSecs.Add(U32(f, o + 4 * i));
      ds = U32(f, o + ss - 4);
    }
    var fat = new List<uint>();
    if (fatSecs.Count < nFat) return res;
    foreach (uint s in fatSecs) { long o = (long)(s + 1) * ss; if (o + ss > f.Length) return res; for (int i = 0; i < ss / 4; i++) fat.Add(U32(f, o + 4 * i)); }
    bool whole = true;
    Func<uint, long, byte[]> chain = (start, size) => {
      var m = new MemoryStream(); uint s = start; int g = 0;
      while (s < 0xFFFFFFFA && g++ < 1000000) {
        long o = (long)(s + 1) * ss; if (s >= fat.Count || o + ss > f.Length) { whole = false; break; }
        m.Write(f, (int)o, ss); s = fat[(int)s];
      }
      if (s < 0xFFFFFFFA) whole = false;
      byte[] a = m.ToArray(); if (size >= 0 && size > a.Length) whole = false; if (size >= 0 && size < a.Length) Array.Resize(ref a, (int)size); return a;
    };
    byte[] dir = chain(dir0, -1);
    if (dir.Length < 128) return res;
    uint rootStart = U32(dir, 116); long rootSize = U32(dir, 120);
    byte[] mini = chain(rootStart, rootSize);
    byte[] mf = chain(mfat0, -1);
    for (int e = 0; e + 128 <= dir.Length; e += 128) {
      if (dir[e + 66] != 2) continue;
      int nl = BitConverter.ToUInt16(dir, e + 64); string name = nl >= 2 ? Encoding.Unicode.GetString(dir, e, Math.Min(nl, 64) - 2) : "?";
      uint st = U32(dir, e + 116); long size = U32(dir, e + 120); byte[] data;
      if (size < cutoff) {
        var m = new MemoryStream(); uint s = st; int g = 0;
        while (s < 0xFFFFFFFA && g++ < 1000000) {
          long o = (long)s * ms; if ((long)(s + 1) * 4 > mf.Length || o + ms > mini.Length) { whole = false; break; }
          m.Write(mini, (int)o, ms); s = U32(mf, (long)s * 4);
        }
        if (s < 0xFFFFFFFA) whole = false;
        data = m.ToArray(); if (size > data.Length) whole = false; if (size < data.Length) Array.Resize(ref data, (int)size);
      } else data = chain(st, size);
      res.Add(new KeyValuePair<string, byte[]>(name, data));
    }
    broken = !whole;
    return res;
  }
  // null when clean; otherwise which kind of private path was found and where (never the matched text).
  public static string Scan(string path) {
    byte[] f; using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete)) { f = new byte[fs.Length]; int o = 0, n; while (o < f.Length && (n = fs.Read(f, o, f.Length - o)) > 0) o += n; }
    string k = Check(f); if (k != null) return k;
    var streams = CfbStreams(f);
    if (broken) return "a compound file that could not be read whole";   // never clean on a partial read
    foreach (var s in streams) { k = Check(s.Value); if (k != null) return k + " (in its " + s.Key + " stream)"; }
    if (streams.Count == 0) { k = CheckInflated(f, ""); if (k != null) return k; }   // a compound file's data is all in its streams
    foreach (var s in streams) { k = CheckInflated(s.Value, ", " + s.Key); if (k != null) return k; }
    return null;
  }
  public static string[] Strings(object o) {
    var l = new List<string>(); if (o != null) foreach (object x in (System.Collections.IEnumerable)o) l.Add(Convert.ToString(x));
    return l.ToArray();
  }
  public static string Err(Exception ex) { Exception e = ex; while (e.InnerException != null) e = e.InnerException; return "something that could not be read (" + e.GetType().Name + ")"; }
}
SetNeedlesAndScan();
void SetNeedlesAndScan() {
  FixturePrivacy.SetNeedles(FixturePrivacy.Strings(Variables["roots"]), FixturePrivacy.Strings(Variables["words"]));
  string[] names = FixturePrivacy.Strings(Variables["names"]), paths = FixturePrivacy.Strings(Variables["paths"]);
  var nh = new string[names.Length]; for (int i = 0; i < names.Length; i++) nh[i] = FixturePrivacy.CheckName(names[i]) ?? "";
  var ph = new string[paths.Length];
  for (int i = 0; i < paths.Length; i++) { try { ph[i] = FixturePrivacy.Scan(paths[i]) ?? ""; } catch (Exception ex) { ph[i] = FixturePrivacy.Err(ex); } }
  Variables["name_hits"] = nh; Variables["path_hits"] = ph;
}
'''

SCANNER = {'script': None, 'cs': None, 'mode': '', 'direct': None, 'cs_why': ''}
PRIVACY_CLASS_END = '\nSetNeedlesAndScan();'   # PRIVACY_CS up to here is the FixturePrivacy class alone


def csharp_scanner():
    """AlibreScript's own CSharp class: compile, then one real run with nothing to scan. Returns '' or the reason it could not."""
    try:
        cs = SCANNER['cs'] or globals().get('HOST_CSHARP')   # HOST_CSHARP: a test host's own CSharp object (the real Script window needs none)
        if cs is None:
            from AlibreScript.API import CSharp
            cs = CSharp()
        SCANNER['cs'] = cs
        if SCANNER['script'] is None:
            SCANNER['script'] = cs.Compile(PRIVACY_CS)
        r = cs.Run(SCANNER['script'], {'roots': [], 'words': [], 'names': [], 'paths': []})
        list(r['name_hits'])
        list(r['path_hits'])
        return ''
    except Exception as e:
        return exc_text(e) or e.__class__.__name__


class DirectScanner(object):
    """The FixturePrivacy class compiled in memory by Roslyn (the compiler AlibreScript itself uses) and called from here: no CSharp.Run, so no
    Script-window context is needed (Alibre Design 29.1's Script window refused CSharp.Run). Nothing is written to disk and no program is started."""

    def __init__(self, t):
        self.t = t

    def call(self, name, *args):
        return self.t.GetMethod(name).Invoke(None, System.Array[System.Object](list(args)))

    def set_needles(self, roots, words):
        self.call('SetNeedles', System.Array[System.String](list(roots)), System.Array[System.String](list(words)))

    def check_name(self, n):
        return text(self.call('CheckName', n) or '')

    def scan(self, path):
        try:
            return text(self.call('Scan', path) or '')
        except Exception as e:
            x = getattr(e, 'clsException', e)
            while getattr(x, 'InnerException', None) is not None:
                x = x.InnerException
            kind = x.GetType().Name if hasattr(x, 'GetType') else x.__class__.__name__
            return 'something that could not be read (%s)' % kind   # the same text as FixturePrivacy.Err: a file that cannot be read is a hit


def roslyn_scanner():
    """Compile the FixturePrivacy class with Roslyn in this process. Returns a DirectScanner; raises with the reason when it cannot."""
    clr.AddReference('Microsoft.CodeAnalysis')
    clr.AddReference('Microsoft.CodeAnalysis.CSharp')
    clr.AddReference('System.Collections.Immutable')
    from Microsoft.CodeAnalysis import MetadataReference, MetadataReferenceProperties, OutputKind, SyntaxTree, DiagnosticSeverity
    from System.Collections.Immutable import ImmutableArray
    from Microsoft.CodeAnalysis.CSharp import CSharpCompilation, CSharpSyntaxTree, CSharpCompilationOptions
    from System.Collections.Generic import List
    refs, seen, skipped = List[MetadataReference](), set(), []
    for a in System.AppDomain.CurrentDomain.GetAssemblies():   # the framework's own assemblies only, one of each name
        try:
            n = a.GetName().Name
            if a.IsDynamic or not a.Location or n in seen or not (n in ('mscorlib', 'netstandard') or n.startswith('System')):
                continue
            seen.add(n)
            refs.Add(MetadataReference.CreateFromFile(a.Location, MetadataReferenceProperties.Assembly, None))
        except Exception as e:
            skipped.append(exc_text(e))
            continue
    if not refs.Count:
        raise RuntimeError('no framework assembly to compile against' + (' (%s)' % skipped[0] if skipped else ''))
    tok = System.Threading.CancellationToken()   # IronPython does not fill a struct default argument (a token, an ImmutableArray, reference properties): pass each one
    tree = CSharpSyntaxTree.ParseText(PRIVACY_CS[:PRIVACY_CS.index(PRIVACY_CLASS_END)], cancellationToken=tok)
    comp = CSharpCompilation.Create('FixturePrivacy%d' % int(time.time() * 1000), System.Array[SyntaxTree]([tree]), refs,
                                    CSharpCompilationOptions(OutputKind.DynamicallyLinkedLibrary, cryptoPublicKey=ImmutableArray[System.Byte].Empty))
    ms = System.IO.MemoryStream()
    res = comp.Emit(ms, cancellationToken=tok)
    if not res.Success:
        errs = [text(d) for d in res.Diagnostics if d.Severity == DiagnosticSeverity.Error]
        raise RuntimeError('compile: ' + ('; '.join(errs[:2]) or 'failed'))
    t = System.Reflection.Assembly.Load(ms.ToArray()).GetType('FixturePrivacy')
    if t is None:
        raise RuntimeError('compiled, but FixturePrivacy is missing')
    return DirectScanner(t)


def scanner_ready():
    """Make the privacy scanner ready once: AlibreScript's CSharp class, else the same C# compiled here (DirectScanner). Returns '' or the
    reasons neither could start."""
    if SCANNER['mode']:
        return ''
    why = csharp_scanner()
    if not why:
        SCANNER['mode'] = 'csharp'
        return ''
    SCANNER['cs_why'] = why
    try:
        SCANNER['direct'] = globals().get('HOST_DIRECT') or roslyn_scanner()   # HOST_DIRECT: a test host's own scanner
        SCANNER['mode'] = 'direct'
        return ''
    except Exception as e:
        return 'CSharp.Run: %s; in-process compile: %s' % (why, exc_text(e) or e.__class__.__name__)


def scanner_note():
    """One line for the log: which scanner runs, and why the first choice could not."""
    if SCANNER['mode'] == 'direct':
        return 'privacy scanner: compiled in-process (AlibreScript CSharp.Run failed: %s)' % SCANNER['cs_why']
    return 'privacy scanner: AlibreScript CSharp'


def scan_files(paths, names=()):
    """(name hits, path hits): '' where clean. A file that cannot be read is a hit (fail closed). Replaced in tests."""
    why = scanner_ready()
    if why:
        raise RuntimeError('the privacy scanner could not start: ' + why)
    if SCANNER['mode'] == 'direct':
        s = SCANNER['direct']
        s.set_needles(PRIV['roots'], PRIV['words'])
        return [s.check_name(n) for n in names], [s.scan(p) for p in paths]
    d = {'roots': list(PRIV['roots']), 'words': list(PRIV['words']), 'names': list(names), 'paths': list(paths)}
    r = SCANNER['cs'].Run(SCANNER['script'], d)   # a Python dict is IronPython's PythonDictionary
    return [str(x) for x in r['name_hits']], [str(x) for x in r['path_hits']]


def exc_text(e):
    """The innermost exception's message (.NET exceptions: through InnerException)."""
    try:
        x = e
        while getattr(x, 'InnerException', None) is not None:
            x = x.InnerException
        m = getattr(x, 'Message', None)
        if m is not None:
            return text(m).split('\n')[0]
    except Exception:
        pass
    return text(e).split('\n')[0]


def exc_hresult(e):
    try:
        x = e
        while getattr(x, 'InnerException', None) is not None:
            x = x.InnerException
        h = getattr(x, 'HResult', None)
        return '0x%08X' % (int(h) & 0xFFFFFFFF) if h is not None else ''
    except Exception:
        return ''


# ---------------------------------------------------------------------------------------------------------------- files

def read_bytes(path):
    with open(path, 'rb') as f:
        return f.read()


def write_bytes(path, data):
    with open(path, 'wb') as f:
        f.write(data)


def read_text_utf8(path):
    return read_bytes(path).decode('utf-8')


def write_text_utf8(path, text):   # UTF-8 without a byte-order mark (JSON readers refuse one)
    write_bytes(path, text.encode('utf-8'))


def append_text_utf8(path, text):
    with open(path, 'ab') as f:
        f.write(text.encode('utf-8'))


def purge(path, must_remove=False):
    """A file that may carry a private path never stays readable: delete it (retried, read-only cleared), else empty it."""
    for i in range(3):
        if not os.path.exists(path):
            return True
        try:
            os.chmod(path, 0o666)
        except Exception:
            pass
        try:
            os.remove(path)
            return True
        except Exception:
            time.sleep(0.3)
    if not os.path.exists(path):
        return True
    if must_remove:   # a private name is the file's own name: emptying it is not enough
        return False
    try:
        with open(path, 'wb') as f:
            f.truncate(0)
        return True
    except Exception:
        return False


def scan_hit(path):
    """What private path a file holds, '' when clean; a file that cannot be read counts as a hit (fail closed)."""
    try:
        h = scan_files([path])[1][0]
        return h or ''
    except Exception as e:
        if isinstance(e, RuntimeError):
            raise
        return 'something that could not be read (' + type(e).__name__ + ')'


def all_files(folder):
    out = []
    for root, dirs, files in os.walk(folder):
        for f in files:
            out.append(os.path.join(root, f))
    return sorted(out)


def sweep_folder(folder, rows):
    """Every file of the run folder, listed by a row or not: text scrubbed, then every file byte-scanned."""
    res = {'removed': [], 'stuck': []}
    root_len = len(folder.rstrip('\\/'))
    files = all_files(folder)
    for f in files:
        if re.search(r'(?i)\.(log|json|txt|csv|xml)$', f):
            try:
                tx = read_text_utf8(f)
                if f.lower().endswith('.json'):
                    try:
                        sx = json.dumps(scrub_obj(json.loads(tx)), indent=2) if '\n' in tx else json.dumps(scrub_obj(json.loads(tx)))
                    except ValueError:
                        sx = scrub(tx)
                else:
                    sx = scrub(tx)
                if sx != tx:
                    write_text_utf8(f, sx)
            except Exception:
                pass
    rel = [f[root_len:] for f in files]
    name_hits, path_hits = scan_files(files, rel) if files else ([], [])
    for i, f in enumerate(files):
        hit = name_hits[i] or path_hits[i]
        if not hit:
            continue
        fname = os.path.basename(f)
        base = os.path.splitext(fname)[0]
        for r in rows:
            if r.get('status') == 'ok' and (r.get('id') == base or fname in (r.get('files') or [])):
                r['status'] = 'failed'
                r['error'] = 'privacy sweep: ' + fname + ' contains ' + hit + '; it was removed'
        if purge(f, bool(name_hits[i])):
            res['removed'].append(fname + ' (' + hit + ')')
        else:
            res['stuck'].append(fname)
    return res


def neutral_step_header(path, name):
    """FILE_NAME: the bare file name, author and organization empty (the timestamp stays)."""
    t = read_bytes(path).decode('latin-1')
    c = r'(/\*[^*]*\*/\s*)?'
    q = r"'(?:[^']|'')*'"
    lst = r"\((?:[^()']|" + q + r")*\)"
    rx = re.compile(r'FILE_NAME\(\s*' + c + q + r'\s*,\s*' + c + '(' + q + r')\s*,\s*' + c + lst + r'\s*,\s*' + c + lst)
    m = rx.search(t)
    if not m:
        raise RuntimeError('the STEP header of ' + name + ' has no FILE_NAME the builder can rewrite')
    g = [x or '' for x in m.groups()]
    new = 'FILE_NAME(' + g[0] + "'" + name + "'," + '\r\n' + g[1] + g[2] + ',\r\n' + g[3] + "(''),\r\n" + g[4] + "('')"
    write_bytes(path, (t[:m.start()] + new + t[m.end():]).encode('latin-1'))


# ---------------------------------------------------------------------------------------------------------------- the run's state

class Stop(Exception):
    """A precondition that is not met, or a run that must end: the text is the one box the person sees."""


class OverBudget(Exception):
    pass


RUN = {'folder': None, 'swept': False, 'log': None, 'stage': '', 'recipe_start': None, 'budget_on': False, 'budget_tripped': '',
       'version': '', 'part': 0, 'parts': 0, 'baseline': set(), 'root': None}


def say(m):
    line = time.strftime('%H:%M:%S') + ' builder=' + BUILDER_VERSION + ' ' + scrub(u'%s' % m)
    if RUN['log']:
        append_text_utf8(RUN['log'], line + '\r\n')
    print(line)


def stage(m):
    RUN['stage'] = m
    say('  stage: ' + m)
    budget_check(m)


def budget_begin():
    RUN['recipe_start'] = time.time()
    RUN['budget_on'] = True
    RUN['budget_tripped'] = ''


def budget_end():
    RUN['budget_on'] = False


def budget_check(what):
    """The clock is checked between steps: a recipe over its budget stops there, is logged and skipped, and the run goes on. A call that hangs
    inside Alibre cannot be cut short from a script; running in parts limits the damage."""
    if not RUN['budget_on'] or RUN['recipe_start'] is None:
        return
    if time.time() - RUN['recipe_start'] > BUDGET_SECONDS:
        if not RUN['budget_tripped']:
            RUN['budget_tripped'] = 'time budget: over %d s before %s' % (BUDGET_SECONDS, what)
        raise OverBudget(RUN['budget_tripped'])


def box(text, title='Alibre Fixture Builder', kind='info'):
    """One message box (nothing when unattended: the text is printed)."""
    print(scrub(text))
    if UNATTENDED or not HAVE_NET:
        return
    shown = text if kind == 'final' else scrub(text)   # the final box alone shows a real path
    try:
        clr.AddReference('System.Windows.Forms')
        from System.Windows.Forms import MessageBox, MessageBoxButtons, MessageBoxIcon
        icon = MessageBoxIcon.Information if kind in ('info', 'final') else MessageBoxIcon.Warning
        MessageBox.Show(shown, title, MessageBoxButtons.OK, icon)
    except Exception:
        pass


def ask_yes_no(text, title='Alibre Fixture Builder'):
    if UNATTENDED or not HAVE_NET:
        return False
    try:
        clr.AddReference('System.Windows.Forms')
        from System.Windows.Forms import MessageBox, MessageBoxButtons, MessageBoxIcon, DialogResult
        return MessageBox.Show(text, title, MessageBoxButtons.YesNo, MessageBoxIcon.Question) == DialogResult.Yes
    except Exception:
        return False


def ask_text(text, default, title='Alibre Fixture Builder'):
    if UNATTENDED or not HAVE_NET:
        return default
    try:
        clr.AddReference('Microsoft.VisualBasic')
        from Microsoft.VisualBasic import Interaction
        return str(Interaction.InputBox(text, title, default))
    except Exception:
        return default


# ---------------------------------------------------------------------------------------------------------------- results, zip, hand-off

def scrub_obj(o):
    """Every string inside a JSON value scrubbed (scrubbing the JSON text itself can break an escaped quote)."""
    if isinstance(o, basestring):
        return scrub(o)
    if isinstance(o, dict):
        return OrderedDict((scrub_obj(k), scrub_obj(v)) for k, v in o.items())
    if isinstance(o, (list, tuple)):
        return [scrub_obj(x) for x in o]
    return o


def write_results(rows):
    write_text_utf8(os.path.join(RUN['folder'], 'results.json'), json.dumps(scrub_obj(rows), indent=2))


def count_status(rows, s):
    return len([r for r in rows if r.get('status') == s])


def make_zip(run_folder):
    """The run folder goes into one zip next to it. Entries are written one by one with '/' separators (a '\\' in a name makes unzip on
    Linux and macOS see one flat file name), deflated, in-process; the zip is then read back and every entry compared with its file."""
    run = run_folder.rstrip('\\/')
    zpath = run + '.zip'
    if os.path.exists(zpath):
        raise RuntimeError('the zip ' + ntpath.basename(zpath) + ' already exists')
    top = ntpath.basename(run) if '\\' in run else os.path.basename(run)
    names = {}
    try:
        za = zipfile.ZipFile(zpath, 'w', zipfile.ZIP_DEFLATED, True)
        try:
            for f in all_files(run):
                rel = f[len(run) + 1:].replace('\\', '/')
                za.write(f, top + '/' + rel)
                names[top + '/' + rel] = f
        finally:
            za.close()
        check_zip(zpath, names)
    except Exception:
        try:
            os.remove(zpath)   # a damaged zip never stays under the real name
        except Exception:
            pass
        raise
    return zpath


def check_zip(zpath, names):
    """The finished zip is opened again: every entry reads clean (CRC) and equals the file it came from, and no file is missing."""
    zr = zipfile.ZipFile(zpath, 'r')
    try:
        bad = zr.testzip()
        if bad:
            raise RuntimeError('the zip is damaged at ' + bad)
        got = set(zr.namelist())
        if got != set(names.keys()):
            raise RuntimeError('the zip does not hold the same files as the folder')
        for n, f in names.items():
            if zr.read(n) != read_bytes(f):
                raise RuntimeError('the zip entry ' + n + ' differs from its file')
    finally:
        zr.close()


def desktop_folder():
    """The Desktop as Windows resolves it: WScript.Shell SpecialFolders, then the Shell namespace, then the .NET special folder. Never built
    from the profile path."""
    if not HAVE_NET:
        return ''
    for how in ('wscript', 'shell', 'net'):
        try:
            if how == 'wscript':
                sh = System.Activator.CreateInstance(System.Type.GetTypeFromProgID('WScript.Shell'))
                d = sh.SpecialFolders('Desktop')
            elif how == 'shell':
                sh = System.Activator.CreateInstance(System.Type.GetTypeFromProgID('Shell.Application'))
                d = sh.Namespace(0).Self.Path
            else:
                d = net_folder('DesktopDirectory')
            d = text(d) if d else ''
            if d and os.path.isdir(d):
                return d
        except Exception:
            pass
    return ''


def desktop_copy(zpath, desk=None):
    """Copy only the finished, checked zip to the Desktop. Returns (the file to attach, whether it is on the Desktop)."""
    desk = (globals().get('HOST_DESKTOP') or desktop_folder()) if desk is None else desk   # HOST_DESKTOP: a test host's own folder
    if not desk:
        say('  the Desktop could not be found; the zip stays in the output folder')
        return zpath, False
    dest = os.path.join(desk, os.path.basename(zpath.replace('\\', '/')))
    existed = os.path.exists(dest)
    try:
        data = read_bytes(zpath)
        write_bytes(dest, data)
        if read_bytes(dest) != data:
            raise RuntimeError('the copy differs')
        say('  the zip was copied to the Desktop')
        return dest, True
    except Exception as e:
        say('  the Desktop could not be written (' + exc_text(e) + '); the zip stays in the output folder')
        try:
            if os.path.exists(dest) and not existed:
                os.remove(dest)
        except Exception:
            pass
        return zpath, False


def show_in_explorer(path):
    if UNATTENDED or not HAVE_NET:
        return
    try:
        System.Diagnostics.Process.Start('explorer.exe', '/select,"' + path + '"')
    except Exception:
        pass


def finish_text(rows, attach, on_desktop, folder, part, parts, zip_made=True, stuck=()):
    total = len(rows)
    ok = count_status(rows, 'ok')
    ns = count_status(rows, 'not_scripted')
    noun = 'recipe' if total == 1 else 'recipes'
    counts = '%d %s: %d built, %d failed, %d not scripted (details in FixtureBuilder.log).' % (total, noun, ok, total - ok - ns, ns)
    over = [r['id'] for r in rows if str(r.get('error', '')).startswith('time budget')]
    if over:
        counts += '\nStopped after %d seconds and skipped: %s.' % (BUDGET_SECONDS, ', '.join(over))
    if stuck:
        return counts + '\nNo zip was made: ' + str(len(stuck)) + ' file(s) in the output folder held a private path and could not be removed. Delete the output folder, do not send it.'
    if not zip_made:
        return counts + '\nThe zip could not be made. Next: right-click this folder, choose Send to > Compressed (zipped) folder, and send that zip:\n' + folder
    if part:
        tail = ('Then run this script again for part %d.' % (part + 1)) if part < parts else 'That was the last part.'
        return counts + '\nPart %d of %d done. Attach this file in the DM:\n%s\n%s' % (part, parts, attach, tail)
    return counts + '\nAttach this file in the DM:\n' + attach


# ---------------------------------------------------------------------------------------------------------------- parts, resume, skips

def design_needs(designs_by_id, d):
    """The ids of the designs a design places (found by name among its ops), itself excluded."""
    out = []
    for m in RECIPE_KEY.finditer(json.dumps(d.get('ops', []), separators=(',', ':'))):
        n = m.group(1).lower()
        if n in designs_by_id and designs_by_id[n]['id'] != d['id'] and designs_by_id[n]['id'] not in out:
            out.append(designs_by_id[n]['id'])
    return out


def part_plan(designs, size=PART_SIZE):
    """(N, chunks): the designs in their own order, cut into N chunks of about `size` scripted recipes (N = ceil(scripted / size); the chunks differ by at
    most one recipe). A recipe that is not scripted builds nothing, so it rides with the chunk it sits in."""
    scripted = [d for d in designs if 'not_scripted' not in d]
    count = max(1, -(-len(scripted) // size))
    base, extra = divmod(len(scripted), count)
    limits = []
    acc = 0
    for k in range(count):
        acc += base + (1 if k < extra else 0)
        limits.append(acc)
    chunks = [[] for _ in range(count)]
    seen = 0
    k = 0
    for d in designs:
        if 'not_scripted' not in d:
            seen += 1
        chunks[k].append(d)
        if 'not_scripted' not in d and seen == limits[k] and k < count - 1:
            k += 1
    return count, chunks


def closure(designs, chosen):
    """chosen designs plus, recursively, every design they place, in the list's own order. Returns (the designs, the ids added)."""
    by_id = dict((d['id'].lower(), d) for d in designs)
    want = set()
    queue = [d['id'].lower() for d in chosen]
    while queue:
        n = queue.pop()
        if n in want:
            continue
        want.add(n)
        for m in design_needs(by_id, by_id[n]):
            queue.append(m.lower())
    own = set(d['id'].lower() for d in chosen)
    return [d for d in designs if d['id'].lower() in want], [d['id'] for d in designs if d['id'].lower() in want and d['id'].lower() not in own]


def part_designs(designs, part):
    count, chunks = part_plan(designs)
    if not 1 <= part <= count:
        raise ValueError('part %d is not between 1 and %d' % (part, count))
    todo, added = closure(designs, chunks[part - 1])
    return todo, added, count


def state_path():
    return os.path.join(OUT_ROOT, 'fixture-builder-state.json')


def load_state():
    try:
        return json.loads(read_text_utf8(state_path()))
    except Exception:
        return {}


def save_state(st):
    try:
        write_text_utf8(state_path(), json.dumps(st, indent=2))
    except Exception:
        pass


def parts_done(st, parts):
    s = st.get('alibre', {})
    if s.get('builder') == BUILDER_VERSION and s.get('parts') == parts:
        return list(s.get('done', []))
    return []


def mark_part_done(part, parts):
    st = load_state()
    done = parts_done(st, parts)
    if part not in done:
        done.append(part)
    st['alibre'] = {'builder': BUILDER_VERSION, 'parts': parts, 'done': sorted(done)}
    save_state(st)


def next_part(st, parts):
    done = parts_done(st, parts)
    for k in range(1, parts + 1):
        if k not in done:
            return k
    return 1


def choose_part(parts):
    """0 = everything at once, else the part number. One small box: Yes asks which part (the default is the next part this computer has not
    finished), No builds everything at once. FIXTURE_PART (a number, or 'all') and an unattended run decide without a box."""
    plan = env('FIXTURE_PART').strip().lower()
    if plan == 'all':
        return 0
    if plan.isdigit() and 1 <= int(plan) <= parts:
        return int(plan)
    if UNATTENDED:
        return 0
    suggested = next_part(load_state(), parts)
    if not ask_yes_no('Run in parts?\n\nYes = part %d of %d (about %d recipes, a few minutes; one zip per part)\nNo = everything at once (one zip, about %d times as long)' % (suggested, parts, PART_SIZE, parts)):
        return 0
    answer = ask_text('Which part, 1 to %d? The default is the next part this computer has not finished.' % parts, str(suggested)).strip()
    return int(answer) if answer.isdigit() and 1 <= int(answer) <= parts else suggested


def over_budget_load(version):
    """{recipe: folder name} of recipes that went over the time budget in an earlier run or part on this Alibre version (overbudget.txt of a
    sibling output folder)."""
    over = {}
    if env('FIXTURE_RETRY_OVER_BUDGET') == '1':
        return over
    try:
        names = sorted(os.listdir(OUT_ROOT))
    except Exception:
        return over
    for n in names:
        p = os.path.join(OUT_ROOT, n, 'overbudget.txt')
        if not n.startswith('alibre-') or not os.path.isfile(p) or os.path.join(OUT_ROOT, n) == RUN['folder']:
            continue
        try:
            for line in read_text_utf8(p).splitlines():
                f = line.rstrip('\r').split('\t')
                if len(f) >= 4 and f[0] and f[3] == version:
                    over.setdefault(f[0], n)
        except Exception:
            pass
    return over


def over_budget_write(recipe):
    append_text_utf8(os.path.join(RUN['folder'], 'overbudget.txt'), '\t'.join((recipe, '-', 'time budget', RUN['version'])) + '\n')


# ---------------------------------------------------------------------------------------------------------------- the Alibre API
# AlibreX lengths are centimeters (Alibre's own STEP export of an API-built part declares SI_UNIT(.CENTI.,.METRE.), and a 20 mm parameter reads
# RawValue 2 through AlibreScript); volumes are cm3.
PLANE_NAME = {'XY': 'XY-Plane', 'XZ': 'ZX-Plane', 'YZ': 'YZ-Plane'}
RGB = {'red': 0xFF0000, 'green': 0x00FF00, 'blue': 0x0000FF}
STEP_PREFIX_MM = {'$': 1000.0, 'DECI': 100.0, 'CENTI': 10.0, 'MILLI': 1.0, 'MICRO': 0.001}
NORMAL_AXIS = {'+X': (1, 0, 0), '-X': (-1, 0, 0), '+Y': (0, 1, 0), '-Y': (0, -1, 0), '+Z': (0, 0, 1), '-Z': (0, 0, -1)}
AXIS_INDEX = {'X': 0, 'Y': 1, 'Z': 2}
AX = {'mod': None}   # the AlibreX interop module, set when the run connects


def mm(v):
    return float(v) / MM_PER_UNIT


def has(o, k):
    return k in o


def en(typename, v):
    """An enumeration value of the AlibreX interop library from its number (IronPython does not convert a number to an enum)."""
    if not HAVE_NET or AX['mod'] is None:
        return v
    return System.Enum.ToObject(getattr(AX['mod'], typename), int(v))


def ref_of(t, v=None):
    """A by-reference argument."""
    return clr.Reference[t](v) if v is not None else clr.Reference[t]()


def root():
    return RUN['root']


def new_collector(items):
    oc = root().NewObjectCollector()
    for i in items:
        oc.Add(i)
    return oc


def near(a, b):
    return abs(a - b) < 1e-4


def dist3(a, b):
    return math.sqrt((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2 + (a[2] - b[2]) ** 2)


def dot3(a, b):
    return a[0] * b[0] + a[1] * b[1] + a[2] * b[2]


def sub3(a, b):
    return [a[0] - b[0], a[1] - b[1], a[2] - b[2]]


def expect(ok, what):
    if not ok:
        raise RuntimeError('placement check failed: ' + what)


def rnd(v, n):
    return round(v, n)


def num_text(v):
    """A number to 3 decimals the way the results have always shown it: 10 for 10.0, 12.99 for 12.99."""
    v = round(v, 3) + 0.0
    return str(int(v)) if v == int(v) else str(v)


def pt3(p):
    return [p.X, p.Y, p.Z]


def extents_of(obj):
    """The bounding box (lower, upper) an object reports through GetExtents, in API units."""
    lo = ref_of(AX['mod'].IADPoint)
    hi = ref_of(AX['mod'].IADPoint)
    obj.GetExtents(lo, hi)
    return [lo.Value.X, lo.Value.Y, lo.Value.Z, hi.Value.X, hi.Value.Y, hi.Value.Z]


def phys(ses):
    pp = ses.PhysicalProperties(en('ADAccuracySetting', 2))
    pp.calculate()
    return pp


def mark(m):
    """Name the call about to run in the failure text (the last stage) without a log line: for the small reads inside one step."""
    RUN['stage'] = m


def body_of(ses, what):
    """The part's first body, read fresh every time (a body handle is never kept across a feature, a regenerate or a document).
    Alibre Design 29.1 answers 0x8004024C 'Object no longer exists in server' for the body, face and edge of a part that
    Alibre 28 gave without trouble; the first such answer regenerates the part once and reads the body again, and says so in the log."""
    stage(what + ': read the part body')
    try:
        mark(what + ': Bodies.Count')
        if ses.Bodies.Count < 1:
            raise RuntimeError('the part has no body (%s)' % what)
        mark(what + ': Bodies.Item(0)')
        return ses.Bodies.Item(0)
    except Exception as e:
        if exc_hresult(e) != '0x8004024C':
            raise
        say('  the body handle was gone (0x8004024C) at %s: regenerating the part and reading the body again' % what)
        stage(what + ': RegenerateDesign, then read the part body again')
        ses.RegenerateDesign(True)
        if ses.Bodies.Count < 1:
            raise RuntimeError('the part has no body after a regenerate (%s)' % what)
        mark(what + ': Bodies.Item(0) after a regenerate')
        return ses.Bodies.Item(0)


def part_extents(ses):
    return extents_of(phys(ses))


def type_name(g):
    return str(g.GetType().Name)


# world (x,y,z) mm -> sketch (u,v) mm on each base plane (measured: the ZX plane's sketch axes are world X and minus world Z)
def uv(plane, p):
    if plane == 'XY':
        return [p[0], p[1]]
    if plane == 'XZ':
        return [p[0], -p[2]]
    return [p[1], p[2]]


# a sketch on a planar face: the face's sketch axes (u, v) from world (x, y, z) mm, measured on 28.1.1 with a rectangle pushed off each face of a
# block. The sketch origin is the part origin projected onto the face.
def face_uv(normal, p):
    return {'+Z': [p[0], p[1]], '-Z': [-p[0], p[1]], '+X': [-p[2], p[1]], '-X': [p[2], p[1]], '+Y': [p[0], -p[2]], '-Y': [p[0], p[2]]}[normal]


def sk_uv(frame, face_normal, p):
    return face_uv(face_normal, p) if face_normal else uv(frame, p)


def face_hits(body, sel):
    """The planar faces with the selector's outward normal and plane position, in the part's own frame."""
    p = sel['face']['contains']
    axis = NORMAL_AXIS[sel['face']['normal']]
    hits = []
    mark('face selector: Faces.Count')
    nf = body.Faces.Count
    for i in range(nf):
        mark('face selector: Faces.Item(%d)' % i)
        f = body.Faces.Item(i)
        mark('face selector: Geometry of face %d' % i)
        g = f.Geometry
        if 'Plane' not in type_name(g):
            continue
        mark('face selector: Normal of face %d' % i)
        nv = g.Normal
        d = [nv.X, nv.Y, nv.Z]
        mark('face selector: IsSenseReversed of face %d' % i)
        if f.IsSenseReversed:
            d = [-d[0], -d[1], -d[2]]
        if dot3(d, axis) < 0.999:
            continue
        mark('face selector: RootPoint of face %d' % i)
        r = g.RootPoint
        off = (p[0] / MM_PER_UNIT - r.X) * axis[0] + (p[1] / MM_PER_UNIT - r.Y) * axis[1] + (p[2] / MM_PER_UNIT - r.Z) * axis[2]
        if abs(off) < 1e-6:
            hits.append(f)
    return hits


def face_by_selector(body, sel):
    hits = face_hits(body, sel)
    if len(hits) != 1:
        raise RuntimeError('face selector matched %d faces' % len(hits))
    return hits[0]


def edge_by_selector(body, sel):
    p = sel['edge']['through']
    axis = AXIS_INDEX[sel['edge']['dir']]
    hits = []
    mark('edge selector: Edges.Count')
    ne = body.Edges.Count
    for i in range(ne):
        mark('edge selector: Edges.Item(%d)' % i)
        e = body.Edges.Item(i)
        mark('edge selector: Geometry of edge %d' % i)
        if 'Line' not in type_name(e.Geometry):
            continue
        mark('edge selector: vertices of edge %d' % i)
        a = pt3(e.StartVertex.Point)
        b = pt3(e.EndVertex.Point)
        ok = True
        for k in range(3):
            if k != axis and not near(a[k], b[k]):
                ok = False
        if not ok:
            continue
        for k in range(3):
            if k != axis and not near(a[k], p[k] / MM_PER_UNIT):
                ok = False
        if not ok:
            continue
        lo = min(a[axis], b[axis])
        hi = max(a[axis], b[axis])
        if p[axis] / MM_PER_UNIT >= lo - 1e-6 and p[axis] / MM_PER_UNIT <= hi + 1e-6:
            hits.append(e)
    if len(hits) != 1:
        raise RuntimeError('edge selector matched %d edges' % len(hits))
    return hits[0]


# The extents of a lofted body are those of its spline control hull (0.37 mm too wide on a square-to-circle loft), so a loft is
# measured from its real geometry: the vertices of every edge, plus the extents of circular edges.
def exact_box(ses):
    mn = [1e9, 1e9, 1e9]
    mx = [-1e9, -1e9, -1e9]
    bd = body_of(ses, 'measure the lofted body')
    for i in range(bd.Edges.Count):
        e = bd.Edges.Item(i)
        tn = type_name(e.Geometry)
        if 'Circ' in tn or 'Ellip' in tn:
            x = extents_of(e)
            pts = [x[0:3], x[3:6]]
        else:
            pts = [pt3(e.StartVertex.Point), pt3(e.EndVertex.Point)]
        for q in pts:
            for k in range(3):
                mn[k] = min(mn[k], q[k])
                mx[k] = max(mx[k], q[k])
    return mn + mx


def set_equation(ses, prm, eq):
    ses.Parameters.OpenParameterTransaction()
    prm.Equation = str(eq)
    ses.Parameters.CloseParameterTransaction()
    if prm.Equation != str(eq):
        raise RuntimeError('the equation %s did not stick (reads %s)' % (eq, prm.Equation))


def within(got, want, rel):
    return abs(got - want) <= max(rel * abs(want), 1e-9)


# ---------------------------------------------------------------------------------------------------------------- parts

def new_state(built, subdefs, extra, created, id_):
    return {'built': built, 'subdefs': subdefs, 'extra': extra, 'created': created, 'id': id_, 'exact_box': False, 'color': None, 'placements': None,
            'tree': [], 'selections': [], 'cons': {}, 'step_check': None, 'config_check': None, 'asm': None, 'reopened': False, 'final': True, 'occ': {}}


def build_design(d, ses, state):
    sketch = None
    sketch_plane = None
    n = 0
    named = {}
    for op in d['ops']:
        n += 1
        budget_check('step ' + str(n) + ' of ' + d['id'])
        t = op['type']
        stage('step %d of %s: %s' % (n, d['id'], t))
        if t == 'sketch':
            pl = op['plane'] if 'plane' in op else None
            plane_obj = None
            frame = 'XY'
            on_face = False
            face_n = None
            if has(op, 'on_face'):
                plane_obj = face_by_selector(body_of(ses, 'step %d of %s: the sketch face' % (n, d['id'])), op['on_face'])
                on_face = True
                face_n = str(op['on_face']['face']['normal'])
                fg = plane_obj.Geometry
                fr = fg.RootPoint
                fnv = fg.Normal
                fk = -1.0 if plane_obj.IsSenseReversed else 1.0
                state['selections'].append(OrderedDict([('step', n), ('feature', 'Sketch' + str(n)), ('kind', 'sketch_face'), ('face_normal', face_n),
                    ('normal_read', [rnd(fk * fnv.X, 6), rnd(fk * fnv.Y, 6), rnd(fk * fnv.Z, 6)]),
                    ('plane_point_mm', [rnd(fr.X * MM_PER_UNIT, 4), rnd(fr.Y * MM_PER_UNIT, 4), rnd(fr.Z * MM_PER_UNIT, 4)])]))
            elif isinstance(pl, basestring):
                plane_obj = ses.DesignPlanes.Item(PLANE_NAME[pl])
                frame = pl
            elif isinstance(pl, dict) and has(pl, 'base'):
                if pl['base'] != 'XY':
                    raise RuntimeError('offset plane from a base other than XY is not scripted')
                plane_obj = ses.DesignPlanes.CreateAtOffsetToPlane(None, ses.DesignPlanes.Item('XY-Plane'), mm(pl['offset']), 'Offset' + str(n))
            elif isinstance(pl, dict) and has(pl, 'normal'):
                if [x for x in pl['origin'] if x != 0]:
                    raise RuntimeError('a sketch plane not through the origin is not scripted')
                frame = {'X': 'YZ', 'Y': 'XZ', 'Z': 'XY'}[pl['normal']]
                plane_obj = ses.DesignPlanes.Item(PLANE_NAME[frame])
            else:
                raise RuntimeError('sketch plane form is not scripted')
            sk = ses.Sketches.AddSketch(None, plane_obj, 'Sketch' + str(n))
            sk.BeginChange()
            for e in op['entities']:
                if e.get('construction'):
                    raise RuntimeError('construction entities are not scripted')
                et = e['type']
                if et == 'rect_center':
                    if on_face:
                        raise RuntimeError('a centered rectangle on a face is not scripted')
                    c = uv(frame, e['c'])
                    hw = e['w'] / 2.0
                    hh = e['h'] / 2.0
                    sk.Figures.AddRectangle(mm(c[0] - hw), mm(c[1] - hh), mm(c[0] + hw), mm(c[1] + hh))
                elif et == 'rect_2pt':
                    a = sk_uv(frame, face_n, e['p1'])
                    b = sk_uv(frame, face_n, e['p2'])
                    sk.Figures.AddRectangle(mm(min(a[0], b[0])), mm(min(a[1], b[1])), mm(max(a[0], b[0])), mm(max(a[1], b[1])))
                elif et == 'circle':
                    c = sk_uv(frame, face_n, e['c'])
                    sk.Figures.AddCircle(mm(c[0]), mm(c[1]), mm(e['r']))
                elif et == 'line':
                    a = uv(frame, e['a'])
                    b = uv(frame, e['b'])
                    sk.Figures.AddLine(mm(a[0]), mm(a[1]), mm(b[0]), mm(b[1]))
                elif et == 'arc':
                    # an Alibre arc runs counter-clockwise from its start to its end: swap the ends of a clockwise one
                    a = uv(frame, e['a'])
                    b = uv(frame, e['b'])
                    c = uv(frame, e['c'])
                    cross = (a[0] - c[0]) * (b[1] - c[1]) - (a[1] - c[1]) * (b[0] - c[0])
                    if cross < 0:
                        a, b = b, a
                    sk.Figures.AddCircularArcByCenterStartEnd(mm(c[0]), mm(c[1]), mm(a[0]), mm(a[1]), mm(b[0]), mm(b[1]))
                elif et == 'point':
                    sk.Figures.AddSketchPoint(0.0, 0.0)
                else:
                    raise RuntimeError('sketch entity ' + et + ' is not scripted')
            sk.EndChange()
            if has(op, 'width_expression'):
                # dimension the rectangle side that carries the width (its length is the recipe's w) and drive it by the expression
                e0 = op['entities'][0]
                if e0['type'] == 'rect_center':
                    wmm = float(e0['w'])
                else:
                    a = uv(frame, e0['p1'])
                    b = uv(frame, e0['p2'])
                    wmm = abs(a[0] - b[0])
                side = None
                for fi in range(sk.Figures.Count):
                    fg = sk.Figures.Item(fi)
                    if abs(fg.Length - mm(wmm)) < 1e-7:
                        side = fg
                        break
                if side is None:
                    raise RuntimeError('the rectangle has no side of length %s mm' % wmm)
                sk.BeginChange()
                dim = sk.Dimensions.PlaceLinearDimension(side, None)
                sk.EndChange()
                set_equation(ses, dim.Parameter, op['width_expression'])
            sketch = sk
            sketch_plane = frame
            if has(op, 'name'):
                named[op['name']] = sk
        elif t == 'extrude':
            if op['extent'] != 'distance' or op['direction'] not in ('+', '-') or op['op'] not in ('new', 'join', 'cut'):
                raise RuntimeError('this extrude form is not scripted')
            # direction '-' is the API's isDirectionReversed: a part sketched on XY then runs to -Z, and a cut sketched on a face runs into the material
            # (measured on 28.1.1: the unreversed form of a sketch on a face runs outward, so a cut needs '-')
            rev = (op['direction'] == '-')
            if op['op'] == 'cut':
                xf = ses.Features.AddExtrudedCutout(sketch, mm(op['distance']), en('ADPartFeatureEndCondition', 0), None, None, 0.0, en('ADDirectionType', 0), None, None, rev, None, False,
                                                    'Extrude' + str(n), 'Depth' + str(n), 'Angle' + str(n))
            else:
                xf = ses.Features.AddExtrudedBoss(sketch, mm(op['distance']), en('ADPartFeatureEndCondition', 0), None, None, 0.0, en('ADDirectionType', 0), None, None, rev, None, False,
                                                  'Extrude' + str(n), 'Depth' + str(n), 'Angle' + str(n))
            if has(op, 'distance_expression'):
                set_equation(ses, xf.DepthParameter, op['distance_expression'])
        elif t == 'revolve':
            ax = ses.DesignAxes.Item('Z-Axis')
            ses.Features.AddRevolvedBoss(sketch, None, ax, float(op['angle']) * PI / 180.0, 'Revolve' + str(n))
        elif t == 'sweep':
            ses.Features.AddSweptBoss(named[op['profile']], new_collector([named[op['path']]]), False, en('ADPartFeatureEndCondition', 5), None, None, 0.0, None, False, 'Sweep' + str(n))
        elif t == 'loft':
            profiles = [named[pn] for pn in op['profiles']]
            ses.Features.AddLoftBoss(new_collector(profiles), None, None, None, None, en('ADLoftGuideType', 5), False, False, False, False, 'Loft' + str(n))
            state['exact_box'] = True
        elif t == 'hole':
            if not op.get('through_all'):
                raise RuntimeError('only through-all holes are scripted')
            face = face_by_selector(body_of(ses, 'step %d of %s: the hole face' % (n, d['id'])), op['on_face'])
            if op['on_face']['face']['normal'] != '+Z':
                raise RuntimeError('a hole on a face other than +Z is not scripted')
            hs = ses.Sketches.AddSketch(None, face, 'HoleSketch' + str(n))
            hs.BeginChange()
            hs.Figures.AddSketchPoint(mm(op['at'][0]), mm(op['at'][1]))
            hs.EndChange()
            if op['hole_type'] == 'counterbore':
                # the through-all form of AddCounterBoredHole fails inside Alibre with a null reference (every argument form was tried),
                # so the hole goes to a depth equal to the part's thickness along the face normal, which cuts the same material
                ex = part_extents(ses)
                thick = ex[5] - ex[2]
                ses.Features.AddCounterBoredHole(hs, thick, mm(op['dia']), mm(op['cb_depth']), mm(op['cb_dia']), False, None, en('ADHoleDepthCondition', 0), None, None, 0.0,
                                                 'Hole' + str(n), 'HoleDepth' + str(n))
            else:
                ses.Features.AddSimpleHole(hs, mm(1), mm(op['dia']), False, None, en('ADHoleDepthCondition', 3), None, None, 0.0, 'Hole' + str(n), 'HoleDepth' + str(n))
        elif t == 'fillet':
            fb = body_of(ses, 'step %d of %s: the fillet edges' % (n, d['id']))
            es = [edge_by_selector(fb, s) for s in op['edges']]
            picked = []
            for pe in es:
                v0 = pe.StartVertex.Point
                v1 = pe.EndVertex.Point
                picked.append(OrderedDict([('start_mm', [rnd(v0.X * MM_PER_UNIT, 4), rnd(v0.Y * MM_PER_UNIT, 4), rnd(v0.Z * MM_PER_UNIT, 4)]),
                                           ('end_mm', [rnd(v1.X * MM_PER_UNIT, 4), rnd(v1.Y * MM_PER_UNIT, 4), rnd(v1.Z * MM_PER_UNIT, 4)])]))
            state['selections'].append(OrderedDict([('step', n), ('feature', 'Fillet' + str(n)), ('kind', 'fillet_edges'), ('r', op['r']), ('edges_read', picked)]))
            ses.Features.AddConstantRadiusFilletFeature(new_collector(es), mm(op['r']), False, 'FilletR' + str(n), 'Fillet' + str(n))
        elif t == 'fillet_variable':
            # the two arrays hold one start radius and one end radius per edge; the start is at the edge's start vertex
            e = edge_by_selector(body_of(ses, 'step %d of %s: the edge' % (n, d['id'])), op['edge'])
            p0 = pt3(e.StartVertex.Point)
            rs = op['r_start']
            re_ = op['r_end']
            ds = dist3(p0, [rs['at'][0] / MM_PER_UNIT, rs['at'][1] / MM_PER_UNIT, rs['at'][2] / MM_PER_UNIT])
            de = dist3(p0, [re_['at'][0] / MM_PER_UNIT, re_['at'][1] / MM_PER_UNIT, re_['at'][2] / MM_PER_UNIT])
            if ds <= de:
                r0, r1 = rs['r'], re_['r']
            else:
                r0, r1 = re_['r'], rs['r']
            ra = ref_of(System.Array, System.Array[System.Object]([mm(r0)]))
            rb = ref_of(System.Array, System.Array[System.Object]([mm(r1)]))
            ses.Features.AddVariableRadiusFilletFeature(new_collector([e]), ra, rb, False, 'VarFillet' + str(n))
            # the answer key has no volume for a variable fillet, so check which end is larger: the center of gravity moves toward the smaller radius
            zr = {}
            zr[rnd(rs['at'][2], 3)] = rs['r']
            zr[rnd(re_['at'][2], 3)] = re_['r']
            zk = sorted(zr.keys())
            if len(zk) == 2 and near(e.StartVertex.Point.X, e.EndVertex.Point.X) and near(e.StartVertex.Point.Y, e.EndVertex.Point.Y):
                ppf = phys(ses)
                cx, cy, cz = ref_of(float), ref_of(float), ref_of(float)
                ppf.GetCenterOfGravity(cx, cy, cz)
                exf = part_extents(ses)
                mid = (exf[2] + exf[5]) / 2.0
                big_top = zr[zk[1]] > zr[zk[0]]
                if (cz.Value < mid) != big_top:
                    raise RuntimeError('the variable fillet is larger at the wrong end of the edge')
        elif t == 'chamfer':
            e = edge_by_selector(body_of(ses, 'step %d of %s: the edge' % (n, d['id'])), op['edge'])
            n1, n2, n3, n4 = 'ChD1_' + str(n), 'ChD2_' + str(n), 'ChA_' + str(n), 'Chamfer' + str(n)
            if op['mode'] == 'distance':
                ses.Features.AddEdgeChamferFeature(new_collector([e]), en('ADEdgeChamferType', 2), mm(op['d1']), mm(op['d1']), 0.0, False, n1, n2, n3, n4)
            elif op['mode'] == 'two_distances':
                # Alibre's first distance runs on the side face and the second on the top face; a flipped chamfer swaps them
                da, db = (op['d2'], op['d1']) if op.get('flip') else (op['d1'], op['d2'])
                ses.Features.AddEdgeChamferFeature(new_collector([e]), en('ADEdgeChamferType', 0), mm(da), mm(db), 0.0, False, n1, n2, n3, n4)
            elif op['mode'] == 'distance_angle':
                # the recipe's distance is on the +Z reference face and the angle is to that face; flipped puts the distance on the
                # other face. Alibre takes the distance on the side face and the angle from it: legs top T and side S -> (S, atan(T/S)).
                tn = math.tan(float(op['angle']) * PI / 180.0)
                if op.get('flip'):
                    top, side = op['d1'] * tn, op['d1']
                else:
                    top, side = op['d1'], op['d1'] * tn
                ses.Features.AddEdgeChamferFeature(new_collector([e]), en('ADEdgeChamferType', 1), mm(side), 0.0, math.atan2(top, side), False, n1, n2, n3, n4)
            else:
                raise RuntimeError('this chamfer form is not scripted')
        elif t == 'app_specific':
            o = op['op']
            p = op.get('params')
            if o == 'sketch3d':
                s3 = ses.Sketches3D.Add3DSketch('Sketch3D' + str(n))
                s3.BeginChange()
                for e in p['entities']:
                    if e['type'] != 'line':
                        raise RuntimeError('3D sketch entity ' + e['type'] + ' is not scripted')
                    s3.Figures.AddLine(mm(e['a'][0]), mm(e['a'][1]), mm(e['a'][2]), mm(e['b'][0]), mm(e['b'][1]), mm(e['b'][2]))
                s3.EndChange()
                named[p['name']] = s3
            elif o == 'parameter':
                # a user length parameter: its Value is in its own display unit (mm here); an equation that names it
                # evaluates to the API's centimeters, so a sketch dimension or a depth driven by it comes out right
                up = ses.Parameters.NewParameter(p['name'], en('ADParameterType', 0))
                ses.Parameters.OpenParameterTransaction()
                up.Units = en('ADUnits', 200)
                up.Value = float(p['value'])
                ses.Parameters.CloseParameterTransaction()
            elif o == 'appearance':
                if p['target'] != 'part':
                    raise RuntimeError('only the color of the whole part is scripted')
                rgb = RGB[str(p['color'])]
                ses.Color = int(rgb)
                state['color'] = rgb
            else:
                raise RuntimeError('app_specific ' + str(o) + ' is not scripted')
        else:
            raise RuntimeError('operation ' + str(t) + ' is not scripted')


# ---------------------------------------------------------------------------------------------------------------- assemblies
# Face and edge selectors in an assembly recipe are in the component's own frame, so they are found in the part's own session.
FILE_DEPS = {}      # a built subassembly or part file -> every file of this run a row that places it should list
MADE_C = {'list': None}


def plane_face_at(body, n, z):
    """The planar face at height z whose outward normal is n (+1 or -1 along Z)."""
    hits = []
    for i in range(body.Faces.Count):
        f = body.Faces.Item(i)
        g = f.Geometry
        if 'Plane' not in type_name(g):
            continue
        nz = g.Normal.Z
        if f.IsSenseReversed:
            nz = -nz
        if abs(nz - n) < 1e-6 and abs(g.RootPoint.Z - z) < 1e-6:
            hits.append(f)
    if len(hits) != 1:
        raise RuntimeError('planar face selector matched %d faces' % len(hits))
    return hits[0]


def cylinder_face_of(body):
    hits = []
    for i in range(body.Faces.Count):
        f = body.Faces.Item(i)
        if 'Cyl' in type_name(f.Geometry):
            hits.append(f)
    if len(hits) != 1:
        raise RuntimeError('the part has %d cylindrical faces, not one' % len(hits))
    return hits[0]


def sel_face(occ, sel):
    """The planar face (or the part's one cylinder) a recipe selector names, in the component's part."""
    body = body_of(occ.DesignSession, 'a selector face of a component')
    nm = NORMAL_AXIS[sel['face']['normal']]
    c = sel['face']['contains']
    if nm[2] != 0:
        return plane_face_at(body, nm[2], c[2] / MM_PER_UNIT)
    hits = face_hits(body, sel)
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        raise RuntimeError('face selector matched %d faces' % len(hits))
    return cylinder_face_of(body)


def world_m(occ):
    return [float(x) for x in occ.WorldTransform.Array()]


def xf_pt(m, p):
    return [p[0] * m[0] + p[1] * m[4] + p[2] * m[8] + m[12], p[0] * m[1] + p[1] * m[5] + p[2] * m[9] + m[13], p[0] * m[2] + p[1] * m[6] + p[2] * m[10] + m[14]]


def xf_dir(m, v):
    return [v[0] * m[0] + v[1] * m[4] + v[2] * m[8], v[0] * m[1] + v[1] * m[5] + v[2] * m[9], v[0] * m[2] + v[1] * m[6] + v[2] * m[10]]


def world_plane(occ, face):
    """(point, unit normal) in world API units (cm)."""
    g = face.Geometry
    nv = [g.Normal.X, g.Normal.Y, g.Normal.Z]
    if face.IsSenseReversed:
        nv = [-nv[0], -nv[1], -nv[2]]
    m = world_m(occ)
    return [xf_pt(m, [g.RootPoint.X, g.RootPoint.Y, g.RootPoint.Z]), xf_dir(m, nv)]


def world_axis(occ, face):
    """(point on the axis, unit direction, radius) of a cylindrical face in world API units (cm)."""
    g = face.Geometry
    m = world_m(occ)
    return [xf_pt(m, [g.BasePoint.X, g.BasePoint.Y, g.BasePoint.Z]), xf_dir(m, [g.Axis.X, g.Axis.Y, g.Axis.Z]), g.Radius]


def proxy(asm, occ, face):
    return asm.NewTargetProxy(occ, face)


# ---- placements, nesting and the constraint helpers of assembly recipes A11 and up ----
# A placement is kept as 16 doubles in API units (cm), row-major, the first three rows the images of the part's own X, Y and Z axes and the
# translation in the last row: the layout CreateTransform takes and Occurrence.WorldTransform.Array() returns (probed on 28.1.1).
def rot_mat(axis, deg):
    """3x3 row-major, R * v turns v counter-clockwise about the axis seen from its positive end."""
    n = math.sqrt(float(axis[0]) ** 2 + float(axis[1]) ** 2 + float(axis[2]) ** 2)
    x, y, z = axis[0] / n, axis[1] / n, axis[2] / n
    a = float(deg) * PI / 180.0
    c, s = math.cos(a), math.sin(a)
    t = 1.0 - c
    r = [t * x * x + c, t * x * y - s * z, t * x * z + s * y, t * x * y + s * z, t * y * y + c, t * y * z - s * x, t * x * z - s * y, t * y * z + s * x, t * z * z + c]
    return [round(v, 12) for v in r]


def insert_m(i):
    """The placement an insert asks for: its turn, then its translation (mm in the recipe, cm here)."""
    at = [60.0, 0.0, 0.0] if isinstance(i['at'], basestring) else [float(i['at'][0]), float(i['at'][1]), float(i['at'][2])]   # "off to the side": 60 mm along +X
    r = [1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0]
    if has(i, 'rotate'):
        r = rot_mat(i['rotate']['axis'], i['rotate']['deg'])
    return [r[0], r[3], r[6], 0.0, r[1], r[4], r[7], 0.0, r[2], r[5], r[8], 0.0, mm(at[0]), mm(at[1]), mm(at[2]), 1.0]


def mat_mul4(a, b):
    """Row-vector convention: a point goes through a first, then b."""
    r = [0.0] * 16
    for i in range(4):
        for j in range(4):
            s = 0.0
            for k in range(4):
                s += float(a[4 * i + k]) * float(b[4 * k + j])
            r[4 * i + j] = s
    return r


def ins_name(i):
    return str(i['name']) if has(i, 'name') else str(i['recipe'])


def check_pose(o, want, r_scored, tol_mm, tol_r, what):
    """The world transform the API reports against the one the recipe asks for."""
    got = world_m(o)
    gt = ','.join(str(rnd(got[12 + k] * MM_PER_UNIT, 4)) for k in range(3))
    wt = ','.join(str(rnd(want[12 + k] * MM_PER_UNIT, 4)) for k in range(3))
    for k in range(3):
        expect(abs(got[12 + k] - want[12 + k]) * MM_PER_UNIT < tol_mm, what + ' is at ' + gt + ' mm, not ' + wt)
    # a part whose turn about its own axis cannot be seen (revolved) is still checked for where its own Z axis points
    for k in range(11):
        if k % 4 == 3:
            continue
        if not r_scored and k < 8:
            continue
        expect(abs(got[k] - want[k]) < tol_r, what + ' is turned differently from the recipe (matrix entry %d reads %s, not %s)' % (k, rnd(got[k], 6), rnd(want[k], 6)))


def safe_read(o, name):
    try:
        return str(getattr(o, name))
    except Exception as e:
        return 'unreadable (%s)' % exc_hresult(e)


def add_tree(state, o, file_, want, path, r_scored, top):
    """Every leaf part occurrence the recipe places, with the world transform it must have at the end: a subassembly's children are the
    subassembly's own placements carried by the placement of the subassembly (child transform times parent transform)."""
    if file_ not in state['subdefs']:
        state['tree'].append({'occ': o, 'path': path, 'want': want, 'r': r_scored, 'top': top})
        return
    defs = state['subdefs'][file_]
    mark('read the components of ' + path)
    held = o.Occurrences.Count
    if held != len(defs):
        # Alibre Design 29.1 listed no components for a subassembly placed inside a subassembly (A13-pair in A13-mid): the log says what the
        # occurrence looks like, the owning assembly is regenerated once and the occurrence is read again
        say('  %s lists %d components, the recipe has %d (anchored %s, hidden %s, suppressed %s)' % (path, held, len(defs), safe_read(o, 'IsAnchored'), safe_read(o, 'IsHidden'), safe_read(o, 'IsSuppressed')))
        owner = state.get('cur_asm')
        if owner is not None:
            stage('regenerate the assembly, then read the components of ' + path + ' again')
            owner.RegenerateDesign(True)
            held = o.Occurrences.Count
            say('  after a regenerate %s lists %d components' % (path, held))
    expect(held == len(defs), '%s holds %d components, not %d' % (path, held, len(defs)))
    for k in range(len(defs)):
        ci = defs[k]
        child = o.Occurrences.Item(k)
        if has(ci, 'grounded'):
            expect(bool(child.IsAnchored) == bool(ci['grounded']), path + '/' + ins_name(ci) + ' lost its grounding inside the subassembly')
        rs = bool(ci['R_scored']) if has(ci, 'R_scored') else True
        add_tree(state, child, ci['recipe'], mat_mul4(insert_m(ci), want), path + '/' + ins_name(ci), rs, top)


def add_extra(state, f):
    if f not in state['extra']:
        state['extra'].append(f)


def close_doc(s):
    s.Close(False)


def run_sessions():
    """The sessions this run opened (everything not open when it started: the person's own documents are never touched)."""
    out = []
    ss = root().Sessions
    for i in range(ss.Count):
        s = ss.Item(i)
        if str(s.Identifier) not in RUN['baseline']:
            out.append(s)
    return out


def close_all_sessions():
    """Close what this run still holds open, before a file it saved is opened fresh."""
    guard = 0
    while guard < 50:
        mine = run_sessions()
        if not mine:
            return
        try:
            close_doc(mine[0])
        except Exception as e:
            say('  a session did not close: ' + exc_text(e))
        guard += 1


def no_open_sessions(what):
    left = run_sessions()
    if left:
        raise RuntimeError('%s: %d session(s) of this run are still open' % (what, len(left)))


def find_config(o, name):
    """A part configuration of the occurrence's part by name, else a clear list of the names there are."""
    cf = o.DesignSession.Configurations
    names = []
    for k in range(cf.Count):
        q = cf.Item(k)
        names.append(str(q.Name))
        if str(q.Name) == name:
            return q
    if name == 'Default' and cf.Count > 0:
        say('  no configuration is named Default: the first one is used')
        return cf.Item(0)
    raise RuntimeError('the part has no configuration %s (it has: %s)' % (name, ', '.join(names)))


def save_doc(s, name, step):
    """Blank the personal properties, save as <name> in the output folder and, when asked, write <name>.step."""
    stage('save ' + name)
    s.DesignProperties.Number = ''
    s.DesignProperties.Description = ''
    s.SaveAs(ref_of(System.Object, RUN['folder']), str(name))
    if step:
        # the STEP of a subassembly is a convenience for whoever converts it: a failure here is logged, not fatal
        stage('export STEP of ' + name)
        try:
            s.ExportAP214(os.path.join(RUN['folder'], name))   # Alibre appends .stp
            stp = os.path.join(RUN['folder'], name + '.stp')
            if os.path.exists(stp):
                dst = os.path.join(RUN['folder'], name + '.step')
                os.rename(stp, dst)
                neutral_step_header(dst, name + '.step')
            else:
                say('  no STEP written for ' + name)
        except Exception as e:
            say('  STEP export of %s failed: %s' % (name, exc_text(e)))
            for x in (name + '.step', name + '.stp'):   # never an un-neutralized STEP
                xp = os.path.join(RUN['folder'], x)
                if os.path.exists(xp):
                    purge(xp)


def add_c(asm, pa, pb, type_, off, rev, name):
    c = asm.AssemblyConstraints.AddConstraint(pa, pb, en('ADAssemblyConstraintType', type_), float(off), bool(rev), name, name)
    if c.HasError:
        raise RuntimeError('the solver rejected the %s constraint (HasError is set)' % name)
    if MADE_C['list'] is not None:
        MADE_C['list'].append(c)
    return c


def add_c_ex(asm, pa, pb, type_, bound, v1, v2, rev, name, read_back):
    """bound 5 = AD_BOUNDED_TYPE (v1 = minimum, v2 = maximum)."""
    c = asm.AssemblyConstraints.AddConstraintEx(pa, pb, en('ADAssemblyConstraintType', type_), en('ADAssemblyConstraintBoundType', bound), float(v1), float(v2), bool(rev), name, name, None)
    if c.HasError:
        c.Delete()
        raise RuntimeError('the solver rejected the combined limits of the %s constraint (HasError is set)' % name)
    if MADE_C['list'] is not None:
        MADE_C['list'].append(c)
    # an offset's bounds read back exactly as given (reversed = false); an Angle's bounds read back empty (probed on 28.1.1), so they are not read
    if read_back:
        expect(abs(c.MinimumOffset.Value - v1) < 1e-6, '%s minimum reads %s, not %s' % (name, c.MinimumOffset.Value, v1))
        expect(abs(c.MaximumOffset.Value - v2) < 1e-6, '%s maximum reads %s, not %s' % (name, c.MaximumOffset.Value, v2))
    return c


def origin_point(s):
    """The design point at the origin of a part or assembly session."""
    pts = s.DesignPoints
    for k in range(pts.Count):
        p = pts.Item(k)
        g = p.Geometry   # the interface's own member (IADDesignPoint.Point exists only on the implementation class)
        if near(g.X, 0) and near(g.Y, 0) and near(g.Z, 0):
            return p
    raise RuntimeError('the design has no design point at its origin to hold a point constraint')


def tgt(asm, o, sel):
    """A constraint target: a design plane, a design axis or the origin point of the component's part, else one of its faces."""
    s = o.DesignSession
    if has(sel, 'plane'):
        return asm.NewTargetProxy(o, s.DesignPlanes.Item(PLANE_NAME[str(sel['plane'])]))
    if has(sel, 'axis'):
        return asm.NewTargetProxy(o, s.DesignAxes.Item(str(sel['axis']) + '-Axis'))
    if has(sel, 'point'):
        return asm.NewTargetProxy(o, origin_point(s))
    return asm.NewTargetProxy(o, sel_face(o, sel))


def step_vertices_mm(path):
    """Every vertex of an exported STEP, in mm, read from the file itself."""
    t = read_bytes(path).decode('latin-1')
    m = re.search(r'SI_UNIT\(\s*(\$|\.(\w+)\.)\s*,\s*\.METRE\.\s*\)', t)
    if not m:
        raise RuntimeError('the exported STEP declares no meter-based length unit')
    pre = m.group(2) if m.group(2) else '$'
    if pre not in STEP_PREFIX_MM:
        raise RuntimeError('the exported STEP length unit prefix %s is not known' % pre)
    f = STEP_PREFIX_MM[pre]
    pts = {}
    for c in re.finditer(r"#(\d+)\s*=\s*CARTESIAN_POINT\(\s*'[^']*'\s*,\s*\(([^)]*)\)\s*\)", t):
        pts[c.group(1)] = c.group(2)
    out = []
    for v in re.finditer(r"VERTEX_POINT\(\s*'[^']*'\s*,\s*#(\d+)\s*\)", t):
        out.append([float(x.strip()) * f for x in pts[v.group(1)].split(',')])
    if not out:
        raise RuntimeError('the exported STEP has no vertices')
    return out


def z_levels(v):
    z = set(str(rnd(q[2], 3)) for q in v)
    return ', '.join(sorted(z, key=lambda s: float(s)))


def check_step_content(path, sc):
    """What the exported STEP itself must show for a recipe whose geometry the API session may not have refreshed (a part configuration, an edited
    source part): levels in z where a vertex must be, and levels where none may be."""
    v = step_vertices_mm(path)
    if has(sc, 'has_z'):
        for z in sc['has_z']:
            if not [q for q in v if abs(q[2] - float(z)) < 0.01]:
                raise RuntimeError('the exported STEP has no vertex at z = %s mm: the part change did not reach the exported geometry (vertex heights: %s)' % (z, z_levels(v)))
    if has(sc, 'no_z'):
        for z in sc['no_z']:
            if [q for q in v if abs(q[2] - float(z)) < 0.01]:
                raise RuntimeError('the exported STEP still has a vertex at z = %s mm: the old part geometry is still there' % z)


def step_vertex_box_mm(path):
    v = step_vertices_mm(path)
    mn = [1e300] * 3
    mx = [-1e300] * 3
    for xyz in v:
        for k in range(3):
            mn[k] = min(mn[k], xyz[k])
            mx[k] = max(mx[k], xyz[k])
    return mn + mx


def check_step_size(path, box):
    """Every vertex of the STEP must lie in the measured box, and the widest vertex span must reach a fifth of the box's widest side (a cylinder's
    only vertices are on its seam, so a full-box test would be wrong): a body at the wrong scale (a factor of 10 or more) fails one of the two."""
    sb = step_vertex_box_mm(path)
    for k in range(3):
        if sb[k] < box[k] - 0.01 or sb[k + 3] > box[k + 3] + 0.01:
            raise RuntimeError('the exported STEP reaches outside the measured box: %s mm' % ','.join(str(rnd(x, 3)) for x in sb))
    dv = max(sb[3] - sb[0], sb[4] - sb[1], sb[5] - sb[2])
    db = max(box[3] - box[0], box[4] - box[1], box[5] - box[2])
    if dv < 0.2 * db:
        raise RuntimeError('the exported STEP vertices span %s mm, the measured box %s mm: wrong scale' % (rnd(dv, 3), rnd(db, 3)))
    return sb


def mirrored_design(base):
    """The design with every x negated (a mirror across the YZ plane): its sketch entities and its fillet edges."""
    import copy
    c = copy.deepcopy(base)
    for op in c['ops']:
        if op['type'] == 'sketch':
            for e in op['entities']:
                if e['type'] in ('rect_center', 'circle'):
                    e['c'][0] = -e['c'][0]
                elif e['type'] == 'rect_2pt':
                    e['p1'][0] = -e['p1'][0]
                    e['p2'][0] = -e['p2'][0]
                else:
                    raise RuntimeError('a %s cannot be mirrored by the script' % e['type'])
        elif op['type'] == 'fillet':
            for ed in op['edges']:
                ed['edge']['through'][0] = -ed['edge']['through'][0]
        elif op['type'] != 'extrude':
            raise RuntimeError('a %s cannot be mirrored by the script' % op['type'])
    return c


def create_part(name):
    return root().CreateEmptyPartEx(str(name), False, False)   # no editor window: the person's own windows are not used


def create_assembly(name):
    return root().CreateEmptyAssemblyEx(str(name), False)


def open_doc(path):
    return root().OpenFileEx(str(path), False)


def build_part_file(pf, state):
    """A part file made inside an assembly recipe: the part of another design id, with named configurations that change its extrude depth."""
    base = None
    for x in DESIGNS:
        if x['id'] == pf['base']:
            base = x
    if base is None:
        raise RuntimeError('the base design %s is not in this script' % pf['base'])
    if has(pf, 'mirror'):
        base = mirrored_design(base)   # same volume and box as the base, mirrored across the YZ plane
    stage('build part file ' + pf['file'])
    ps = create_part(pf['file'])
    try:
        build_design(base, ps, new_state(state['built'], state['subdefs'], state['extra'], state['created'], pf['file']))
        default = ps.ActiveConfiguration
        cfgs = {}
        if base.get('expect') and base['expect'].get('volume') is not None:
            pq = phys(ps)
            expect(within(pq.Volume * MM_PER_UNIT ** 3, base['expect']['volume'], 1e-4), "the volume of %s is not the base design's %s mm3" % (pf['file'], base['expect']['volume']))
        pp = phys(ps)
        v0 = pp.Volume
        for cf in pf['configurations']:
            cfg = ps.Configurations.AddConfiguration(cf['name'], True)
            cfgs[str(cf['name'])] = cfg
            ps.ActiveConfiguration = cfg
            expect(ps.ActiveConfiguration.Name == cf['name'], 'configuration %s did not become active' % cf['name'])
            xf = None
            for k in range(ps.Features.Count):
                f = ps.Features.Item(k)
                if str(f.Name).startswith('Extrude'):
                    xf = f
            if xf is None:
                raise RuntimeError('the part has no extrude to give a configuration its own depth')
            ps.Parameters.OpenParameterTransaction()
            xf.DepthParameter.Value = mm(cf['extrude_depth'])
            ps.Parameters.CloseParameterTransaction()
            ps.RegenerateDesign(True)
            pp = phys(ps)
            depth0 = None
            for o0 in base['ops']:
                if o0['type'] == 'extrude':
                    depth0 = float(o0['distance'])
            expect(abs(pp.Volume / v0 - float(cf['extrude_depth']) / depth0) < 1e-6,
                   'configuration %s has volume ratio %s, not %s' % (cf['name'], rnd(pp.Volume / v0, 6), rnd(float(cf['extrude_depth']) / depth0, 6)))
            ps.ActiveConfiguration = default
            ps.RegenerateDesign(True)
            pp = phys(ps)
            expect(abs(pp.Volume - v0) < 1e-9, 'the default configuration changed when another one was made')
        # the part is saved with the configuration the assembly uses ACTIVE, so the part session's geometry is the occurrence's
        if has(pf, 'active') and str(pf['active']) in cfgs:
            ps.ActiveConfiguration = cfgs[str(pf['active'])]
            ps.RegenerateDesign(True)
            expect(ps.ActiveConfiguration.Name == cfgs[str(pf['active'])].Name, 'configuration %s is not the active one' % pf['active'])
        save_doc(ps, pf['file'], False)
    finally:
        close_doc(ps)
    path = os.path.join(RUN['folder'], pf['file'] + '.AD_PRT')
    if not os.path.exists(path):
        raise RuntimeError('the part file %s was not saved' % pf['file'])
    state['built'][pf['file']] = path
    state['created'].append(pf['file'])
    FILE_DEPS[pf['file']] = [pf['file'] + '.AD_PRT']
    add_extra(state, pf['file'] + '.AD_PRT')


def build_subassembly(sd, state):
    stage('build subassembly ' + sd['file'])
    sub = create_assembly(sd['file'])
    try:
        st = new_state(state['built'], state['subdefs'], state['extra'], state['created'], sd['file'])
        asm_ops(sd['ops'], sub, st)
        if st['asm'] is not None:
            sub = st['asm']
        asm_final(st)
        save_doc(sub, sd['file'], True)
    finally:
        close_doc(sub)
    path = os.path.join(RUN['folder'], sd['file'] + '.AD_ASM')
    if not os.path.exists(path):
        raise RuntimeError('the subassembly %s was not saved' % sd['file'])
    state['built'][sd['file']] = path
    state['created'].append(sd['file'])
    deps = [sd['file'] + '.AD_ASM']
    if os.path.exists(os.path.join(RUN['folder'], sd['file'] + '.step')):
        deps.append(sd['file'] + '.step')
    for q in sd['ops']:
        if has(q, 'insert') and str(q['insert']['recipe']) in FILE_DEPS:
            deps += FILE_DEPS[str(q['insert']['recipe'])]
    seen = []
    for x in deps:
        if x not in seen:
            seen.append(x)
    FILE_DEPS[sd['file']] = seen
    for f in seen:
        add_extra(state, f)


def asm_final(state):
    """After every constraint: each placed part is where the recipe says (translation to 1e-5 mm, matrix to 1e-6)."""
    for t in state['tree']:
        if t['top'].IsSuppressed:
            continue
        check_pose(t['occ'], t['want'], t['r'], 1e-5, 1e-6, 'component ' + t['path'])


def asm_ops(ops, asm, state):
    gf = asm.GeometryFactory
    state['cur_asm'] = asm   # the assembly these steps place into, for the diagnostics that regenerate it
    occ = {}
    sub_of = {}
    top = []
    cons = state['cons']
    cfg_name = ''
    for op in ops:
        budget_check('an assembly step of ' + str(state['id']))
        if has(op, 'subassembly'):
            sd = op['subassembly']
            state['subdefs'][sd['file']] = [q['insert'] for q in sd['ops'] if has(q, 'insert')]
            if sd['file'] not in state['built']:
                build_subassembly(sd, state)
        elif has(op, 'part_file'):
            if op['part_file']['file'] not in state['built']:
                build_part_file(op['part_file'], state)
        elif has(op, 'insert'):
            i = op['insert']
            path = state['built'].get(i['recipe'])
            if str(i['recipe']) in FILE_DEPS:
                for f in FILE_DEPS[str(i['recipe'])]:
                    add_extra(state, f)
            if not path:
                raise RuntimeError('component %s was not built in this run (its own recipe failed or was skipped above)' % i['recipe'])
            want = insert_m(i)
            if has(i, 'rotate'):
                t = gf.CreateTransform(ref_of(System.Array, System.Array[System.Double](want)))
            else:
                t = gf.CreateTranslationTransformByXYZ(want[12], want[13], want[14])
            p = str(path)
            stage('insert %s from %s' % (i['recipe'], ntpath.basename(p)))
            o = asm.RootOccurrence.Occurrences.Add(ref_of(System.Object, p), t)
            name = ins_name(i)
            # read the placement back: the full 3x3 and the translation the component got must be the ones asked for
            check_pose(o, want, True, 1e-6, 1e-6, 'component ' + name)
            occ[name] = o
            sub_of[name] = str(i['recipe'])
            if has(i, 'grounded'):
                o.IsAnchored = bool(i['grounded'])
                expect(bool(o.IsAnchored) == bool(i['grounded']), 'grounded')
            if has(i, 'flexible'):
                o.IsFlexible = bool(i['flexible'])
                expect(bool(o.IsFlexible) == bool(i['flexible']), 'flexible')
            cfg_name = ''
            if has(i, 'config'):
                cf = find_config(o, str(i['config']))
                cfg_name = str(cf.Name)   # the name Alibre gives it (the first configuration is 'Config<1>', not 'Default')
                o.Configuration = cf
                asm.RegenerateDesign(True)
                # the name may read back stale in this session: the saved assembly is checked after it is opened again (reopen)
                if o.Configuration.Name != cfg_name:
                    say('  occurrence configuration reads %s, asked %s (checked again after the reopen)' % (o.Configuration.Name, cfg_name))
            rs = bool(i['R_scored']) if has(i, 'R_scored') else True
            top.append({'name': name, 'file': str(i['recipe']), 'want': want, 'occ': o, 'rs': rs, 'config': cfg_name})
            add_tree(state, o, str(i['recipe']), want, name, rs, o)
        elif has(op, 'component'):
            o = occ[op['component']]
            if has(op, 'grounded'):
                o.IsAnchored = bool(op['grounded'])
                expect(bool(o.IsAnchored) == bool(op['grounded']), 'grounded')
            if has(op, 'visible'):
                o.IsHidden = not bool(op['visible'])
                expect(bool(o.IsHidden) == (not bool(op['visible'])), 'visible')
            if has(op, 'suppressed'):
                o.IsSuppressed = bool(op['suppressed'])
                expect(bool(o.IsSuppressed) == bool(op['suppressed']), 'suppressed')
        elif has(op, 'constraint'):
            c = op['constraint']
            oa = occ[str(c['a']['component'])] if has(c['a'], 'component') else None
            ob = occ[str(c['b']['component'])] if has(c['b'], 'component') else None   # the assembly origin of a ball has no component
            off = mm(c['offset']) if has(c, 'offset') else 0.0
            MADE_C['list'] = []
            ct = c['type']
            if ct == 'mate':
                fa = sel_face(oa, c['a'])
                fb = sel_face(ob, c['b'])
                add_c(asm, proxy(asm, oa, fa), proxy(asm, ob, fb), 1, off, False, 'Mate')
                pa = world_plane(oa, fa)
                pb = world_plane(ob, fb)
                expect(abs(dot3(pa[1], pb[1]) + 1) < 1e-6, 'mated faces are not opposed')
                expect(abs(dot3(sub3(pa[0], pb[0]), pb[1]) - off) < 1e-5, 'mate gap is not %s mm' % c['offset'])
            elif ct == 'flush':
                fa = sel_face(oa, c['a'])
                fb = sel_face(ob, c['b'])
                if has(c, 'limit'):
                    # a slide: Align of two faces whose normal is the travel direction, reversed = false. The stored offset is the SECOND proxy's face
                    # minus the FIRST proxy's face along that normal (probed on 28.1.1). At the recipe's pose the offset is measured, the travel at that
                    # pose is the moving part's own placement along the axis, and the stored bounds are offset0 + s * (limit - travel at the pose),
                    # s = +1 when the moving part is the second proxy and -1 when it is the first.
                    pa = world_plane(oa, fa)
                    pb = world_plane(ob, fb)
                    axv = {'X': [1, 0, 0], 'Y': [0, 1, 0], 'Z': [0, 0, 1]}[str(c['limit']['axis'])]
                    axi = AXIS_INDEX[str(c['limit']['axis'])]
                    expect(abs(dot3(axv, pa[1]) - 1) < 1e-6 and abs(dot3(pa[1], pb[1]) - 1) < 1e-6, 'the slide faces do not face the travel direction')
                    mov_name = str(c['b']['component']) if (has(c['limit'], 'moving') and str(c['limit']['moving']) == 'b') else str(c['a']['component'])
                    sgn = 1.0 if mov_name == str(c['b']['component']) else -1.0
                    tk = None
                    for tp in top:
                        if tp['name'] == mov_name:
                            tk = tp['want'][12 + axi] * MM_PER_UNIT
                    if tk is None:
                        raise RuntimeError('the moving component of a slide is not placed')
                    off0 = dot3(sub3(pb[0], pa[0]), pa[1])
                    b1 = off0 + sgn * (mm(c['limit']['min']) - mm(tk))
                    b2 = off0 + sgn * (mm(c['limit']['max']) - mm(tk))
                    lo, hi = min(b1, b2), max(b1, b2)
                    expect(off0 >= lo - 1e-6 and off0 <= hi + 1e-6, 'the pose is outside the slide limits (offset %s mm, stored %s to %s)' % (rnd(off0 * MM_PER_UNIT, 4), rnd(lo * MM_PER_UNIT, 4), rnd(hi * MM_PER_UNIT, 4)))
                    say('  slide limit stored as %s to %s mm (offset at the pose %s)' % (rnd(lo * MM_PER_UNIT, 4), rnd(hi * MM_PER_UNIT, 4), rnd(off0 * MM_PER_UNIT, 4)))
                    add_c_ex(asm, proxy(asm, oa, fa), proxy(asm, ob, fb), 2, 5, lo, hi, False, 'Slide', True)
                else:
                    # Align with the offset flag set puts a positive offset along the faces' common outward normal
                    add_c(asm, proxy(asm, oa, fa), proxy(asm, ob, fb), 2, off, off != 0, 'Flush')
                    pa = world_plane(oa, fa)
                    pb = world_plane(ob, fb)
                    expect(abs(dot3(pa[1], pb[1]) - 1) < 1e-6, 'flush faces do not face the same way')
                    expect(abs(dot3(sub3(pa[0], pb[0]), pa[1]) - off) < 1e-5, 'flush offset is not %s mm' % c['offset'])
            elif ct == 'angle':
                fa = sel_face(oa, c['a'])
                fb = sel_face(ob, c['b'])
                add_c(asm, proxy(asm, oa, fa), proxy(asm, ob, fb), 4, float(c['angle']) * PI / 180.0, False, 'Angle')
                pa = world_plane(oa, fa)
                pb = world_plane(ob, fb)
                ang = math.acos(max(-1.0, min(1.0, dot3(pa[1], pb[1])))) * 180.0 / PI
                expect(abs(ang - float(c['angle'])) < 0.01, 'angle is %s degrees' % rnd(ang, 3))
            elif ct == 'angle_limit':
                # An Angle between two design planes (revolute about Z: mate + Z axes aligned), value phi, proven on 28.1.1: the pair (fixed ZX plane,
                # moving YZ plane) gives a turn theta = 90 - phi, whatever the start pose. A signed range [lo, hi] inside -90..90 is therefore the
                # bounds [90 - hi, 90 - lo] (inside 0..180). A bounded Angle bounds at most a 180 degree span, so a wider range (0..180 of A15c) is
                # not stored: the part is built at its pose without the limit. Angle bounds cannot be read back; the final pose is checked.
                lo = float(c['limit']['min'])
                hi = float(c['limit']['max'])
                if lo >= -90 and hi <= 90 and str(c['a'].get('plane')) == 'YZ':
                    sel_b = {'component': c['b']['component'], 'plane': 'XZ'}
                    say('  angle limit: moving YZ plane against the fixed ZX plane, bounds %s to %s degrees for the turn %s to %s' % (90 - hi, 90 - lo, lo, hi))
                    add_c_ex(asm, tgt(asm, oa, c['a']), tgt(asm, ob, sel_b), 4, 5, (90.0 - hi) * PI / 180.0, (90.0 - lo) * PI / 180.0, False, 'TurnLimit', False)
                else:
                    say('  no rotation limit stored: an Alibre angle limit bounds at most a 180 degree span centered on a plane pair, and %s to %s is not one' % (lo, hi))
            elif ct == 'axis_align':
                add_c(asm, tgt(asm, oa, c['a']), tgt(asm, ob, c['b']), 2, 0.0, False, 'AxisAlign')
                if has(c['a'], 'axis') and has(c['b'], 'axis'):
                    # two design axes Aligned: they point the same (or the opposite) way and are one line. A design axis runs through its part's origin.
                    ia = AXIS_INDEX[str(c['a']['axis'])]
                    ib = AXIS_INDEX[str(c['b']['axis'])]
                    wa = world_m(oa)
                    wb = world_m(ob)
                    da = [wa[4 * ia], wa[4 * ia + 1], wa[4 * ia + 2]]
                    db = [wb[4 * ib], wb[4 * ib + 1], wb[4 * ib + 2]]
                    gap = [wa[12] - wb[12], wa[13] - wb[13], wa[14] - wb[14]]
                    along = dot3(gap, db)
                    perp = math.sqrt(max(0.0, dot3(gap, gap) - along * along))
                    expect(abs(abs(dot3(da, db)) - 1) < 1e-6 and perp < 1e-5, 'the two %s design axes are not one line' % c['a']['axis'])
            elif ct == 'axis_offset':
                # a design axis held at a distance from a design plane, bounded: the travel of a point of the component, whatever its turn
                add_c_ex(asm, tgt(asm, oa, c['a']), tgt(asm, ob, c['b']), 1, 5, mm(c['limit']['min']), mm(c['limit']['max']), False, 'AxisLimit', True)
            elif ct == 'point_mate':
                # a ball: the component's origin point held on the assembly's origin point; every turn about it stays free
                pa = tgt(asm, oa, c['a'])
                pb = asm.NewTargetProxy(asm.RootOccurrence, origin_point(asm))
                add_c(asm, pa, pb, 1, 0.0, False, 'BallMate')
                if has(c, 'cone_limit'):
                    say('  no cone limit stored: Alibre has no cone limit (the recipe asks for %s degrees); the pose is made' % c['cone_limit'])
            elif ct == 'insert':
                # Alibre mates faces, not edges (an edge target is refused). The end face of the pin mates to the hole's face, then the two
                # cylinders are aligned; the plane mate has to come first (a cylinder align first leaves the pin where it was).
                za = c['a']['edge']['through'][2] / MM_PER_UNIT
                zb = c['b']['edge']['through'][2] / MM_PER_UNIT
                ea = part_extents(oa.DesignSession)
                eb = part_extents(ob.DesignSession)
                if abs(za - ea[2]) < 1e-6:
                    na = -1
                elif abs(za - ea[5]) < 1e-6:
                    na = 1
                else:
                    raise RuntimeError('the insert edge is not on an end face')
                if abs(zb - eb[2]) < 1e-6:
                    nb = -1
                elif abs(zb - eb[5]) < 1e-6:
                    nb = 1
                else:
                    raise RuntimeError('the insert edge is not on an end face')
                fa = plane_face_at(body_of(oa.DesignSession, 'a mate face of a component'), na, za)
                fb = plane_face_at(body_of(ob.DesignSession, 'a mate face of a component'), nb, zb)
                ca = cylinder_face_of(body_of(oa.DesignSession, 'a mate face of a component'))
                cb = cylinder_face_of(body_of(ob.DesignSession, 'a mate face of a component'))
                add_c(asm, proxy(asm, oa, fa), proxy(asm, ob, fb), 1, off, False, 'InsertMate')
                add_c(asm, proxy(asm, oa, ca), proxy(asm, ob, cb), 2, 0.0, False, 'InsertAxis')
                pa = world_plane(oa, fa)
                pb = world_plane(ob, fb)
                expect(abs(dot3(sub3(pa[0], pb[0]), pb[1]) - off) < 1e-5, 'insert end gap is not %s mm' % c['offset'])
                xa = world_axis(oa, ca)
                xb = world_axis(ob, cb)
                cr = sub3(xa[0], xb[0])
                along = dot3(cr, xb[1])
                perp = math.sqrt(max(0.0, dot3(cr, cr) - along * along))
                expect(abs(abs(dot3(xa[1], xb[1])) - 1) < 1e-6 and perp < 1e-5, 'the pin and hole axes are not the same line')
            elif ct == 'tangent':
                ca = cylinder_face_of(body_of(oa.DesignSession, 'a mate face of a component'))
                fb = sel_face(ob, c['b'])
                type_ = 6 if c.get('solution') == 'outside' else 5
                add_c(asm, proxy(asm, oa, ca), proxy(asm, ob, fb), type_, 0.0, False, 'Tangent')
                xa = world_axis(oa, ca)
                pb = world_plane(ob, fb)
                sd2 = dot3(sub3(xa[0], pb[0]), pb[1])
                want2 = xa[2] if c.get('solution') == 'outside' else -xa[2]
                expect(abs(dot3(xa[1], pb[1])) < 1e-6, 'the pin axis is not parallel to the face')
                expect(abs(sd2 - want2) < 1e-5, 'the pin axis is %s mm from the face, not %s' % (rnd(sd2 * MM_PER_UNIT, 3), rnd(want2 * MM_PER_UNIT, 3)))
            else:
                raise RuntimeError('constraint ' + str(ct) + ' is not scripted')
            if has(c, 'name'):
                cons[str(c['name'])] = list(MADE_C['list'])
        elif has(op, 'suppress_constraint'):
            lst = cons.get(str(op['suppress_constraint']))
            if not lst:
                raise RuntimeError('there is no constraint named %s to suppress' % op['suppress_constraint'])
            asm.SuppressConstraints(new_collector(lst))
            for x in lst:
                expect(bool(x.IsSuppressed), 'constraint %s is not suppressed' % op['suppress_constraint'])
        elif has(op, 'reopen'):
            # save, close and open the assembly again: a part configuration or an edited source part reaches the geometry on the open
            save_doc(asm, state['id'], False)
            close_doc(asm)
            stage('reopen ' + str(state['id']))
            close_all_sessions()
            no_open_sessions('the assembly cannot be opened again')
            asm = open_doc(os.path.join(RUN['folder'], state['id'] + '.AD_ASM'))
            gf = asm.GeometryFactory
            state['asm'] = asm
            state['reopened'] = True
            occ = {}
            del state['tree'][:]
            cons = {}
            for k in range(len(top)):
                tp = top[k]
                tp['occ'] = asm.RootOccurrence.Occurrences.Item(k)
                occ[tp['name']] = tp['occ']
                if tp['config']:
                    expect(tp['occ'].Configuration.Name == tp['config'], 'part configuration %s did not survive the save' % tp['config'])
                add_tree(state, tp['occ'], tp['file'], tp['want'], tp['name'], tp['rs'], tp['occ'])
            if state['config_check']:
                cc = state['config_check']
                expect(int(asm.Configurations.Count) == cc['count'], 'the saved assembly has %s configurations, not %s' % (asm.Configurations.Count, cc['count']))
                expect(str(asm.ActiveConfiguration.Name) == cc['active'], 'the saved assembly opens with configuration %s, not %s' % (asm.ActiveConfiguration.Name, cc['active']))
                say('  configurations after the reopen: %s, active %s, second %s' % (asm.Configurations.Count, asm.ActiveConfiguration.Name, cc['alt']))
        elif has(op, 'source_edit'):
            # the source part (a part of its own, made in this run: a copy of the file would carry P01a's document id and Alibre would load P01a
            # instead) is edited, saved and closed, every session closed, and the assembly opened again: the component follows the file
            se = op['source_edit']
            copy_ = state['built'].get(sub_of.get(str(se['component'])))
            if not copy_:
                raise RuntimeError('source_edit names a component whose part was not built in this run')
            save_doc(asm, state['id'], False)
            close_doc(asm)
            close_all_sessions()
            no_open_sessions('the source part cannot be edited')
            stage('open the source part ' + ntpath.basename(copy_))
            ps = open_doc(copy_)
            try:
                xf = None
                for k in range(ps.Features.Count):
                    f = ps.Features.Item(k)
                    if str(f.Name).startswith('Extrude'):
                        xf = f
                if xf is None:
                    raise RuntimeError('the source part has no extrude to edit')
                ps.Parameters.OpenParameterTransaction()
                xf.DepthParameter.Value = mm(se['extrude_depth'])
                ps.Parameters.CloseParameterTransaction()
                ps.RegenerateDesign(True)
                ps.Save()
            finally:
                close_doc(ps)
            close_all_sessions()
            no_open_sessions('the assembly cannot be opened after the source edit')
            stage('reopen %s after the source edit' % state['id'])
            asm = open_doc(os.path.join(RUN['folder'], state['id'] + '.AD_ASM'))
            gf = asm.GeometryFactory
            state['asm'] = asm
            state['reopened'] = True
            occ = {}
            del state['tree'][:]
            cons = {}
            for k in range(len(top)):
                tp = top[k]
                tp['occ'] = asm.RootOccurrence.Occurrences.Item(k)
                occ[tp['name']] = tp['occ']
            # the edited component is now taller: its own extents show it (the exported STEP is checked as well); the others are where they were
            x = extents_of(occ[str(se['component'])])
            # the occurrence extents may not follow the edited file in the open session: log them, and let the exported STEP decide (step_check)
            say('  edited component extents read %s mm high; recipe %s' % (rnd(x[5] * MM_PER_UNIT, 4), se['extrude_depth']))
            for tp in top:
                add_tree(state, tp['occ'], tp['file'], tp['want'], tp['name'], tp['rs'], tp['occ'])
        elif has(op, 'configuration'):
            # a second assembly configuration, made and left inactive: the first (master) configuration is active again afterwards. A suppression asked
            # for in it is tried (set while it is active) and must not show in the master: Alibre keeps one IsSuppressed flag per occurrence (probed), so
            # a recipe that asks for it fails here by name instead of writing a file whose master configuration lost the component.
            cf = op['configuration']
            stage('assembly configuration ' + str(cf['name']))
            master_name = str(asm.ActiveConfiguration.Name)
            master = asm.ActiveConfiguration
            n0 = int(asm.Configurations.Count)
            alt = asm.Configurations.AddConfiguration(str(cf['name']), True)
            expect(int(asm.Configurations.Count) == n0 + 1, 'the assembly has %s configurations, not %d' % (asm.Configurations.Count, n0 + 1))
            found = False
            for k in range(asm.Configurations.Count):
                if str(asm.Configurations.Item(k).Name) == str(cf['name']):
                    found = True
            expect(found, 'the assembly has no configuration named ' + str(cf['name']))
            if has(cf, 'suppress'):
                asm.ActiveConfiguration = alt
                for sn in cf['suppress']:
                    occ[str(sn)].IsSuppressed = True
            asm.ActiveConfiguration = master
            expect(str(asm.ActiveConfiguration.Name) == master_name, 'the first configuration %s is not active again' % master_name)
            for k in occ:
                expect(not occ[k].IsSuppressed, 'component %s is suppressed in the first configuration too: Alibre keeps one suppression flag per component' % k)
            state['config_check'] = {'count': n0 + 1, 'active': master_name, 'alt': str(cf['name'])}
        elif has(op, 'step_check'):
            state['step_check'] = op['step_check']
        elif op.get('type') == 'app_specific' and op.get('op') == 'appearance':
            rgb = RGB[str(op['params']['color'])]
            o = occ[op['params']['target']['component']]
            o.Color = int(rgb)
            expect((o.Color & 0xFFFFFF) == rgb, 'component color did not stick')
            state['color'] = rgb
        else:
            raise RuntimeError('this assembly step is not scripted')
    state['occ'] = occ
    state['asm'] = asm if state['reopened'] else None


def build_assembly(d, asm, state):
    asm_ops(d['ops'], asm, state)
    if state['final']:
        asm_final(state)   # A11 and up only: their insert placement is the pose the answer key states; a constraint of A01 to A10 legitimately moves a part
    # a final solved-state record: every component's bounding box
    boxes = []
    for k in sorted(state['occ'].keys()):
        x = extents_of(state['occ'][k])
        boxes.append(k + '=' + ' '.join(num_text(v * MM_PER_UNIT) for v in x))
    state['placements'] = boxes


# ---------------------------------------------------------------------------------------------------------------- one design
FEATURES = {'sketch3d': True}


def needs_sketch3d(d):
    return 'sketch3d' in json.dumps(d.get('ops', []), separators=(',', ':'))


def box_of(pp):
    x = extents_of(pp)
    return [v * MM_PER_UNIT for v in x]


def build_one(d, built, over_budget):
    row = OrderedDict([('id', d['id']), ('status', 'ok'), ('error', ''), ('files', []), ('app', 'Alibre Design'), ('version', RUN['version']), ('builder', BUILDER_VERSION), ('seconds', 0)])
    if RUN['part']:
        row['part'] = RUN['part']
        row['parts'] = RUN['parts']
    if 'not_scripted' in d:
        row['status'] = 'not_scripted'
        row['error'] = d['not_scripted']
        say('recipe=%s not_scripted' % d['id'])
        return row
    if d['id'] in over_budget:
        row['status'] = 'failed'
        row['error'] = 'time budget: went over %d s in %s on this Alibre version; skipped (set FIXTURE_RETRY_OVER_BUDGET=1 to try again)' % (BUDGET_SECONDS, over_budget[d['id']])
        say('recipe=%s failed: %s' % (d['id'], row['error']))
        return row
    if needs_sketch3d(d) and not FEATURES['sketch3d']:
        row['status'] = 'failed'
        row['error'] = 'this Alibre edition has no 3D sketch (checked once before the first recipe); skipped'
        say('recipe=%s failed: %s' % (d['id'], row['error']))
        return row
    t0 = time.time()
    ses = None
    state = new_state(built, {}, [], [], d['id'])
    state['final'] = bool(re.match(r'^A(1[1-9]|2[0-6])[a-z]$', d['id']))
    bbox = None
    try:
        RUN['stage'] = ''
        say('recipe=%s step=build' % d['id'])
        budget_begin()
        is_asm = d['ops'][0]['type'] == 'assembly'
        ses = create_assembly(d['id']) if is_asm else create_part(d['id'])
        if is_asm:
            build_assembly(d, ses, state)
            if state['asm'] is not None:
                ses = state['asm']
        else:
            build_design(d, ses, state)
        if not is_asm:
            pp = phys(ses)
            vol = pp.Volume * MM_PER_UNIT ** 3
            bbox = box_of(pp)
            if state['exact_box']:
                bbox = [v * MM_PER_UNIT for v in exact_box(ses)]
            row['volume_mm3'] = rnd(vol, 3)
            row['bbox_mm'] = [rnd(v, 4) for v in bbox]
            ex = d.get('expect') or {}
            if ex.get('volume') is not None and not within(vol, ex['volume'], 1e-4):
                raise RuntimeError('volume %s does not match the expected %s' % (rnd(vol, 3), ex['volume']))
            if ex.get('bbox'):
                for k in range(6):
                    w = ex['bbox'][k // 3][k % 3]
                    if w is not None and abs(bbox[k] - w) > 0.01:
                        raise RuntimeError('bounding box %s does not match the expected bounding box' % ','.join(str(rnd(v, 3)) for v in bbox))
            if ex.get('size'):
                for k in range(3):
                    if abs((bbox[k + 3] - bbox[k]) - ex['size'][k]) > 0.01:
                        raise RuntimeError('size does not match the expected ' + 'x'.join(str(x) for x in ex['size']))
            if ex.get('selections'):
                # the picks the recipe records (by geometry) are the picks the script made: same feature, same kind, same order
                want = ex['selections']
                got = state['selections']
                if len(want) != len(got):
                    raise RuntimeError('the recipe records %d selections, the script made %d' % (len(want), len(got)))
                for k in range(len(want)):
                    if want[k]['feature'] != got[k]['feature'] or want[k]['kind'] != got[k]['kind'] or int(want[k]['step']) != int(got[k]['step']):
                        raise RuntimeError('selection %d is %s %s, the recipe records %s %s' % (k, got[k]['feature'], got[k]['kind'], want[k]['feature'], want[k]['kind']))
                    if got[k]['kind'] == 'fillet_edges' and len(want[k]['edges']) != len(got[k]['edges_read']):
                        raise RuntimeError('selection %s picked %d edges, the recipe records %d' % (got[k]['feature'], len(got[k]['edges_read']), len(want[k]['edges'])))
            if state['color'] is not None:
                fc = ses.Features.Item(0).FaceColor
                if (fc & 0xFFFFFF) != state['color'] or (ses.Color & 0xFFFFFF) != state['color']:
                    raise RuntimeError('the part color read back differs from the color set')
                row['color_rgb'] = '%06X' % state['color']
            if state['selections']:
                row['selections'] = list(state['selections'])
        else:
            row['placements'] = state['placements']
        budget_check('saving')
        ses.DesignProperties.Number = ''
        ses.DesignProperties.Description = ''
        if state['reopened']:
            ses.Save()
        else:
            ses.SaveAs(ref_of(System.Object, RUN['folder']), d['id'])
        stp = os.path.join(RUN['folder'], d['id'] + '.stp')
        ses.ExportAP214(os.path.join(RUN['folder'], d['id']))   # Alibre appends .stp
        if not os.path.exists(stp):
            raise RuntimeError('STEP export wrote no file')
        step = os.path.join(RUN['folder'], d['id'] + '.step')
        os.rename(stp, step)
        neutral_step_header(step, d['id'] + '.step')
        if not is_asm:
            row['step_bbox_mm'] = [rnd(v, 4) for v in check_step_size(step, bbox)]
        if is_asm and state['step_check']:
            check_step_content(step, state['step_check'])
        row['files'] = [f for f in sorted(os.listdir(RUN['folder'])) if os.path.isfile(os.path.join(RUN['folder'], f)) and (os.path.splitext(f)[0] == d['id'] or f.startswith(d['id'] + '.'))]
        row['files'] += [f for f in state['extra'] if f not in row['files']]
        saved = [f for f in os.listdir(RUN['folder']) if os.path.splitext(f)[0] == d['id'] and f.upper().startswith(d['id'].upper() + '.AD_')]
        if len(saved) == 1:
            built[d['id']] = os.path.join(RUN['folder'], saved[0])
    except OverBudget as e:
        row['status'] = 'failed'
        row['error'] = '%s; the recipe was stopped, skipped and logged, and the run went on' % e
        over_budget_write(d['id'])
    except Exception as e:
        row['status'] = 'failed'
        row['error'] = exc_text(e) + ' [' + ('HRESULT %s, ' % exc_hresult(e) if exc_hresult(e) else '') + 'last stage: ' + RUN['stage'] + ']'
    finally:
        budget_end()
        if ses is not None:
            try:
                ses.Close(False)
            except Exception:
                pass
        try:
            close_all_sessions()
        except Exception:
            pass
    # privacy: once the documents are closed, no kept file may carry the profile path, the user name or OneDrive, raw or compressed
    if row['status'] == 'ok':
        fps = [os.path.join(RUN['folder'], fn) for fn in row['files'] if os.path.exists(os.path.join(RUN['folder'], fn))]
        if fps:
            hits = scan_files(fps)[1]
            for fp, hit in zip(fps, hits):
                if hit:
                    row['status'] = 'failed'
                    row['error'] = 'privacy check: %s contains %s; its files were removed' % (os.path.basename(fp), hit)
                    break
    if row['status'] == 'failed':
        # a design that fails a check after saving leaves nothing behind (only the files this run wrote for this id)
        for f in os.listdir(RUN['folder']):
            if os.path.splitext(f)[0] == d['id']:
                purge(os.path.join(RUN['folder'], f))
        built.pop(d['id'], None)
        # and the subassembly / part files this design built itself (never the ones an earlier design built)
        for cn in state['created']:
            for f in os.listdir(RUN['folder']):
                if os.path.splitext(f)[0] == cn:
                    purge(os.path.join(RUN['folder'], f))
            built.pop(cn, None)
            FILE_DEPS.pop(cn, None)
    row['seconds'] = rnd(time.time() - t0, 1)
    say('recipe=%s %s%s' % (d['id'], row['status'], (': ' + row['error']) if row['error'] else ''))
    return row


# ---------------------------------------------------------------------------------------------------------------- the checks before recipe 1
NO_HOST = ('This script has to run inside Alibre Design.\n\nIn Alibre, open the Alibre Script window (Add-Ons > Alibre Script), open build_alibre.py there and click '
           'Run (or press Ctrl+R).\n\nNothing was built.')


def all_names(designs):
    names = set(d['id'].lower() for d in designs)
    for m in re.finditer(r'"(?:file|part_file)":"([^"]+)"', json.dumps(designs, separators=(',', ':'))):
        names.add(m.group(1).lower())
    return names


def connect():
    """The Alibre this script runs in: AlibreScript's own Global.Root (the running application, not a second engine)."""
    if RUN['root'] is None and globals().get('HOST_ROOT') is not None:   # HOST_ROOT: a test host's own engine (the real Script window needs none)
        RUN['root'] = globals()['HOST_ROOT']
    if RUN['root'] is None:
        try:
            clr.AddReference('AlibreX')
            import AlibreX
            AX['mod'] = AlibreX
            clr.AddReference('AlibreScriptAddOn')
            from AlibreScript.API import Global
            RUN['root'] = Global.Root
        except Exception:
            RUN['root'] = None
    elif AX['mod'] is None and HAVE_NET:
        clr.AddReference('AlibreX')
        import AlibreX
        AX['mod'] = AlibreX
    if RUN['root'] is None:
        raise Stop(NO_HOST)
    ss = root().Sessions
    RUN['baseline'] = set(str(ss.Item(i).Identifier) for i in range(ss.Count))


def alibre_version():
    v = env('FIXTURE_ALIBRE_VERSION')
    if v:
        return v
    try:
        p = System.Diagnostics.Process.GetCurrentProcess()
        if 'alibre' in str(p.ProcessName).lower():
            return text(p.MainModule.FileVersionInfo.FileVersion)
    except Exception:
        pass
    try:
        return text(root().Version)
    except Exception:
        return ''


def folder_ok():
    """The neutral output root can be created and written."""
    try:
        if not os.path.isdir(OUT_ROOT):
            os.makedirs(OUT_ROOT)
        probe = os.path.join(OUT_ROOT, 'write-check.tmp')
        write_bytes(probe, b'x')
        os.remove(probe)
        return ''
    except Exception as e:
        return exc_text(e)


def open_documents():
    """How many documents Alibre has open, or -1 when that cannot be read."""
    try:
        return int(root().Sessions.Count)
    except Exception:
        return -1


def check_preconditions(designs):
    """One check before recipe 1: a broken precondition stops here with one clear box, instead of the same failure on every recipe. Checked:
    Alibre's own Script window (an open document and the engine), the output folder, no open document of the person's with a recipe's name, a blank
    part with a sketch and an extrusion, a 3D sketch, a saved part with its STEP export, and a blank assembly."""
    why = scanner_ready()
    if not why:
        try:
            scan_files([])   # one real run of the scanner
        except Exception as e:
            why = exc_text(e)
    if why:
        n = open_documents()
        details = '\n\nDetails: %s\nBuilder %s, documents open: %s.' % (scrub(why), BUILDER_VERSION, n if n >= 0 else 'unknown')
        if n == 0:
            raise Stop('Alibre Script needs a part or assembly open to run.\n\nIn Alibre, open any part (or start a new one), then run build_alibre.py again.\n\nNothing was built.' + details)
        raise Stop('Alibre Script could not start the builder\'s file check on this Alibre version.\n\nPlease send us a screenshot of this box, with your Alibre version (Help > About).\n\nNothing was built.' + details)
    say(scanner_note())
    why = folder_ok()
    if why:
        raise Stop('The output folder %s cannot be written (%s).\n\nCheck that this folder exists and that your account may write to it, then run again.\n\nNothing was built.' % (OUT_ROOT, scrub(why)))
    names = all_names(designs)
    ss = root().Sessions
    clash = sorted(set(text(ss.Item(i).Name) for i in range(ss.Count) if str(ss.Item(i).Identifier) in RUN['baseline'] and text(ss.Item(i).Name).lower() in names))
    if clash:
        raise Stop('A document of yours is open with the name %s, which is also the name of a recipe.\n\nSave and close it, then run again.\n\nNothing was built.' % ', '.join(clash))
    test_dir = os.path.join(OUT_ROOT, 'check-' + time.strftime('%Y%m%d-%H%M%S'))
    try:
        os.makedirs(test_dir)
        ps = None
        try:
            ps = create_part('FixtureCheck')
        except Exception as e:
            raise Stop('Alibre could not create a blank part (%s).\n\nAlibre Design is not fully installed or licensed on this computer: repair or modify the installation (Windows Settings > Apps > Alibre Design > Modify), start Alibre once, then run again.\n\nNothing was built.' % scrub(exc_text(e)))
        try:
            sk = ps.Sketches.AddSketch(None, ps.DesignPlanes.Item('XY-Plane'), 'S1')
            sk.BeginChange()
            sk.Figures.AddRectangle(-1.0, -1.0, 1.0, 1.0)
            sk.EndChange()
            ps.Features.AddExtrudedBoss(sk, 1.0, en('ADPartFeatureEndCondition', 0), None, None, 0.0, en('ADDirectionType', 0), None, None, False, None, False, 'E1', 'D1', 'A1')
            if not phys(ps).Volume > 0:
                raise RuntimeError('the test part has no volume')
        except Exception as e:
            raise Stop('Alibre made a blank part but could not sketch and extrude in it (%s).\n\nYour Alibre Design edition or licence may not allow modelling through the API: check it under Help > About, then run again.\n\nNothing was built.' % scrub(exc_text(e)))
        try:
            s3 = ps.Sketches3D.Add3DSketch('S3')
            s3.BeginChange()
            s3.EndChange()
            FEATURES['sketch3d'] = True
        except Exception as e:
            FEATURES['sketch3d'] = False
            say('this Alibre edition has no 3D sketch (%s): the recipes that need one are skipped' % exc_text(e))
        try:
            ps.SaveAs(ref_of(System.Object, test_dir), 'FixtureCheck')
            ps.ExportAP214(os.path.join(test_dir, 'FixtureCheck'))
            if not os.path.exists(os.path.join(test_dir, 'FixtureCheck.AD_PRT')) or not os.path.exists(os.path.join(test_dir, 'FixtureCheck.stp')):
                raise RuntimeError('no file was written')
        except Exception as e:
            raise Stop('Alibre could not save a part or export a STEP file into %s (%s).\n\nCheck that this folder is writable and that your Alibre edition may export STEP, then run again.\n\nNothing was built.' % (OUT_ROOT, scrub(exc_text(e))))
        finally:
            try:
                ps.Close(False)
            except Exception:
                pass
            ps = None
        try:
            asm = create_assembly('FixtureCheckAsm')
            asm.Close(False)
        except Exception as e:
            raise Stop('Alibre could not create a blank assembly (%s).\n\nYour Alibre Design edition may not include assemblies: check it under Help > About, then run again.\n\nNothing was built.' % scrub(exc_text(e)))
    finally:
        try:
            close_all_sessions()
        except Exception:
            pass
        for f in (os.listdir(test_dir) if os.path.isdir(test_dir) else []):
            purge(os.path.join(test_dir, f))
        try:
            os.rmdir(test_dir)
        except Exception:
            pass


# ---------------------------------------------------------------------------------------------------------------- the run
def crash_sweep():
    """The run stopped early (an error or Ctrl+C): every file left in the run folder is checked, and no zip is made."""
    if RUN['swept'] or not RUN['folder'] or not os.path.isdir(RUN['folder']):
        return None
    RUN['swept'] = True
    try:
        r = sweep_folder(RUN['folder'], [])
    except Exception as e:
        return 'The run stopped before the end. The files left in the output folder could not be checked (%s): delete this folder, do not send it.' % scrub(exc_text(e))
    if r['stuck']:
        return 'Privacy: %d file(s) in the output folder hold a private path and could not be removed. Delete this folder, do not send it: %s' % (len(r['stuck']), scrub(RUN['folder']))
    return 'The run stopped before the end. Every file left in the output folder was checked (%d removed); no zip was made.' % len(r['removed'])


def crash_note():
    return ('\n\n' + RUN['crash_msg']) if RUN.get('crash_msg') else ''


def select_designs(designs):
    """(the designs to build, the part number or 0, the number of parts, the ids added from other parts)."""
    only = env('FIXTURE_ONLY').strip()
    count, _ = part_plan(designs)
    if only:
        by_id = dict((d['id'].lower(), d) for d in designs)
        chosen = []
        for n in re.split(r'[,; ]+', only):
            if not n:
                continue
            if n.lower() not in by_id:
                raise Stop('FIXTURE_ONLY names %s, which is not a recipe id of this script.' % n)
            chosen.append(by_id[n.lower()])
        todo, added = closure(designs, chosen)
        return todo, 0, count, added
    part = choose_part(count)
    if part:
        todo, added, _ = part_designs(designs, part)
        return todo, part, count, added
    return list(designs), 0, count, []


def new_run_folder(part, parts):
    out = env('FIXTURE_OUTPUT')
    if not out:
        out = os.path.join(OUT_ROOT, 'alibre-%s-%s%s' % (BUILDER_VERSION, time.strftime('%Y%m%d-%H%M%S'), ('-part%dof%d' % (part, parts)) if part else ''))
    why = private_path_reason(out)
    if why:
        raise Stop('Output folder refused: %s. Alibre writes the folder it saves to into every file, so the files would carry it.\n\nNothing was built.' % why)
    if os.path.exists(out):
        if os.listdir(out):
            raise Stop('Output folder is not empty: pick a new folder.\n\nNothing was built.')
    else:
        os.makedirs(out)
    return out


def run():
    init_privacy()
    designs = DESIGNS
    connect()
    RUN['version'] = alibre_version()
    check_preconditions(designs)
    todo, part, parts, added = select_designs(designs)
    RUN['part'] = part
    RUN['parts'] = parts
    RUN['folder'] = new_run_folder(part, parts)
    RUN['log'] = os.path.join(RUN['folder'], 'FixtureBuilder.log')
    try:   # an error or Ctrl+C from here on still sweeps the run folder (finally, below)
        sessions0 = root().Sessions.Count
        say('running inside Alibre (process %s); documents open before: %d (not touched)' % (os.getpid(), sessions0))
        if part:
            say('part %d of %d: %d recipes%s' % (part, parts, len(todo), ('; plus needed from other parts: ' + ', '.join(added)) if added else ''))
        over_budget = over_budget_load(RUN['version'])
        for rid, where in sorted(over_budget.items()):
            say('known over time budget (overbudget.txt): %s (in %s)' % (rid, where))
        results = []
        built = {}
        for d in todo:
            row = build_one(d, built, over_budget)
            if part and d['id'] in added:
                row['needed_by_part'] = True
            results.append(row)
        write_results(results)
        # Privacy sweep: every file in the run folder, listed by a row or not (a partial export, a temporary file, the log itself)
        sweep = sweep_folder(RUN['folder'], results)
        for x in sweep['removed']:
            say('privacy sweep: removed ' + x)
        write_results(results)
        say('done: %d ok, %d failed, %d not scripted; documents open before/after: %d/%d' % (count_status(results, 'ok'), count_status(results, 'failed'), count_status(results, 'not_scripted'), sessions0, root().Sessions.Count))
        # and once more after the last log line, so the log and results.json are checked as they will be zipped
        last = sweep_folder(RUN['folder'], results)
        if last['removed']:
            write_results(results)
        RUN['swept'] = True
        stuck = list(sweep['stuck']) + [x for x in last['stuck'] if x not in sweep['stuck']]
        if stuck:
            text = finish_text(results, '', False, RUN['folder'], part, parts, True, stuck)
            box(scrub(text), kind='warn')
            return 1
        zpath = None
        try:
            zpath = make_zip(RUN['folder'])
        except Exception as e:
            say('the zip could not be made: ' + exc_text(e))
        if zpath:
            attach, on_desktop = desktop_copy(zpath)
            if part:
                mark_part_done(part, parts)
            text = finish_text(results, attach, on_desktop, RUN['folder'], part, parts)
            show_in_explorer(attach)
            box(text, kind='final')   # the real path of the file to attach is in this box only
        else:
            box(scrub(finish_text(results, '', False, RUN['folder'], part, parts, False)), kind='warn')
        return 0
    finally:
        msg = crash_sweep()
        if msg:
            RUN['crash_msg'] = msg
            print(msg)
            try:
                append_text_utf8(RUN['log'], msg + '\r\n')
            except Exception:
                pass


def main():
    try:
        return run()
    except Stop as e:
        box(text(e) + crash_note(), kind='warn')
        return 1
    except BaseException as e:   # an uncaught error: printed and logged scrubbed, never as a raw traceback (it names the script's own folder)
        msg = scrub(u'The Alibre Fixture Builder stopped: %s' % exc_text(e))
        try:
            if RUN['log']:
                append_text_utf8(RUN['log'], msg + '\r\n')
        except Exception:
            pass
        box(msg + '\n\nNo zip was made. Nothing was sent.' + crash_note(), kind='warn')
        return 1


# ---------------------------------------------------------------------------------------------------------------- the privacy self-test
def privacy_selftest():
    """The privacy guard on planted files, without Alibre's engine: every case prints PASS or FAIL (FIXTURE_SELFTEST=1)."""
    import zlib
    init_privacy(('D:\\Docs',))
    res = {'pass': 0, 'fail': 0}

    def check(what, cond):
        res['pass' if cond else 'fail'] += 1
        print(('PASS ' if cond else 'FAIL ') + what)
    prof = env('USERPROFILE').rstrip('\\') or 'C:\\Users\\selftestuser'
    user = PRIV['user']
    check('refuses a folder in the profile', private_path_reason(ntpath.join(prof, 'Documents\\x')) != '')
    check("refuses any user's folder, 8.3 name", private_path_reason('C:\\Users\\JOSEPE~1\\x') != '')
    check('refuses OneDrive', private_path_reason(OUT_ROOT + '\\OneDrive - Org\\x') != '')
    check('refuses a custom folder outside FixtureOut', private_path_reason('D:\\Fixtures\\Acme Corp\\x') != '')
    check('allows Public', private_path_reason(OUT_ROOT + '\\x') == '')
    check('scrubs the profile at a sentence end', scrub('saved to ' + prof + '.') == 'saved to <private path>')
    check("scrubs any user's 8.3 folder", scrub('at C:\\Users\\JOSEPE~1\\AppData\\x') == 'at <private path>')
    check('scrubs the JSON-escaped profile', scrub('"' + prof.replace('\\', '\\\\') + '\\\\x"') == '"<private path>"')
    check("scrubs a user's folder to the end of the path (spaces, company folders)", scrub('C:\\Users\\John Smith\\Dropbox (Acme Corp)\\x') == '<private path>')
    check('scrubs a user folder that only starts like an exempt one', scrub('C:\\Users\\All Bob\\x') == '<private path>')
    check('scrubs a network share and the user folder on it', not re.search('PC01|bob', scrub('\\\\PC01\\C$\\Users\\bob\\x')))
    check('scrubs a network path to its end (a last segment with a space)', scrub('at \\\\fs01\\home$\\bob\\My Part.x') == 'at <network path>')
    check('scrubs a user path whose last segment has a space', scrub('C:\\Users\\bob\\Dropbox (Acme Corp). next') == '<private path>')
    check('scrubs a relocated OneDrive folder', scrub('saved D:\\OneDrive - Acme\\x') == 'saved <private path>')
    comp = env('COMPUTERNAME')
    if priv_word_ok(comp):
        check('scrubs the computer name', scrub('host ' + comp + ' ok') == 'host <name> ok')
    check('scrubs a redirected Documents folder', scrub('saved D:\\Docs\\x.AD_PRT') == 'saved <private path>')
    check('keeps Public', scrub('C:\\Users\\Public\\FixtureOut\\a') == 'C:\\Users\\Public\\FixtureOut\\a')
    check('keeps Default and All Users in text', scrub('C:\\Users\\Default\\x') == 'C:\\Users\\Default\\x' and scrub('C:\\Users\\All Users\\x') == 'C:\\Users\\All Users\\x')
    if PRIV['user_ok']:
        check('refuses the user name inside a component', private_path_reason(OUT_ROOT + '\\' + user + '-work\\x') != '')
        check('scrubs the user name inside a component', scrub('D:\\' + user + '-work\\a') == 'D:\\<name>-work\\a')
    else:
        print('SKIP user-name cases: the user name is short or a common word, so it is not matched as a word')
    d = os.path.join(OUT_ROOT, 'privacy-selftest-' + time.strftime('%Y%m%d-%H%M%S'))
    os.makedirs(d)

    def plant(n, text):   # a text file, UTF-8
        write_bytes(os.path.join(d, n), text.encode('utf-8'))

    def plant_bin(n, data):   # a binary file: data is built from bytes only (IronPython keeps text and bytes apart)
        write_bytes(os.path.join(d, n), data)
    plant('leftover.tmp', 'partial export ' + prof.replace('\\', '/') + '/x')
    plant('short83.bin', 'C:\\Users\\JOSEPE~1\\x')
    if PRIV['user_ok']:
        plant('component.bin', 'D:/' + user + '-work/x')
    plant('notes.txt', 'saved to ' + prof + '.')
    plant('clean.bin', 'C:/Users/Public/FixtureOut/a')
    plant('redirected.bin', 'saved to D:/Docs/x.AD_PRT')
    if priv_word_ok(comp):
        plant('host.bin', '\\\\' + comp + '\\share\\x')
    if PRIV['words']:
        plant('named-' + PRIV['words'][0] + '.bin', 'nothing private inside')
    w4 = [w for w in PRIV['words'] if len(w) >= 4]
    w4 = w4[0] if w4 else None
    if w4:
        plant('word-line.txt', 'abc\r\n' + w4 + '\r\nxyz')
        plant('word-tab.bin', 'k\t' + w4 + '\tv')
        plant('word-quoted.json', '["' + w4 + '"]')
        plant_bin('word-lenbyte.bin', bytes(bytearray([0x41, len(w4)])) + w4.encode('ascii') + bytes(bytearray([0x00, 0x42])))
        plant_bin('word-start16.bin', (w4 + ' x').encode('utf-16-le'))
    plant_bin('utf16be.bin', bytes(bytearray([3])) + ('Q' + prof + '\\x').encode('utf-16-be'))
    cy = u''.join(unichr(c) if sys.version_info[0] < 3 else chr(c) for c in (0x41F, 0x451, 0x442, 0x440))   # a Cyrillic user name, built from code points (the script itself stays ASCII)
    plant_bin('cyrillic-utf8.bin', (u'C:/Users/' + cy + u'/Documents/x').encode('utf-8'))
    plant_bin('cyrillic-utf16odd.bin', bytes(bytearray([5])) + (u'D:\\Users\\' + cy + u'\\x').encode('utf-16-le'))
    co = zlib.compressobj(9, zlib.DEFLATED, -15)
    plant_bin('too-large.bin', co.compress(b'\0' * (9 * 1024 * 1024)) + co.flush())   # inflates past the scan cap: a cap is a hit
    plant_bin('broken.AD_PRT', bytes(bytearray([0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1])) + bytes(bytearray(600)))   # a compound file that cannot be read whole
    plant('header.step', "ISO-10303-21;\r\nHEADER;\r\nFILE_NAME(\r\n/* name */ 'D:\\\\Acme\\\\x.step',\r\n/* time_stamp */ '2026-11-25T10:00:00',\r\n/* author */ ('J. Doe'),\r\n/* organization */ ('Acme'),\r\n/* preprocessor_version */ 'x',\r\n'y','');\r\nENDSEC;\r\n")
    neutral_step_header(os.path.join(d, 'header.step'), 'header.step')
    plant('exempt.bin', 'C:/Users/Default/AppData; \\\\Users\\\\All Users\\\\x; /Users/Shared/y')
    plant_bin('utf16odd.bin', bytes(bytearray([7])) + ('Q' + prof + '\\x').encode('utf-16-le'))   # UTF-16 text at an odd byte offset
    co = zlib.compressobj(9, zlib.DEFLATED, -15)
    plant_bin('deflated16odd.bin', bytes(bytearray([1, 2, 3])) + co.compress(bytes(bytearray([0])) + ('Q' + prof + '\\x').encode('utf-16-le')) + co.flush())   # the same, odd-aligned inside a raw deflate stream
    plant('readonly.bin', prof + '\\x')
    os.chmod(os.path.join(d, 'readonly.bin'), 0o444)
    plant('locked.bin', prof + '\\x')
    lockpath = os.path.join(d, 'locked.bin')   # an antivirus-style lock: no one may read it (only delete it)
    hold = System.IO.FileStream(lockpath, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite, System.IO.FileShare.Delete) if HAVE_NET else open(lockpath, 'r+b')
    rows = [{'id': 'short83', 'status': 'ok', 'error': '', 'files': ['short83.bin']}]
    sr = sweep_folder(d, rows)
    hold.Dispose() if HAVE_NET else hold.close()
    left = os.listdir(d)
    check('removes an unlisted leftover file', 'leftover.tmp' not in left)
    check("removes a file naming a user's 8.3 folder and fails its row", 'short83.bin' not in left and rows[0]['status'] == 'failed')
    if PRIV['user_ok']:
        check('removes a file with the user name inside a path component', 'component.bin' not in left)
    check('scrubs a text file and keeps it', 'notes.txt' in left and read_text_utf8(os.path.join(d, 'notes.txt')) == 'saved to <private path>')
    check('keeps a clean file', 'clean.bin' in left)
    check('removes a file with a redirected Documents path', 'redirected.bin' not in left)
    if priv_word_ok(comp):
        check('removes a file with the computer name', 'host.bin' not in left)
    if PRIV['words']:
        check('removes a file whose name holds a private word', not [x for x in left if x.startswith('named-')])
    check('removes UTF-16BE text at an odd offset', 'utf16be.bin' not in left)
    if w4:
        check('scrubs and keeps a text file with a private word alone on a line', 'word-line.txt' in left and read_text_utf8(os.path.join(d, 'word-line.txt')) == 'abc\r\n<name>\r\nxyz')
        check('removes a file with a private word after a tab', 'word-tab.bin' not in left)
        check('scrubs a private word inside a JSON string', read_text_utf8(os.path.join(d, 'word-quoted.json')) == '["<name>"]')
        check('removes a file with a private word after a length byte', 'word-lenbyte.bin' not in left)
        check('removes a file starting with a private word in UTF-16', 'word-start16.bin' not in left)
    else:
        print('SKIP 4+ character word cases: no private word of four or more characters here')
    check("removes another user's non-Latin folder in UTF-8", 'cyrillic-utf8.bin' not in left)
    check("removes another user's non-Latin folder in UTF-16 at an odd offset", 'cyrillic-utf16odd.bin' not in left)
    check('removes a file whose compressed stream is too large to check (a cap is a hit)', 'too-large.bin' not in left)
    check('removes a compound file that cannot be read whole', 'broken.AD_PRT' not in left)
    hs = read_bytes(os.path.join(d, 'header.step')).decode('latin-1')
    check('rewrites the STEP FILE_NAME to the bare name, author and organization empty', "/* name */ 'header.step'," in hs and not re.search('Acme|Doe', hs) and '2026-11-25T10:00:00' in hs)
    check('keeps Default, All Users and Shared folders', 'exempt.bin' in left)
    check('removes UTF-16 text at an odd byte offset', 'utf16odd.bin' not in left)
    check('removes odd-aligned UTF-16 inside a deflate stream', 'deflated16odd.bin' not in left)
    check('removes a read-only file', 'readonly.bin' not in left)
    check('removes a file it cannot read (a scan error fails closed)', 'locked.bin' not in left)
    check('leaves nothing it could not remove', not sr['stuck'])
    for f in os.listdir(d):
        purge(os.path.join(d, f))
    try:
        os.rmdir(d)
    except Exception:
        pass
    print('%d passed, %d failed' % (res['pass'], res['fail']))
    try:
        raise RuntimeError('self-test of the console error path, from ' + prof + '\\Documents\\x.AD_PRT')
    except RuntimeError as e:
        print(scrub('The Alibre Fixture Builder stopped: %s' % e))
    return 0 if not res['fail'] else 1


if env('FIXTURE_IMPORT_ONLY') != '1':
    if env('FIXTURE_SELFTEST') == '1':
        privacy_selftest()
    else:
        main()
