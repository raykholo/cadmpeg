# Alibre Design Fixture Builder runtime (PowerShell 5.1). Hosts Alibre's own API engine inside THIS process
# (AlibreX.AutomationHook), so it never attaches to, or disturbs, an Alibre window you have open.
# Everything below the DESIGNS line is fixed code; the designs are data.
# -OutputFolder: where the files go (must not exist or be empty). Without it, a new run folder under C:\Users\Public\FixtureOut.
#   Alibre writes the folder it saves to into every file it saves, so a folder inside your user profile, with your user name
#   in it, or under OneDrive is refused, and every file kept is scanned for those paths.
# -Only: comma-separated recipe ids (A12a,A15b); only those are built, plus the designs they place. Without it, every design.
param([string]$OutputFolder = '', [string]$Only = '', [switch]$PrivacySelfTest)
$ErrorActionPreference = 'Stop'
# Privacy: Alibre stores the full path of the folder a document is saved to inside the document (VERSION, CONSTITUENTS,
# PROP_DATA and STEP_DATA streams), so nothing the run keeps may name the person running it. Everything printed or logged goes
# through Scrub, an uncaught error is printed scrubbed (volunteers screenshot the console), the output folder may not be a
# user's folder, every saved file is scanned, and at the end every file in the run folder is swept again.
# Text files are UTF-8 without a byte-order mark (Windows PowerShell 5.1's Set-Content with UTF8 writes one, and JSON readers refuse it).
$Utf8 = New-Object Text.UTF8Encoding $false
$Log = $null
# Private words (user name, profile folder name, computer name, domain, logon server) are matched as words only when long enough
# and not a common word (a user named "admin" or a computer named "pc" would match everywhere).
$PrivCommon = @('admin', 'administrator', 'user', 'users', 'owner', 'public', 'shared', 'guest', 'test', 'home', 'default', 'work', 'data', 'temp', 'office',
    'design', 'alibre', 'fixture', 'builder', 'step', 'part', 'workgroup', 'desktop', 'laptop', 'computer', 'server', 'domain', 'local', 'windows')
function PrivWordOk([string]$w) { return ($w.Length -ge 3 -and $PrivCommon -notcontains $w.ToLowerInvariant()) }
$PrivUser = [string]$env:USERNAME
$PrivUserOk = PrivWordOk $PrivUser
$PrivWords = @()
$profLeaf = if ($env:USERPROFILE) { Split-Path -Leaf (([string]$env:USERPROFILE).TrimEnd('\')) } else { '' }
foreach ($w in @($PrivUser, $profLeaf, $env:COMPUTERNAME, $env:USERDOMAIN, ([string]$env:LOGONSERVER).TrimStart('\'))) {
    $w = [string]$w; if ((PrivWordOk $w) -and -not ($PrivWords | Where-Object { $_ -ieq $w })) { $PrivWords += $w }
}
# Private folders: the profile, Documents and Desktop (often redirected: \\fs01\home$\bob\Documents, D:\Docs) and every OneDrive
$PrivRoots = @()
foreach ($r in @($env:USERPROFILE, $env:OneDrive, $env:OneDriveCommercial, $env:OneDriveConsumer, [Environment]::GetFolderPath('MyDocuments'), [Environment]::GetFolderPath('Desktop'))) {
    $r = ([string]$r).TrimEnd('\'); if ($r.Length -gt 3 -and -not ($PrivRoots | Where-Object { $_ -ieq $r })) { $PrivRoots += $r }
}
$PrivRoots = @($PrivRoots | Sort-Object Length -Descending)
# A private path is replaced whole, to the end of the path (a quote, a bracket, a bar or the line end): the folders after a
# user's folder can name a person or a company too (C:\Users\John Smith\Dropbox (Acme Corp)\x).
$PathTail = '[^\r\n"''<>|]*'
$UsersDirPattern = '(?i)(?:\b[a-z]:)?(?:\\\\|\\|/)+users(?:\\\\|\\|/)+(?!(?:public|shared|default|default user|all users)(?:\\\\|\\|/|[\r\n"''<>|]|$))' + $PathTail
$OneDrivePattern = '(?i)(?:\b[a-z]:|(?<![\w%])[\\/])[^\r\n"''<>|]*?onedrive' + $PathTail
$UncPattern = '(?<![:\\/\w])(?:\\\\\\\\|\\\\|//)[^\\/\s"''<>|%]+(?:\\\\|\\|/)[^\\/\s"''<>|]+' + $PathTail
function Scrub([string]$t) {   # private folders and any user's folder (whole path), network shares, OneDrive, and the private words
    if (-not $t) { return $t }
    foreach ($r in $PrivRoots) { foreach ($form in @($r, $r.Replace('\', '\\'), $r.Replace('\', '/'))) { $t = [regex]::Replace($t, [regex]::Escape($form) + $PathTail, '<private path>', 'IgnoreCase') } }
    $t = [regex]::Replace($t, $UncPattern, '<network path>')
    $t = [regex]::Replace($t, $UsersDirPattern, '<private path>')
    $t = [regex]::Replace($t, $OneDrivePattern, '<private path>')
    $t = [regex]::Replace($t, '(?i)onedrive', 'cloud drive')
    foreach ($w in $PrivWords) { $t = [regex]::Replace($t, '(?i)(?<![a-z0-9])' + [regex]::Escape($w) + '(?![a-z0-9])', '<name>') }
    return $t
}
$script:RunFolder = $null; $script:Swept = $false
function CrashSweep() {   # the run stopped early (an error or Ctrl+C): every file left in the run folder is checked, and no zip is made
    if ($script:Swept -or -not $script:RunFolder -or -not (Test-Path -LiteralPath $script:RunFolder)) { return }
    $script:Swept = $true
    $r = SweepFolder $script:RunFolder @()
    if ($r.stuck.Count) { Write-Host ('Privacy: ' + $r.stuck.Count + ' file(s) in the output folder hold a private path and could not be removed. Delete this folder, do not send it: ' + (Scrub $script:RunFolder)) -ForegroundColor Red }
    else { Write-Host ('The run stopped before the end. Every file left in the output folder was checked (' + $r.removed.Count + ' removed); no zip was made.') -ForegroundColor Yellow }
}
trap {   # an uncaught error: printed and logged scrubbed, never as PowerShell's own (unscrubbed) error record
    $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
    $msg = Scrub ('The Alibre Fixture Builder stopped: ' + $e.Message + ' (script line ' + $_.InvocationInfo.ScriptLineNumber + ')')
    if ($Log) { try { [IO.File]::AppendAllText($Log, $msg + "`r`n", $Utf8) } catch { } }
    Write-Host $msg -ForegroundColor Red
    CrashSweep
    exit 1
}
Add-Type -TypeDefinition @'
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
  static byte[] Inflate(byte[] d, int start) {
    var outp = new MemoryStream(); var buf = new byte[4096];
    try { using (var z = new DeflateStream(new MemoryStream(d, start, d.Length - start, false), CompressionMode.Decompress)) {
      int n; while ((n = z.Read(buf, 0, buf.Length)) > 0) { outp.Write(buf, 0, n); if (outp.Length > (8 << 20)) { capped = true; break; } } } }
    catch { }
    return outp.Length >= 4 ? outp.ToArray() : null;
  }
  // Every zlib header (CMF/FLG check) and every raw deflate start whose first block type is valid.
  static bool capped, broken;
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
}
'@
[FixturePrivacy]::SetNeedles([string[]]$PrivRoots, [string[]]$PrivWords)
function PrivatePathReason($p) {   # why a folder may not hold the output, or '' when it may
    $full = [IO.Path]::GetFullPath($p).TrimEnd('\')
    $prof = ([string]$env:USERPROFILE).TrimEnd('\')
    if ($prof -and ($full -ieq $prof -or $full.StartsWith($prof + '\', [StringComparison]::OrdinalIgnoreCase))) { return 'it is inside your user profile' }
    if ($full -match '(?i)^(?:[a-z]:|\\\\[^\\]+\\[^\\]+)\\users\\([^\\]+)' -and $Matches[1] -notmatch '^(?i)(public|shared|default|default user|all users)$') { return "it is inside a user's folder (C:\Users\<name>)" }
    if ($full -match '(?i)onedrive') { return 'it is in a OneDrive folder' }
    # Alibre writes the output folder into every file, so only the neutral folder may hold it (a custom folder can name a company,
    # a drive label or a share)
    $root = (Join-Path $(if ($env:PUBLIC) { $env:PUBLIC } else { 'C:\Users\Public' }) 'FixtureOut').TrimEnd('\')
    if (-not $full.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { return ('it is not inside ' + $root + ' (Alibre writes the output folder into every file it saves)') }
    if ($PrivUserOk) {
        foreach ($seg in ($full -split '\\')) { if ($seg -match ('(?i)(?<![a-z0-9])' + [regex]::Escape($PrivUser) + '(?![a-z0-9])')) { return 'it contains your user name' } }
    }
    return ''
}
function NeutralStepHeader($path, $name) {   # FILE_NAME: the bare file name, author and organization empty (the timestamp stays)
    $l1 = [Text.Encoding]::GetEncoding(28591)
    $t = [IO.File]::ReadAllText($path, $l1)
    $c = '(/\*[^*]*\*/\s*)?'; $q = "'(?:[^']|'')*'"; $lst = "\((?:[^()']|" + $q + ")*\)"
    $rx = New-Object Text.RegularExpressions.Regex ('FILE_NAME\(\s*' + $c + $q + '\s*,\s*' + $c + '(' + $q + ')\s*,\s*' + $c + $lst + '\s*,\s*' + $c + $lst)
    $m = $rx.Match($t)
    if (-not $m.Success) { throw ('the STEP header of ' + $name + ' has no FILE_NAME the builder can rewrite') }
    $g = $m.Groups
    $new = 'FILE_NAME(' + $g[1].Value + "'" + $name + "'," + "`r`n" + $g[2].Value + $g[3].Value + ",`r`n" + $g[4].Value + "('')," + "`r`n" + $g[5].Value + "('')"
    [IO.File]::WriteAllText($path, $t.Substring(0, $m.Index) + $new + $t.Substring($m.Index + $m.Length), $l1)
}
function Purge($path) {   # a file that may carry a private path never stays readable: delete it (retried, read-only cleared), else empty it
    for ($i = 0; $i -lt 3; $i++) {
        if (-not (Test-Path -LiteralPath $path)) { return $true }
        try { [IO.File]::SetAttributes($path, [IO.FileAttributes]::Normal) } catch { }
        try { [IO.File]::Delete($path); return $true } catch { Start-Sleep -Milliseconds 300 }
    }
    if (-not (Test-Path -LiteralPath $path)) { return $true }
    try { $fs = New-Object IO.FileStream($path, [IO.FileMode]::Open, [IO.FileAccess]::Write, ([IO.FileShare]::ReadWrite -bor [IO.FileShare]::Delete)); $fs.SetLength(0); $fs.Dispose(); return $true } catch { }
    return $false
}
function ScanHit($path) {   # what private path a file holds, '' when clean; a file that cannot be read counts as a hit (fail closed)
    try { $h = [FixturePrivacy]::Scan($path); if ($h) { return $h } else { return '' } }
    catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; return ('something that could not be read (' + $e.GetType().Name + ')') }
}
function SweepFolder($folder, $rows) {   # every file of the run folder, listed by a row or not: text scrubbed, then every file byte-scanned
    $res = @{ removed = New-Object System.Collections.ArrayList; stuck = New-Object System.Collections.ArrayList }
    $rootLen = (Resolve-Path -LiteralPath $folder).Path.TrimEnd('\').Length
    foreach ($f in @(Get-ChildItem -LiteralPath $folder -File -Recurse -Force)) {
        if ($f.Extension -match '^\.(log|json|txt|csv|xml)$') {
            try { $tx = [IO.File]::ReadAllText($f.FullName, $Utf8); $sx = Scrub $tx; if ($sx -ne $tx) { [IO.File]::WriteAllText($f.FullName, $sx, $Utf8) } } catch { }
        }
        $hit = [FixturePrivacy]::CheckName($f.FullName.Substring($rootLen))
        if (-not $hit) { $hit = ScanHit $f.FullName }
        if (-not $hit) { continue }
        $base = [IO.Path]::GetFileNameWithoutExtension($f.Name)
        foreach ($r in @($rows | Where-Object { $_.status -eq 'ok' -and ($_.id -eq $base -or @($_.files) -contains $f.Name) })) {
            $r.status = 'failed'; $r.error = ('privacy sweep: ' + $f.Name + ' contains ' + $hit + '; it was removed')
        }
        if (Purge $f.FullName) { [void]$res.removed.Add($f.Name + ' (' + $hit + ')') } else { [void]$res.stuck.Add($f.Name) }
    }
    return $res
}
if ($PrivacySelfTest) {   # the privacy guard on planted files, without Alibre: every case prints PASS or FAIL
    $script:pass = 0; $script:fail = 0
    function Check($what, $cond) { if ($cond) { $script:pass++; Write-Host ('PASS ' + $what) } else { $script:fail++; Write-Host ('FAIL ' + $what) } }
    $prof = ([string]$env:USERPROFILE).TrimEnd('\')
    Check 'refuses a folder in the profile' ((PrivatePathReason (Join-Path $prof 'Documents\x')) -ne '')
    Check "refuses any user's folder, 8.3 name" ((PrivatePathReason 'C:\Users\JOSEPE~1\x') -ne '')
    Check 'refuses OneDrive' ((PrivatePathReason 'C:\Users\Public\FixtureOut\OneDrive - Org\x') -ne '')
    Check 'refuses a custom folder outside FixtureOut' ((PrivatePathReason 'D:\Fixtures\Acme Corp\x') -ne '')
    Check 'allows Public' ((PrivatePathReason 'C:\Users\Public\FixtureOut\x') -eq '')
    Check 'scrubs the profile at a sentence end' ((Scrub ('saved to ' + $prof + '.')) -ceq 'saved to <private path>')
    Check "scrubs any user's 8.3 folder" ((Scrub 'at C:\Users\JOSEPE~1\AppData\x') -ceq 'at <private path>')
    Check 'scrubs the JSON-escaped profile' ((Scrub ('"' + $prof.Replace('\', '\\') + '\\x"')) -ceq '"<private path>"')
    Check "scrubs a user's folder to the end of the path (spaces, company folders)" ((Scrub 'C:\Users\John Smith\Dropbox (Acme Corp)\x') -ceq '<private path>')
    Check "scrubs a user folder that only starts like an exempt one" ((Scrub 'C:\Users\All Bob\x') -ceq '<private path>')
    Check 'scrubs a network share and the user folder on it' ((Scrub '\\PC01\C$\Users\bob\x') -notmatch 'PC01|bob')
    Check 'scrubs a network path to its end (a last segment with a space)' ((Scrub 'at \\fs01\home$\bob\My Part.x') -ceq 'at <network path>')
    Check 'scrubs a user path whose last segment has a space' ((Scrub 'C:\Users\bob\Dropbox (Acme Corp). next') -ceq '<private path>')
    Check 'scrubs a relocated OneDrive folder' ((Scrub 'saved D:\OneDrive - Acme\x') -ceq 'saved <private path>')
    if (PrivWordOk $env:COMPUTERNAME) { Check 'scrubs the computer name' ((Scrub ('host ' + $env:COMPUTERNAME + ' ok')) -ceq 'host <name> ok') }
    $savedRoots = $PrivRoots; $PrivRoots = @('D:\Docs') + $PrivRoots; [FixturePrivacy]::SetNeedles([string[]]$PrivRoots, [string[]]$PrivWords)   # a redirected Documents folder
    Check 'scrubs a redirected Documents folder' ((Scrub 'saved D:\Docs\x.AD_PRT') -ceq 'saved <private path>')
    Check 'keeps Public' ((Scrub 'C:\Users\Public\FixtureOut\a') -ceq 'C:\Users\Public\FixtureOut\a')
    Check 'keeps Default and All Users in text' (((Scrub 'C:\Users\Default\x') -ceq 'C:\Users\Default\x') -and ((Scrub 'C:\Users\All Users\x') -ceq 'C:\Users\All Users\x'))
    if ($PrivUserOk) {
        Check 'refuses the user name inside a component' ((PrivatePathReason ('C:\Users\Public\FixtureOut\' + $PrivUser + '-work\x')) -ne '')
        Check 'scrubs the user name inside a component' ((Scrub ('D:\' + $PrivUser + '-work\a')) -ceq 'D:\<name>-work\a')
    } else { Write-Host 'SKIP user-name cases: the user name is short or a common word, so it is not matched as a word' }
    $dir = Join-Path $(if ($env:PUBLIC) { $env:PUBLIC } else { 'C:\Users\Public' }) ('FixtureOut\privacy-selftest-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
    New-Item -ItemType Directory -Path $dir | Out-Null
    function Plant($n, $t) { [IO.File]::WriteAllText((Join-Path $dir $n), $t, $Utf8) }
    Plant 'leftover.tmp' ('partial export ' + $prof.Replace('\', '/') + '/x')
    Plant 'short83.bin' 'C:\Users\JOSEPE~1\x'
    if ($PrivUserOk) { Plant 'component.bin' ('D:/' + $PrivUser + '-work/x') }
    Plant 'notes.txt' ('saved to ' + $prof + '.')
    Plant 'clean.bin' 'C:/Users/Public/FixtureOut/a'
    Plant 'redirected.bin' 'saved to D:/Docs/x.AD_PRT'
    if (PrivWordOk $env:COMPUTERNAME) { Plant 'host.bin' ('\\' + $env:COMPUTERNAME + '\share\x') }
    if ($PrivWords.Count) { Plant ('named-' + $PrivWords[0] + '.bin') 'nothing private inside' }
    $w4 = @($PrivWords | Where-Object { $_.Length -ge 4 }) | Select-Object -First 1
    if ($w4) {
        Plant 'word-line.txt' ("abc`r`n" + $w4 + "`r`nxyz")
        Plant 'word-tab.bin' ("k`t" + $w4 + "`tv")
        Plant 'word-quoted.json' ('["' + $w4 + '"]')
        [IO.File]::WriteAllBytes((Join-Path $dir 'word-lenbyte.bin'), [byte[]](@(0x41, [byte]$w4.Length) + [Text.Encoding]::ASCII.GetBytes($w4) + @(0x00, 0x42)))
        [IO.File]::WriteAllBytes((Join-Path $dir 'word-start16.bin'), [Text.Encoding]::Unicode.GetBytes($w4 + ' x'))
    }
    [IO.File]::WriteAllBytes((Join-Path $dir 'utf16be.bin'), [byte[]](@(3) + [Text.Encoding]::BigEndianUnicode.GetBytes('Q' + $prof + '\x')))
    $cy = -join [char[]](0x41F, 0x451, 0x442, 0x440)   # a Cyrillic user name, built from code points (the script itself stays ASCII)
    Plant 'cyrillic-utf8.bin' ('C:/Users/' + $cy + '/Documents/x')   # another user's non-Latin folder, UTF-8
    [IO.File]::WriteAllBytes((Join-Path $dir 'cyrillic-utf16odd.bin'), [byte[]](@(5) + [Text.Encoding]::Unicode.GetBytes('D:\Users\' + $cy + '\x')))
    $ms = New-Object IO.MemoryStream; $zs = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Compress, $true); $zb = New-Object byte[] (9MB); $zs.Write($zb, 0, $zb.Length); $zs.Dispose()
    [IO.File]::WriteAllBytes((Join-Path $dir 'too-large.bin'), $ms.ToArray())   # inflates past the scan cap: a cap is a hit
    [IO.File]::WriteAllBytes((Join-Path $dir 'broken.AD_PRT'), [byte[]](@(0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1) + (New-Object byte[] 600)))   # a compound file that cannot be read whole
    Plant 'header.step' ("ISO-10303-21;`r`nHEADER;`r`nFILE_NAME(`r`n/* name */ 'D:\\Acme\\x.step',`r`n/* time_stamp */ '2026-11-25T10:00:00',`r`n/* author */ ('J. Doe'),`r`n/* organization */ ('Acme'),`r`n/* preprocessor_version */ 'x',`r`n'y','');`r`nENDSEC;`r`n")
    NeutralStepHeader (Join-Path $dir 'header.step') 'header.step'
    Plant 'exempt.bin' 'C:/Users/Default/AppData; \\Users\\All Users\\x; /Users/Shared/y'
    [IO.File]::WriteAllBytes((Join-Path $dir 'utf16odd.bin'), [byte[]](@(7) + [Text.Encoding]::Unicode.GetBytes('Q' + $prof + '\x')))   # UTF-16 text at an odd byte offset
    $ms = New-Object IO.MemoryStream; $zs = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Compress, $true); $ub = [byte[]](@(0) + [Text.Encoding]::Unicode.GetBytes('Q' + $prof + '\x')); $zs.Write($ub, 0, $ub.Length); $zs.Dispose()
    [IO.File]::WriteAllBytes((Join-Path $dir 'deflated16odd.bin'), [byte[]](@(1, 2, 3) + $ms.ToArray()))   # the same, odd-aligned inside a raw deflate stream
    Plant 'readonly.bin' ($prof + '\x'); [IO.File]::SetAttributes((Join-Path $dir 'readonly.bin'), [IO.FileAttributes]::ReadOnly)
    Plant 'locked.bin' ($prof + '\x')
    $hold = New-Object IO.FileStream((Join-Path $dir 'locked.bin'), [IO.FileMode]::Open, [IO.FileAccess]::ReadWrite, [IO.FileShare]::Delete)   # an antivirus-style lock: no one may read it
    $rows = @([pscustomobject]@{ id = 'short83'; status = 'ok'; error = ''; files = @('short83.bin') })
    $sr = SweepFolder $dir $rows
    $hold.Dispose()
    $PrivRoots = $savedRoots; [FixturePrivacy]::SetNeedles([string[]]$PrivRoots, [string[]]$PrivWords)
    $left = @(Get-ChildItem -LiteralPath $dir -File | ForEach-Object { $_.Name })
    Check 'removes an unlisted leftover file' ($left -notcontains 'leftover.tmp')
    Check "removes a file naming a user's 8.3 folder and fails its row" (($left -notcontains 'short83.bin') -and $rows[0].status -eq 'failed')
    if ($PrivUserOk) { Check 'removes a file with the user name inside a path component' ($left -notcontains 'component.bin') }
    Check 'scrubs a text file and keeps it' (($left -contains 'notes.txt') -and ([IO.File]::ReadAllText((Join-Path $dir 'notes.txt'), $Utf8)) -ceq 'saved to <private path>')
    Check 'keeps a clean file' ($left -contains 'clean.bin')
    Check 'removes a file with a redirected Documents path' ($left -notcontains 'redirected.bin')
    if (PrivWordOk $env:COMPUTERNAME) { Check 'removes a file with the computer name' ($left -notcontains 'host.bin') }
    if ($PrivWords.Count) { Check 'removes a file whose name holds a private word' (-not ($left | Where-Object { $_ -like 'named-*' })) }
    Check 'removes UTF-16BE text at an odd offset' ($left -notcontains 'utf16be.bin')
    if ($w4) {
        Check 'scrubs and keeps a text file with a private word alone on a line' (($left -contains 'word-line.txt') -and ([IO.File]::ReadAllText((Join-Path $dir 'word-line.txt'), $Utf8)) -ceq "abc`r`n<name>`r`nxyz")
        Check 'removes a file with a private word after a tab' ($left -notcontains 'word-tab.bin')
        Check 'scrubs a private word inside a JSON string' (([IO.File]::ReadAllText((Join-Path $dir 'word-quoted.json'), $Utf8)) -ceq '["<name>"]')
        Check 'removes a file with a private word after a length byte' ($left -notcontains 'word-lenbyte.bin')
        Check 'removes a file starting with a private word in UTF-16' ($left -notcontains 'word-start16.bin')
    } else { Write-Host 'SKIP 4+ character word cases: no private word of four or more characters here' }
    Check "removes another user's non-Latin folder in UTF-8" ($left -notcontains 'cyrillic-utf8.bin')
    Check "removes another user's non-Latin folder in UTF-16 at an odd offset" ($left -notcontains 'cyrillic-utf16odd.bin')
    Check 'removes a file whose compressed stream is too large to check (a cap is a hit)' ($left -notcontains 'too-large.bin')
    Check 'removes a compound file that cannot be read whole' ($left -notcontains 'broken.AD_PRT')
    $hs = [IO.File]::ReadAllText((Join-Path $dir 'header.step'))
    Check 'rewrites the STEP FILE_NAME to the bare name, author and organization empty' (($hs -match "/\* name \*/ 'header\.step',") -and ($hs -notmatch 'Acme|Doe') -and ($hs -match "2026-11-25T10:00:00"))
    Check 'keeps Default, All Users and Shared folders' ($left -contains 'exempt.bin')
    Check 'removes UTF-16 text at an odd byte offset' ($left -notcontains 'utf16odd.bin')
    Check 'removes odd-aligned UTF-16 inside a deflate stream' ($left -notcontains 'deflated16odd.bin')
    Check 'removes a read-only file' ($left -notcontains 'readonly.bin')
    Check 'removes a file it cannot read (a scan error fails closed)' ($left -notcontains 'locked.bin')
    Check 'leaves nothing it could not remove' ($sr.stuck.Count -eq 0)
    Remove-Item -LiteralPath $dir -Recurse -Force
    Write-Host ([string]$script:pass + ' passed, ' + $script:fail + ' failed')
    throw ('self-test of the console error path, from ' + $prof + '\Documents\x.AD_PRT')   # printed scrubbed by the trap
}
$Program = $null
foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
    if (-not $root) { continue }
    foreach ($d in (Get-ChildItem -Path $root -Directory -Filter 'Alibre Design*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)) {
        if (Test-Path (Join-Path $d.FullName 'Program\AlibreX.dll')) { $Program = Join-Path $d.FullName 'Program'; break }
    }
    if ($Program) { break }
}
if (-not $Program) { throw 'Alibre Design is not installed (no Program\AlibreX.dll under Program Files)' }
if (-not $OutputFolder) {
    $pub = if ($env:PUBLIC) { $env:PUBLIC } else { 'C:\Users\Public' }
    $OutputFolder = Join-Path (Join-Path $pub 'FixtureOut') ('alibre-' + $BUILDER_VERSION + '-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
}
$why = PrivatePathReason $OutputFolder
if ($why) { throw ('Output folder refused: ' + $why + '. Alibre writes the folder it saves to into every file, so the files would carry it. Use a folder such as C:\Users\Public\FixtureOut\run1 (the default when -OutputFolder is left out).') }
if (Test-Path $OutputFolder) { if (Get-ChildItem $OutputFolder -Force | Select-Object -First 1) { throw 'Output folder is not empty: pick a new folder' } }
else { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$script:RunFolder = $OutputFolder
try {   # an error or Ctrl+C from here on still sweeps the run folder (finally, at the end of the script)
$Log = Join-Path $OutputFolder 'FixtureBuilder.log'
function Say($m) { $l = (Get-Date -Format 'HH:mm:ss') + ' builder=' + $BUILDER_VERSION + ' ' + (Scrub ([string]$m)); [IO.File]::AppendAllText($Log, $l + "`r`n", $Utf8); Write-Host $l }

# Alibre registers its COM helpers (D-Cubed constraint solver, ...) only in the manifest of its own exe, so activate
# that manifest for this thread before the engine starts. No registry change is made.
Add-Type -TypeDefinition @'
using System; using System.Runtime.InteropServices;
public static class AlibreActCtx {
  [StructLayout(LayoutKind.Sequential, CharSet=CharSet.Unicode)]
  public struct ACTCTX { public int cbSize; public uint dwFlags; public string lpSource; public ushort wProcessorArchitecture; public ushort wLangId; public string lpAssemblyDirectory; public IntPtr lpResourceName; public string lpApplicationName; public IntPtr hModule; }
  [DllImport("kernel32.dll", CharSet=CharSet.Unicode, SetLastError=true)] static extern IntPtr CreateActCtxW(ref ACTCTX c);
  [DllImport("kernel32.dll", SetLastError=true)] static extern bool ActivateActCtx(IntPtr h, out IntPtr cookie);
  public static string Activate(string exe, string dir) {
    ACTCTX c = new ACTCTX(); c.cbSize = Marshal.SizeOf(typeof(ACTCTX)); c.dwFlags = 0x8 | 0x4;
    c.lpSource = exe; c.lpAssemblyDirectory = dir; c.lpResourceName = (IntPtr)1;
    IntPtr h = CreateActCtxW(ref c); if (h == (IntPtr)(-1)) return "CreateActCtx failed " + Marshal.GetLastWin32Error();
    IntPtr ck; if (!ActivateActCtx(h, out ck)) return "ActivateActCtx failed " + Marshal.GetLastWin32Error();
    return "ok";
  }
}
'@
$act = [AlibreActCtx]::Activate((Join-Path $Program 'Alibre Design.exe'), $Program)
if ($act -ne 'ok') { throw $act }
$pidsBefore = @(Get-Process -Name 'Alibre Design' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
$hook = New-Object -ComObject AlibreX.AutomationHook
$hook.Initialize('', '', '', $true, 0)
$Root = $hook.Root
Say ('engine started in process ' + $PID + '; Alibre windows already open: ' + $pidsBefore.Count + ' (not touched)')
$ver = (Get-Item (Join-Path $Program 'Alibre Design.exe')).VersionInfo.FileVersion
$AX = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'AlibreX' } | Select-Object -First 1

# AlibreX lengths are centimeters (Alibre's own STEP export of an API-built part declares SI_UNIT(.CENTI.,.METRE.), and a 20 mm
# parameter reads RawValue 2 through AlibreScript); volumes are cm3. Every length crosses the API through these two names.
$MMPerUnit = 10.0
function MM($v) { [double]$v / $MMPerUnit }
$PlaneName = @{ XY = 'XY-Plane'; XZ = 'ZX-Plane'; YZ = 'YZ-Plane' }
# world (x,y,z) mm -> sketch (u,v) mm on each base plane (measured: the ZX plane's sketch axes are world X and minus world Z)
function UV($plane, $p) {
    switch ($plane) { 'XY' { return @($p[0], $p[1]) } 'XZ' { return @($p[0], - $p[2]) } 'YZ' { return @($p[1], $p[2]) } }
}
# a sketch on a planar face: the face's sketch axes (u, v) from world (x, y, z) mm, measured on 28.1.1 with a rectangle pushed off each face of a block.
# The sketch origin is the part origin projected onto the face.
function FaceUV([string]$normal, $p) {
    switch ($normal) { '+Z' { return @($p[0], $p[1]) } '-Z' { return @(-$p[0], $p[1]) } '+X' { return @(-$p[2], $p[1]) } '-X' { return @($p[2], $p[1]) } '+Y' { return @($p[0], -$p[2]) } '-Y' { return @($p[0], $p[2]) } }
}
function SkUV($frame, $faceNormal, $p) { if ($faceNormal) { return (FaceUV $faceNormal $p) } else { return (UV $frame $p) } }
function NewCollector($items) {
    $oc = New-Object com.alibre.automation.ObjectCollector
    foreach ($i in $items) { $oc.Add($i) }
    return $oc
}
function Near($a, $b) { [math]::Abs($a - $b) -lt 1e-4 }
function FaceHits($body, $sel) {   # the planar faces with the selector's outward normal and plane position, in the part's own frame
    $p = $sel.face.contains; $n = $sel.face.normal
    $axis = @{ '+X' = @(1,0,0); '-X' = @(-1,0,0); '+Y' = @(0,1,0); '-Y' = @(0,-1,0); '+Z' = @(0,0,1); '-Z' = @(0,0,-1) }[$n]
    $hits = @()
    for ($i = 0; $i -lt $body.Faces.Count; $i++) {
        $f = $body.Faces.Item($i); $g = $f.Geometry
        if ($g.GetType().Name -notlike '*Plane*') { continue }
        $nv = $g.Normal; $dir = @($nv.X, $nv.Y, $nv.Z)
        if ($f.IsSenseReversed) { $dir = @(-$dir[0], -$dir[1], -$dir[2]) }
        $dot = $dir[0]*$axis[0] + $dir[1]*$axis[1] + $dir[2]*$axis[2]
        if ($dot -lt 0.999) { continue }
        $r = $g.RootPoint
        $off = ($p[0]/ $MMPerUnit - $r.X)*$axis[0] + ($p[1]/ $MMPerUnit - $r.Y)*$axis[1] + ($p[2]/ $MMPerUnit - $r.Z)*$axis[2]
        if ([math]::Abs($off) -lt 1e-6) { $hits += $f }
    }
    return $hits
}
function FaceBySelector($body, $sel) {
    $hits = @(FaceHits $body $sel)
    if ($hits.Count -ne 1) { throw ('face selector matched ' + $hits.Count + ' faces') }
    return $hits[0]
}
function EdgeBySelector($body, $sel) {
    $p = $sel.edge.through; $d = $sel.edge.dir
    $axis = @{ X = 0; Y = 1; Z = 2 }[$d]
    $hits = @()
    for ($i = 0; $i -lt $body.Edges.Count; $i++) {
        $e = $body.Edges.Item($i)
        if ($e.Geometry.GetType().Name -notlike '*Line*') { continue }
        $s = $e.StartVertex.Point; $t = $e.EndVertex.Point
        $a = @($s.X, $s.Y, $s.Z); $b = @($t.X, $t.Y, $t.Z)
        $ok = $true
        for ($k = 0; $k -lt 3; $k++) { if ($k -ne $axis -and -not (Near $a[$k] $b[$k])) { $ok = $false } }
        if (-not $ok) { continue }
        for ($k = 0; $k -lt 3; $k++) { if ($k -ne $axis -and -not (Near $a[$k] ($p[$k]/ $MMPerUnit))) { $ok = $false } }
        if (-not $ok) { continue }
        $lo = [math]::Min($a[$axis], $b[$axis]); $hi = [math]::Max($a[$axis], $b[$axis])
        if ($p[$axis]/ $MMPerUnit -ge $lo - 1e-6 -and $p[$axis]/ $MMPerUnit -le $hi + 1e-6) { $hits += $e }
    }
    if ($hits.Count -ne 1) { throw ('edge selector matched ' + $hits.Count + ' edges') }
    return $hits[0]
}

function Has($o, $n) { $o.PSObject.Properties.Name -contains $n }
$Rgb = @{ red = 0xFF0000; green = 0x00FF00; blue = 0x0000FF }
function Dist3($a, $b) { [math]::Sqrt([math]::Pow($a[0]-$b[0],2) + [math]::Pow($a[1]-$b[1],2) + [math]::Pow($a[2]-$b[2],2)) }
function PartExtents($ses) {
    $pp = $ses.PhysicalProperties(2); [void]$pp.calculate()
    $lo = $null; $hi = $null; $pp.GetExtents([ref]$lo, [ref]$hi)
    return @($lo.X, $lo.Y, $lo.Z, $hi.X, $hi.Y, $hi.Z)
}
# The extents of a lofted body are those of its spline control hull (0.37 mm too wide on a square-to-circle loft), so a loft is
# measured from its real geometry: the vertices of every edge, plus the extents of circular edges.
function ExactBox($ses) {
    $mn = @(1e9, 1e9, 1e9); $mx = @(-1e9, -1e9, -1e9)
    $bd = $ses.Bodies.Item(0)
    for ($i = 0; $i -lt $bd.Edges.Count; $i++) {
        $e = $bd.Edges.Item($i); $pts = @()
        if ($e.Geometry.GetType().Name -like '*Circ*' -or $e.Geometry.GetType().Name -like '*Ellip*') {
            $lo = $null; $hi = $null; $e.GetExtents([ref]$lo, [ref]$hi); $pts = @(@($lo.X, $lo.Y, $lo.Z), @($hi.X, $hi.Y, $hi.Z))
        } else {
            $s0 = $e.StartVertex.Point; $s1 = $e.EndVertex.Point; $pts = @(@($s0.X, $s0.Y, $s0.Z), @($s1.X, $s1.Y, $s1.Z))
        }
        foreach ($q in $pts) { for ($k = 0; $k -lt 3; $k++) { if ($q[$k] -lt $mn[$k]) { $mn[$k] = $q[$k] }; if ($q[$k] -gt $mx[$k]) { $mx[$k] = $q[$k] } } }
    }
    return @($mn[0], $mn[1], $mn[2], $mx[0], $mx[1], $mx[2])
}

function SetEquation($ses, $prm, $eq) {
    $ses.Parameters.OpenParameterTransaction(); $prm.Equation = [string]$eq; $ses.Parameters.CloseParameterTransaction()
    if ($prm.Equation -ne [string]$eq) { throw ('the equation ' + $eq + ' did not stick (reads ' + $prm.Equation + ')') }
}
function BuildDesign($d, $ses, $state) {
    $sketch = $null; $sketchPlane = $null; $n = 0; $named = @{}
    foreach ($op in $d.ops) {
        $n++
        switch ($op.type) {
            'sketch' {
                $pl = $op.plane; $planeObj = $null; $frame = 'XY'; $onFace = $false; $faceN = $null
                if (Has $op 'on_face') {
                    $planeObj = FaceBySelector $ses.Bodies.Item(0) $op.on_face; $onFace = $true; $faceN = [string]$op.on_face.face.normal
                    $fg = $planeObj.Geometry; $fr = $fg.RootPoint; $fnv = $fg.Normal; $fk = if ($planeObj.IsSenseReversed) { -1.0 } else { 1.0 }
                    [void]$state.selections.Add([ordered]@{ step = $n; feature = ('Sketch' + $n); kind = 'sketch_face'; face_normal = $faceN
                        normal_read = @(([math]::Round($fk * $fnv.X, 6)), ([math]::Round($fk * $fnv.Y, 6)), ([math]::Round($fk * $fnv.Z, 6)))
                        plane_point_mm = @(([math]::Round($fr.X * $MMPerUnit, 4)), ([math]::Round($fr.Y * $MMPerUnit, 4)), ([math]::Round($fr.Z * $MMPerUnit, 4))) })
                } elseif ($pl -is [string]) {
                    $planeObj = $ses.DesignPlanes.Item($PlaneName[$pl]); $frame = $pl
                } elseif (Has $pl 'base') {
                    if ($pl.base -ne 'XY') { throw 'offset plane from a base other than XY is not scripted' }
                    $planeObj = $ses.DesignPlanes.CreateAtOffsetToPlane($null, $ses.DesignPlanes.Item('XY-Plane'), (MM $pl.offset), 'Offset' + $n)
                } elseif (Has $pl 'normal') {
                    if (@($pl.origin | Where-Object { $_ -ne 0 }).Count) { throw 'a sketch plane not through the origin is not scripted' }
                    $frame = @{ X = 'YZ'; Y = 'XZ'; Z = 'XY' }[$pl.normal]
                    $planeObj = $ses.DesignPlanes.Item($PlaneName[$frame])
                } else { throw 'sketch plane form is not scripted' }
                $sk = $ses.Sketches.AddSketch($null, $planeObj, 'Sketch' + $n)
                $sk.BeginChange()
                foreach ($e in $op.entities) {
                    if ((Has $e 'construction') -and $e.construction) { throw 'construction entities are not scripted' }
                    switch ($e.type) {
                        'rect_center' {
                            if ($onFace) { throw 'a centered rectangle on a face is not scripted' }
                            $c = UV $frame $e.c; $hw = $e.w / 2.0; $hh = $e.h / 2.0
                            [void]$sk.Figures.AddRectangle((MM ($c[0]-$hw)), (MM ($c[1]-$hh)), (MM ($c[0]+$hw)), (MM ($c[1]+$hh)))
                        }
                        'rect_2pt' {
                            $a = SkUV $frame $faceN $e.p1; $b = SkUV $frame $faceN $e.p2
                            [void]$sk.Figures.AddRectangle((MM ([math]::Min($a[0],$b[0]))), (MM ([math]::Min($a[1],$b[1]))), (MM ([math]::Max($a[0],$b[0]))), (MM ([math]::Max($a[1],$b[1]))))
                        }
                        'circle' {
                            $c = SkUV $frame $faceN $e.c
                            [void]$sk.Figures.AddCircle((MM $c[0]), (MM $c[1]), (MM $e.r))
                        }
                        'line' {
                            $a = UV $frame $e.a; $b = UV $frame $e.b
                            [void]$sk.Figures.AddLine((MM $a[0]), (MM $a[1]), (MM $b[0]), (MM $b[1]))
                        }
                        'arc' {
                            # an Alibre arc runs counter-clockwise from its start to its end: swap the ends of a clockwise one
                            $a = UV $frame $e.a; $b = UV $frame $e.b; $c = UV $frame $e.c
                            $cross = ($a[0]-$c[0]) * ($b[1]-$c[1]) - ($a[1]-$c[1]) * ($b[0]-$c[0])
                            if ($cross -lt 0) { $t = $a; $a = $b; $b = $t }
                            [void]$sk.Figures.AddCircularArcByCenterStartEnd((MM $c[0]), (MM $c[1]), (MM $a[0]), (MM $a[1]), (MM $b[0]), (MM $b[1]))
                        }
                        'point' { [void]$sk.Figures.AddSketchPoint(0.0, 0.0) }
                        default { throw ('sketch entity ' + $e.type + ' is not scripted') }
                    }
                }
                $sk.EndChange()
                if (Has $op 'width_expression') {
                    # dimension the rectangle side that carries the width (its length is the recipe's w) and drive it by the expression
                    $e0 = $op.entities[0]
                    $wmm = if ($e0.type -eq 'rect_center') { [double]$e0.w } else { $a = UV $frame $e0.p1; $b = UV $frame $e0.p2; [math]::Abs($a[0] - $b[0]) }
                    $side = $null
                    for ($fi = 0; $fi -lt $sk.Figures.Count; $fi++) {
                        $fg = $sk.Figures.Item($fi)
                        if ([math]::Abs($fg.Length - (MM $wmm)) -lt 1e-7) { $side = $fg; break }
                    }
                    if (-not $side) { throw ('the rectangle has no side of length ' + $wmm + ' mm') }
                    $sk.BeginChange(); $dim = $sk.Dimensions.PlaceLinearDimension($side, $null); $sk.EndChange()
                    SetEquation $ses $dim.Parameter $op.width_expression
                }
                $sketch = $sk; $sketchPlane = $frame
                if (Has $op 'name') { $named[$op.name] = $sk }
            }
            'extrude' {
                if ($op.extent -ne 'distance' -or $op.direction -notin @('+', '-') -or $op.op -notin @('new', 'join', 'cut')) { throw 'this extrude form is not scripted' }
                # direction '-' is the API's isDirectionReversed: a part sketched on XY then runs to -Z, and a cut sketched on a face runs into the material
                # (measured on 28.1.1: the unreversed form of a sketch on a face runs outward, so a cut needs '-')
                $rev = ($op.direction -eq '-')
                if ($op.op -eq 'cut') {
                    $xf = $ses.Features.AddExtrudedCutout($sketch, (MM $op.distance), 0, $null, $null, 0.0, 0, $null, $null, $rev, $null, $false, ('Extrude' + $n), ('Depth' + $n), ('Angle' + $n))
                } else {
                    $xf = $ses.Features.AddExtrudedBoss($sketch, (MM $op.distance), 0, $null, $null, 0.0, 0, $null, $null, $rev, $null, $false, ('Extrude' + $n), ('Depth' + $n), ('Angle' + $n))
                }
                if (Has $op 'distance_expression') { SetEquation $ses $xf.DepthParameter $op.distance_expression }
            }
            'revolve' {
                $ax = $ses.DesignAxes.Item('Z-Axis')
                [void]$ses.Features.AddRevolvedBoss($sketch, $null, $ax, ([double]$op.angle * [math]::PI / 180.0), ('Revolve' + $n))
            }
            'sweep' {
                [void]$ses.Features.AddSweptBoss($named[$op.profile], (NewCollector @($named[$op.path])), $false, 5, $null, $null, 0.0, $null, $false, ('Sweep' + $n))
            }
            'loft' {
                $profiles = @(); foreach ($pn in $op.profiles) { $profiles += $named[$pn] }
                [void]$ses.Features.AddLoftBoss((NewCollector $profiles), $null, $null, $null, $null, 5, $false, $false, $false, $false, ('Loft' + $n))
                $state.exact_box = $true
            }
            'hole' {
                if (-not $op.through_all) { throw 'only through-all holes are scripted' }
                $face = FaceBySelector $ses.Bodies.Item(0) $op.on_face
                if ($op.on_face.face.normal -ne '+Z') { throw 'a hole on a face other than +Z is not scripted' }
                $hs = $ses.Sketches.AddSketch($null, $face, 'HoleSketch' + $n)
                $hs.BeginChange(); [void]$hs.Figures.AddSketchPoint((MM $op.at[0]), (MM $op.at[1])); $hs.EndChange()
                if ($op.hole_type -eq 'counterbore') {
                    # the through-all form of AddCounterBoredHole fails inside Alibre with a null reference (every argument form was tried),
                    # so the hole goes to a depth equal to the part's thickness along the face normal, which cuts the same material
                    $ex = PartExtents $ses; $thick = $ex[5] - $ex[2]
                    [void]$ses.Features.AddCounterBoredHole($hs, $thick, (MM $op.dia), (MM $op.cb_depth), (MM $op.cb_dia), $false, $null, 0, $null, $null, 0.0, ('Hole' + $n), ('HoleDepth' + $n))
                } else {
                    [void]$ses.Features.AddSimpleHole($hs, (MM 1), (MM $op.dia), $false, $null, 3, $null, $null, 0.0, ('Hole' + $n), ('HoleDepth' + $n))
                }
            }
            'fillet' {
                $es = @(); foreach ($s in $op.edges) { $es += EdgeBySelector $ses.Bodies.Item(0) $s }
                $picked = @()
                foreach ($pe in $es) {
                    $v0 = $pe.StartVertex.Point; $v1 = $pe.EndVertex.Point
                    $picked += , [ordered]@{ start_mm = @(([math]::Round($v0.X * $MMPerUnit, 4)), ([math]::Round($v0.Y * $MMPerUnit, 4)), ([math]::Round($v0.Z * $MMPerUnit, 4)))
                                              end_mm = @(([math]::Round($v1.X * $MMPerUnit, 4)), ([math]::Round($v1.Y * $MMPerUnit, 4)), ([math]::Round($v1.Z * $MMPerUnit, 4))) }
                }
                [void]$state.selections.Add([ordered]@{ step = $n; feature = ('Fillet' + $n); kind = 'fillet_edges'; r = $op.r; edges_read = $picked })
                [void]$ses.Features.AddConstantRadiusFilletFeature((NewCollector $es), (MM $op.r), $false, ('FilletR' + $n), ('Fillet' + $n))
            }
            'fillet_variable' {
                # the two arrays hold one start radius and one end radius per edge; the start is at the edge's start vertex
                $e = EdgeBySelector $ses.Bodies.Item(0) $op.edge
                $v = $e.StartVertex.Point; $p0 = @($v.X, $v.Y, $v.Z)
                $rs = $op.r_start; $re = $op.r_end
                $ds = Dist3 $p0 @(($rs.at[0]/ $MMPerUnit), ($rs.at[1]/ $MMPerUnit), ($rs.at[2]/ $MMPerUnit))
                $de = Dist3 $p0 @(($re.at[0]/ $MMPerUnit), ($re.at[1]/ $MMPerUnit), ($re.at[2]/ $MMPerUnit))
                if ($ds -le $de) { $r0 = $rs.r; $r1 = $re.r } else { $r0 = $re.r; $r1 = $rs.r }
                $ra = [object[]]@((MM $r0)); $rb = [object[]]@((MM $r1))
                [void]$ses.Features.AddVariableRadiusFilletFeature((NewCollector @($e)), [ref]$ra, [ref]$rb, $false, ('VarFillet' + $n))
                # the answer key has no volume for a variable fillet, so check which end is larger: the center of gravity moves toward the smaller radius
                $zr = @{}; $zr[[math]::Round($rs.at[2], 3)] = $rs.r; $zr[[math]::Round($re.at[2], 3)] = $re.r
                $zk = @($zr.Keys | Sort-Object)
                if ($zk.Count -eq 2 -and (Near $e.StartVertex.Point.X $e.EndVertex.Point.X) -and (Near $e.StartVertex.Point.Y $e.EndVertex.Point.Y)) {
                    $ppf = $ses.PhysicalProperties(2); [void]$ppf.calculate(); $cx = 0.0; $cy = 0.0; $cz = 0.0; $ppf.GetCenterOfGravity([ref]$cx, [ref]$cy, [ref]$cz)
                    $exf = PartExtents $ses; $mid = ($exf[2] + $exf[5]) / 2.0
                    $bigTop = ($zr[$zk[1]] -gt $zr[$zk[0]])
                    if (($cz -lt $mid) -ne $bigTop) { throw 'the variable fillet is larger at the wrong end of the edge' }
                }
            }
            'chamfer' {
                $e = EdgeBySelector $ses.Bodies.Item(0) $op.edge
                if ($op.mode -eq 'distance') {
                    [void]$ses.Features.AddEdgeChamferFeature((NewCollector @($e)), 2, (MM $op.d1), (MM $op.d1), 0.0, $false, ('ChD1_' + $n), ('ChD2_' + $n), ('ChA_' + $n), ('Chamfer' + $n))
                } elseif ($op.mode -eq 'two_distances') {
                    # Alibre's first distance runs on the side face and the second on the top face; a flipped chamfer swaps them
                    if ($op.flip) { $da = $op.d2; $db = $op.d1 } else { $da = $op.d1; $db = $op.d2 }
                    [void]$ses.Features.AddEdgeChamferFeature((NewCollector @($e)), 0, (MM $da), (MM $db), 0.0, $false, ('ChD1_' + $n), ('ChD2_' + $n), ('ChA_' + $n), ('Chamfer' + $n))
                } elseif ($op.mode -eq 'distance_angle') {
                    # the recipe's distance is on the +Z reference face and the angle is to that face; flipped puts the distance on the
                    # other face. Alibre takes the distance on the side face and the angle from it: legs top T and side S -> (S, atan(T/S)).
                    $t = [math]::Tan([double]$op.angle * [math]::PI / 180.0)
                    if ($op.flip) { $top = $op.d1 * $t; $side = $op.d1 } else { $top = $op.d1; $side = $op.d1 * $t }
                    [void]$ses.Features.AddEdgeChamferFeature((NewCollector @($e)), 1, (MM $side), 0.0, [math]::Atan2($top, $side), $false, ('ChD1_' + $n), ('ChD2_' + $n), ('ChA_' + $n), ('Chamfer' + $n))
                } else { throw 'this chamfer form is not scripted' }
            }
            'app_specific' {
                switch ($op.op) {
                    'sketch3d' {
                        $p = $op.params
                        $s3 = $ses.Sketches3D.Add3DSketch('Sketch3D' + $n)
                        $s3.BeginChange()
                        foreach ($e in $p.entities) {
                            if ($e.type -ne 'line') { throw ('3D sketch entity ' + $e.type + ' is not scripted') }
                            [void]$s3.Figures.AddLine((MM $e.a[0]), (MM $e.a[1]), (MM $e.a[2]), (MM $e.b[0]), (MM $e.b[1]), (MM $e.b[2]))
                        }
                        $s3.EndChange()
                        $named[$p.name] = $s3
                    }
                    'parameter' {
                        # a user length parameter: its Value is in its own display unit (mm here); an equation that names it
                        # evaluates to the API's centimeters, so a sketch dimension or a depth driven by it comes out right
                        $p = $op.params
                        $up = $ses.Parameters.NewParameter($p.name, 0)
                        $ses.Parameters.OpenParameterTransaction(); $up.Units = 200; $up.Value = [double]$p.value; $ses.Parameters.CloseParameterTransaction()
                    }
                    'appearance' {
                        if ($op.params.target -ne 'part') { throw 'only the color of the whole part is scripted' }
                        $rgb = $Rgb[[string]$op.params.color]
                        $ses.Color = [int]$rgb
                        $state.color = $rgb
                    }
                    default { throw ('app_specific ' + $op.op + ' is not scripted') }
                }
            }
            default { throw ('operation ' + $op.type + ' is not scripted') }
        }
    }
}

# --- assemblies -----------------------------------------------------------------------------------------------------------------
# Face and edge selectors in an assembly recipe are in the component's own frame, so they are found in the part's own session.
function PlaneFaceAt($body, $n, $z) {   # planar face at height z whose outward normal is n (+1 or -1 along Z)
    $hits = @()
    for ($i = 0; $i -lt $body.Faces.Count; $i++) {
        $f = $body.Faces.Item($i); $g = $f.Geometry
        if ($g.GetType().Name -notlike '*Plane*') { continue }
        $nz = $g.Normal.Z; if ($f.IsSenseReversed) { $nz = -$nz }
        if ([math]::Abs($nz - $n) -lt 1e-6 -and [math]::Abs($g.RootPoint.Z - $z) -lt 1e-6) { $hits += $f }
    }
    if ($hits.Count -ne 1) { throw ('planar face selector matched ' + $hits.Count + ' faces') }
    return $hits[0]
}
function CylinderFaceOf($body) {
    $hits = @()
    for ($i = 0; $i -lt $body.Faces.Count; $i++) { $f = $body.Faces.Item($i); if ($f.Geometry.GetType().Name -like '*Cyl*') { $hits += $f } }
    if ($hits.Count -ne 1) { throw ('the part has ' + $hits.Count + ' cylindrical faces, not one') }
    return $hits[0]
}
function SelFace($occ, $sel) {   # the planar face (or the part's one cylinder) a recipe selector names, in the component's part
    $body = $occ.DesignSession.Bodies.Item(0)
    $nm = @{ '+X' = @(1,0,0); '-X' = @(-1,0,0); '+Y' = @(0,1,0); '-Y' = @(0,-1,0); '+Z' = @(0,0,1); '-Z' = @(0,0,-1) }[$sel.face.normal]
    $c = $sel.face.contains
    if ($nm[2] -ne 0) { return PlaneFaceAt $body $nm[2] ($c[2] / $MMPerUnit) }
    $hits = @(FaceHits $body $sel)
    if ($hits.Count -eq 1) { return $hits[0] }
    if ($hits.Count -gt 1) { throw ('face selector matched ' + $hits.Count + ' faces') }
    return CylinderFaceOf $body
}
function WorldM($occ) { return @($occ.WorldTransform.Array() | ForEach-Object { [double]$_ }) }
function XfPt($m, $p) { return @(($p[0]*$m[0] + $p[1]*$m[4] + $p[2]*$m[8] + $m[12]), ($p[0]*$m[1] + $p[1]*$m[5] + $p[2]*$m[9] + $m[13]), ($p[0]*$m[2] + $p[1]*$m[6] + $p[2]*$m[10] + $m[14])) }
function XfDir($m, $v) { return @(($v[0]*$m[0] + $v[1]*$m[4] + $v[2]*$m[8]), ($v[0]*$m[1] + $v[1]*$m[5] + $v[2]*$m[9]), ($v[0]*$m[2] + $v[1]*$m[6] + $v[2]*$m[10])) }
function Dot3($a, $b) { $a[0]*$b[0] + $a[1]*$b[1] + $a[2]*$b[2] }
function WorldPlane($occ, $face) {   # @(point, unit normal) in world API units (cm)
    $g = $face.Geometry; $nv = @($g.Normal.X, $g.Normal.Y, $g.Normal.Z)
    if ($face.IsSenseReversed) { $nv = @(-$nv[0], -$nv[1], -$nv[2]) }
    $m = WorldM $occ
    return @((XfPt $m @($g.RootPoint.X, $g.RootPoint.Y, $g.RootPoint.Z)), (XfDir $m $nv))
}
function WorldAxis($occ, $face) {    # @(point on the axis, unit direction, radius) of a cylindrical face in world API units (cm)
    $g = $face.Geometry; $m = WorldM $occ
    return @((XfPt $m @($g.BasePoint.X, $g.BasePoint.Y, $g.BasePoint.Z)), (XfDir $m @($g.Axis.X, $g.Axis.Y, $g.Axis.Z)), $g.Radius)
}
function Proxy($asm, $occ, $face) { return $asm.NewTargetProxy($occ, $face) }
function Sub3($a, $b) { return @(($a[0]-$b[0]), ($a[1]-$b[1]), ($a[2]-$b[2])) }
function Expect($ok, $what) { if (-not $ok) { throw ('placement check failed: ' + $what) } }
# ---- placements, nesting and the constraint helpers of assembly recipes A11 and up ----------------------------------------------------
# A placement is kept as 16 doubles in API units (cm), row-major, the first three rows the images of the part's own X, Y and Z axes and the
# translation in the last row: the layout CreateTransform takes and Occurrence.WorldTransform.Array() returns (probed on 28.1.1).
function RotMat($axis, $deg) {   # 3x3 row-major, R * v turns v counter-clockwise about the axis seen from its positive end
    $n = [math]::Sqrt([double]$axis[0]*$axis[0] + [double]$axis[1]*$axis[1] + [double]$axis[2]*$axis[2])
    $x = $axis[0] / $n; $y = $axis[1] / $n; $z = $axis[2] / $n
    $a = [double]$deg * [math]::PI / 180.0; $c = [math]::Cos($a); $s = [math]::Sin($a); $t = 1.0 - $c
    $r = @(($t*$x*$x + $c), ($t*$x*$y - $s*$z), ($t*$x*$z + $s*$y), ($t*$x*$y + $s*$z), ($t*$y*$y + $c), ($t*$y*$z - $s*$x), ($t*$x*$z - $s*$y), ($t*$y*$z + $s*$x), ($t*$z*$z + $c))
    return @($r | ForEach-Object { [math]::Round($_, 12) })
}
function InsertM($i) {   # the placement an insert asks for: its turn, then its translation (mm in the recipe, cm here)
    $at = if ($i.at -is [string]) { @(60.0, 0.0, 0.0) } else { @([double]$i.at[0], [double]$i.at[1], [double]$i.at[2]) }   # "off to the side": 60 mm along +X
    $r = @(1.0, 0.0, 0.0, 0.0, 1.0, 0.0, 0.0, 0.0, 1.0)
    if (Has $i 'rotate') { $r = RotMat $i.rotate.axis $i.rotate.deg }
    return @($r[0], $r[3], $r[6], 0.0, $r[1], $r[4], $r[7], 0.0, $r[2], $r[5], $r[8], 0.0, (MM $at[0]), (MM $at[1]), (MM $at[2]), 1.0)
}
function MatMul4($a, $b) {   # row-vector convention: a point goes through $a first, then $b
    $r = New-Object 'double[]' 16
    for ($i = 0; $i -lt 4; $i++) { for ($j = 0; $j -lt 4; $j++) {
        $s = 0.0
        for ($k = 0; $k -lt 4; $k++) { $s += [double]$a[4*$i + $k] * [double]$b[4*$k + $j] }
        $r[4*$i + $j] = $s
    } }
    return $r
}
function InsName($i) { if (Has $i 'name') { return [string]$i.name } else { return [string]$i.recipe } }
function CheckPose($o, $want, $rScored, $tolMM, $tolR, $what) {   # the world transform the API reports against the one the recipe asks for
    $got = WorldM $o
    $gt = (@(0, 1, 2) | ForEach-Object { [math]::Round($got[12 + $_] * $MMPerUnit, 4) }) -join ','
    $wt = (@(0, 1, 2) | ForEach-Object { [math]::Round($want[12 + $_] * $MMPerUnit, 4) }) -join ','
    for ($k = 0; $k -lt 3; $k++) { Expect ([math]::Abs($got[12 + $k] - $want[12 + $k]) * $MMPerUnit -lt $tolMM) ($what + ' is at ' + $gt + ' mm, not ' + $wt) }
    # a part whose turn about its own axis cannot be seen (revolved) is still checked for where its own Z axis points
    for ($k = 0; $k -lt 11; $k++) {
        if ($k % 4 -eq 3) { continue }
        if (-not $rScored -and $k -lt 8) { continue }
        Expect ([math]::Abs($got[$k] - $want[$k]) -lt $tolR) ($what + ' is turned differently from the recipe (matrix entry ' + $k + ' reads ' + [math]::Round($got[$k], 6) + ', not ' + [math]::Round($want[$k], 6) + ')')
    }
}
# Every leaf part occurrence the recipe places, with the world transform it must have at the end: a subassembly's children are the
# subassembly's own placements carried by the placement of the subassembly (child transform times parent transform).
function AddTree($state, $o, $file, $want, $path, $rScored, $top) {
    if (-not $state.subdefs.ContainsKey($file)) {
        [void]$state.tree.Add(@{ occ = $o; path = $path; want = $want; r = $rScored; top = $top })
        return
    }
    $defs = $state.subdefs[$file]
    Expect ($o.Occurrences.Count -eq $defs.Count) ($path + ' holds ' + $o.Occurrences.Count + ' components, not ' + $defs.Count)
    for ($k = 0; $k -lt $defs.Count; $k++) {
        $ci = $defs[$k]; $child = $o.Occurrences.Item($k)
        if (Has $ci 'grounded') { Expect ($child.IsAnchored -eq [bool]$ci.grounded) ($path + '/' + (InsName $ci) + ' lost its grounding inside the subassembly') }
        $rs = $true; if (Has $ci 'R_scored') { $rs = [bool]$ci.R_scored }
        AddTree $state $child $ci.recipe (MatMul4 (InsertM $ci) $want) ($path + '/' + (InsName $ci)) $rs $top
    }
}
$script:FileDeps = @{}   # a built subassembly or part file -> every file of this run a row that places it should list
function AddExtra($state, $f) { if (-not $state.extra.Contains($f)) { [void]$state.extra.Add($f) } }
$script:Stage = ''
function Stage($m) { $script:Stage = $m; Say ('  stage: ' + $m) }   # the last stage logged is where a bare COMException came from
function NoOpenSessions($what) {   # a document edited on disk is opened fresh only when no session of this process still holds a file
    if ($Root.Sessions.Count -ne 0) { throw ($what + ': ' + $Root.Sessions.Count + ' session(s) are still open') }
}
function CloseAllSessions() {   # every session in this hidden engine belongs to the run: close what is still open before a file is opened fresh
    $guard = 0
    while ($Root.Sessions.Count -gt 0 -and $guard -lt 50) {
        $s = $Root.Sessions.Item(0)
        try { CloseDoc $s } catch { Say ('  a session did not close: ' + $_.Exception.Message) }
        $guard++
    }
}
function FindConfig($o, $name) {   # a part configuration of the occurrence's part by name, else a clear list of the names there are
    $cf = $o.DesignSession.Configurations; $names = @()
    for ($k = 0; $k -lt $cf.Count; $k++) {
        $q = $cf.Item($k); $names += [string]$q.Name
        if ([string]$q.Name -eq $name) { return $q }
    }
    if ($name -eq 'Default' -and $cf.Count -gt 0) { Say '  no configuration is named Default: the first one is used'; return $cf.Item(0) }
    throw ('the part has no configuration ' + $name + ' (it has: ' + ($names -join ', ') + ')')
}
function CloseDoc($s) { [void]$s.Close($false) }
function SaveDoc($s, $name, $step) {   # blank the personal properties, save as <name> in the output folder and, when asked, write <name>.step
    Stage ('save ' + $name)
    $s.DesignProperties.Number = ''; $s.DesignProperties.Description = ''
    $dest = [string]$OutputFolder
    [void]$s.SaveAs([ref]$dest, [string]$name)
    if ($step) {
        # the STEP of a subassembly is a convenience for whoever converts it: a failure here is logged, not fatal
        Stage ('export STEP of ' + $name)
        try {
            [void]$s.ExportAP214((Join-Path $OutputFolder $name))   # Alibre appends .stp
            $stp = Join-Path $OutputFolder ($name + '.stp')
            if (Test-Path $stp) { Move-Item $stp (Join-Path $OutputFolder ($name + '.step')); NeutralStepHeader (Join-Path $OutputFolder ($name + '.step')) ($name + '.step') } else { Say ('  no STEP written for ' + $name) }
        } catch {
            Say ('  STEP export of ' + $name + ' failed: ' + $_.Exception.Message)
            foreach ($x in @(($name + '.step'), ($name + '.stp'))) { $xp = Join-Path $OutputFolder $x; if (Test-Path $xp) { [void](Purge $xp) } }   # never an un-neutralized STEP
        }
    }
}
$script:MadeC = $null
function AddC($asm, $pa, $pb, $type, $off, $rev, $name) {
    $c = $asm.AssemblyConstraints.AddConstraint($pa, $pb, $type, $off, $rev, $name, $name)
    if ($c.HasError) { throw ('the solver rejected the ' + $name + ' constraint (HasError is set)') }
    if ($null -ne $script:MadeC) { [void]$script:MadeC.Add($c) }
    return $c
}
function AddCEx($asm, $pa, $pb, $type, $bound, $v1, $v2, $rev, $name, $readBack) {   # bound 5 = AD_BOUNDED_TYPE (v1 = minimum, v2 = maximum)
    $c = $asm.AssemblyConstraints.AddConstraintEx($pa, $pb, $type, $bound, $v1, $v2, $rev, $name, $name)
    if ($c.HasError) { [void]$c.Delete(); throw ('the solver rejected the combined limits of the ' + $name + ' constraint (HasError is set)') }
    if ($null -ne $script:MadeC) { [void]$script:MadeC.Add($c) }
    # an offset's bounds read back exactly as given (reversed = false); an Angle's bounds read back empty (probed on 28.1.1), so they are not read
    if ($readBack) {
        Expect ([math]::Abs($c.MinimumOffset.Value - $v1) -lt 1e-6) ($name + ' minimum reads ' + $c.MinimumOffset.Value + ', not ' + $v1)
        Expect ([math]::Abs($c.MaximumOffset.Value - $v2) -lt 1e-6) ($name + ' maximum reads ' + $c.MaximumOffset.Value + ', not ' + $v2)
    }
    return $c
}
function OriginPoint($s) {   # the design point at the origin of a part or assembly session
    $pts = $s.DesignPoints
    for ($k = 0; $k -lt $pts.Count; $k++) {
        $p = $pts.Item($k)
        if ((Near $p.Point.X 0) -and (Near $p.Point.Y 0) -and (Near $p.Point.Z 0)) { return $p }
    }
    throw 'the design has no design point at its origin to hold a point constraint'
}
function Tgt($asm, $o, $sel) {   # a constraint target: a design plane, a design axis or the origin point of the component's part, else one of its faces
    $s = $o.DesignSession
    if (Has $sel 'plane') { return $asm.NewTargetProxy($o, $s.DesignPlanes.Item($PlaneName[[string]$sel.plane])) }
    if (Has $sel 'axis') { return $asm.NewTargetProxy($o, $s.DesignAxes.Item(([string]$sel.axis) + '-Axis')) }
    if (Has $sel 'point') { return $asm.NewTargetProxy($o, (OriginPoint $s)) }
    return $asm.NewTargetProxy($o, (SelFace $o $sel))
}
function StepVerticesMM($path) {   # every vertex of an exported STEP, in mm, read from the file itself
    $t = [IO.File]::ReadAllText($path)
    $m = [regex]::Match($t, 'SI_UNIT\(\s*(\$|\.(\w+)\.)\s*,\s*\.METRE\.\s*\)')
    if (-not $m.Success) { throw 'the exported STEP declares no meter-based length unit' }
    $pre = if ($m.Groups[2].Success) { $m.Groups[2].Value } else { '$' }
    if (-not $StepPrefixMM.ContainsKey($pre)) { throw ('the exported STEP length unit prefix ' + $pre + ' is not known') }
    $f = $StepPrefixMM[$pre]
    $pts = @{}
    foreach ($c in [regex]::Matches($t, '#(\d+)\s*=\s*CARTESIAN_POINT\(\s*''[^'']*''\s*,\s*\(([^)]*)\)\s*\)')) { $pts[$c.Groups[1].Value] = $c.Groups[2].Value }
    $list = New-Object System.Collections.ArrayList
    foreach ($v in [regex]::Matches($t, 'VERTEX_POINT\(\s*''[^'']*''\s*,\s*#(\d+)\s*\)')) {
        $xyz = @($pts[$v.Groups[1].Value] -split ',' | ForEach-Object { [double]::Parse($_.Trim(), [Globalization.CultureInfo]::InvariantCulture) * $f })
        [void]$list.Add($xyz)
    }
    if ($list.Count -eq 0) { throw 'the exported STEP has no vertices' }
    return ,$list
}
# What the exported STEP itself must show for a recipe whose geometry the API session may not have refreshed (a part configuration, an edited
# source part): levels in z where a vertex must be, and levels where none may be. The vertices of an assembly STEP are in each part's own
# frame (the placement is a separate transform), so only a part's own heights are checked here; placements are checked on the session.
function ZLevels($v) { $z = @{}; foreach ($q in $v) { $z[[string][math]::Round($q[2], 3)] = $true }; return (($z.Keys | Sort-Object { [double]$_ }) -join ', ') }
function CheckStepContent($path, $sc) {
    $v = StepVerticesMM $path
    if (Has $sc 'has_z') {
        foreach ($z in $sc.has_z) {
            $hit = 0; foreach ($q in $v) { if ([math]::Abs($q[2] - [double]$z) -lt 0.01) { $hit++ } }
            if ($hit -eq 0) { throw ('the exported STEP has no vertex at z = ' + $z + ' mm: the part change did not reach the exported geometry (vertex heights: ' + (ZLevels $v) + ')') }
        }
    }
    if (Has $sc 'no_z') {
        foreach ($z in $sc.no_z) {
            $hit = 0; foreach ($q in $v) { if ([math]::Abs($q[2] - [double]$z) -lt 0.01) { $hit++ } }
            if ($hit -ne 0) { throw ('the exported STEP still has a vertex at z = ' + $z + ' mm: the old part geometry is still there') }
        }
    }
}
function NewState($built, $subdefs, $extra, $created, $id) {
    return @{ built = $built; subdefs = $subdefs; extra = $extra; created = $created; id = $id; exact_box = $false; color = $null; placements = $null
              tree = (New-Object System.Collections.ArrayList); selections = (New-Object System.Collections.ArrayList); cons = @{}; step_check = $null; config_check = $null; asm = $null; reopened = $false; final = $true }
}

# A part file made inside an assembly recipe: the part of another design id, with named configurations that change its extrude depth.
function MirroredDesign($base) {   # the design with every x negated (a mirror across the YZ plane): its sketch entities and its fillet edges
    $copy = ConvertFrom-Json (ConvertTo-Json -InputObject $base -Depth 30 -Compress)
    foreach ($op in $copy.ops) {
        if ($op.type -eq 'sketch') {
            foreach ($e in $op.entities) {
                if ($e.type -eq 'rect_center' -or $e.type -eq 'circle') { $e.c[0] = - $e.c[0] }
                elseif ($e.type -eq 'rect_2pt') { $e.p1[0] = - $e.p1[0]; $e.p2[0] = - $e.p2[0] }
                else { throw ('a ' + $e.type + ' cannot be mirrored by the script') }
            }
        } elseif ($op.type -eq 'fillet') {
            foreach ($ed in $op.edges) { $ed.edge.through[0] = - $ed.edge.through[0] }
        } elseif ($op.type -ne 'extrude') { throw ('a ' + $op.type + ' cannot be mirrored by the script') }
    }
    return $copy
}
function BuildPartFile($pf, $state) {
    $base = $null
    foreach ($x in $DESIGNS) { if ($x.id -eq $pf.base) { $base = $x } }
    if (-not $base) { throw ('the base design ' + $pf.base + ' is not in this script') }
    if (Has $pf 'mirror') { $base = MirroredDesign $base }   # same volume and box as the base, mirrored across the YZ plane
    Stage ('build part file ' + $pf.file)
    $ps = $Root.CreateEmptyPart($pf.file, $false)
    try {
        BuildDesign $base $ps (NewState $state.built $state.subdefs $state.extra $state.created $pf.file)
        $def = $ps.ActiveConfiguration; $cfgs = @{}
        if ((Has $base 'expect') -and $base.expect -and $base.expect.volume -ne $null) {
            $pq = $ps.PhysicalProperties(2); [void]$pq.calculate()
            Expect (Within ($pq.Volume * [math]::Pow($MMPerUnit, 3)) $base.expect.volume 1e-4) ('the volume of ' + $pf.file + ' is not the base design''s ' + $base.expect.volume + ' mm3')
        }
        $pp = $ps.PhysicalProperties(2); [void]$pp.calculate(); $v0 = $pp.Volume
        foreach ($cf in $pf.configurations) {
            $cfg = $ps.Configurations.AddConfiguration($cf.name, $true)
            $cfgs[[string]$cf.name] = $cfg
            $ps.ActiveConfiguration = $cfg
            Expect ($ps.ActiveConfiguration.Name -eq $cf.name) ('configuration ' + $cf.name + ' did not become active')
            $xf = $null
            for ($k = 0; $k -lt $ps.Features.Count; $k++) { $f = $ps.Features.Item($k); if ($f.Name -like 'Extrude*') { $xf = $f } }
            if (-not $xf) { throw 'the part has no extrude to give a configuration its own depth' }
            $ps.Parameters.OpenParameterTransaction(); $xf.DepthParameter.Value = (MM $cf.extrude_depth); $ps.Parameters.CloseParameterTransaction()
            [void]$ps.RegenerateDesign($true)
            $pp = $ps.PhysicalProperties(2); [void]$pp.calculate()
            $depth0 = $null; foreach ($o0 in $base.ops) { if ($o0.type -eq 'extrude') { $depth0 = [double]$o0.distance } }
            Expect ([math]::Abs($pp.Volume / $v0 - [double]$cf.extrude_depth / $depth0) -lt 1e-6) ('configuration ' + $cf.name + ' has volume ratio ' + [math]::Round($pp.Volume / $v0, 6) + ', not ' + [math]::Round([double]$cf.extrude_depth / $depth0, 6))
            $ps.ActiveConfiguration = $def
            [void]$ps.RegenerateDesign($true)
            $pp = $ps.PhysicalProperties(2); [void]$pp.calculate()
            Expect ([math]::Abs($pp.Volume - $v0) -lt 1e-9) 'the default configuration changed when another one was made'
        }
        # the part is saved with the configuration the assembly uses ACTIVE, so the part session's geometry is the occurrence's
        if ((Has $pf 'active') -and $cfgs.ContainsKey([string]$pf.active)) {
            $ps.ActiveConfiguration = $cfgs[[string]$pf.active]
            [void]$ps.RegenerateDesign($true)
            Expect ($ps.ActiveConfiguration.Name -eq [string]$cfgs[[string]$pf.active].Name) ('configuration ' + $pf.active + ' is not the active one')
        }
        SaveDoc $ps $pf.file $false
    } finally { CloseDoc $ps }
    $path = Join-Path $OutputFolder ($pf.file + '.AD_PRT')
    if (-not (Test-Path $path)) { throw ('the part file ' + $pf.file + ' was not saved') }
    $state.built[$pf.file] = $path
    [void]$state.created.Add($pf.file)
    $script:FileDeps[$pf.file] = @($pf.file + '.AD_PRT')
    AddExtra $state ($pf.file + '.AD_PRT')
}
function BuildSubassembly($sd, $state) {
    Stage ('build subassembly ' + $sd.file)
    $sub = $Root.CreateEmptyAssembly($sd.file)
    try {
        $st = NewState $state.built $state.subdefs $state.extra $state.created $sd.file
        AsmOps $sd.ops $sub $st
        if ($st.asm) { $sub = $st.asm }
        AsmFinal $st
        SaveDoc $sub $sd.file $true
    } finally { CloseDoc $sub }
    $path = Join-Path $OutputFolder ($sd.file + '.AD_ASM')
    if (-not (Test-Path $path)) { throw ('the subassembly ' + $sd.file + ' was not saved') }
    $state.built[$sd.file] = $path
    [void]$state.created.Add($sd.file)
    $deps = @($sd.file + '.AD_ASM')
    if (Test-Path (Join-Path $OutputFolder ($sd.file + '.step'))) { $deps += ($sd.file + '.step') }
    foreach ($q in $sd.ops) { if ((Has $q 'insert') -and $script:FileDeps.ContainsKey([string]$q.insert.recipe)) { $deps += @($script:FileDeps[[string]$q.insert.recipe]) } }
    $script:FileDeps[$sd.file] = @($deps | Select-Object -Unique)
    foreach ($f in $script:FileDeps[$sd.file]) { AddExtra $state $f }
}
function AsmFinal($state) {   # after every constraint: each placed part is where the recipe says (translation to 1e-5 mm, matrix to 1e-6)
    foreach ($t in $state.tree) {
        if ($t.top.IsSuppressed) { continue }
        CheckPose $t.occ $t.want $t.r 1e-5 1e-6 ('component ' + $t.path)
    }
}

function AsmOps($ops, $asm, $state) {
    $gf = $asm.GeometryFactory; $occ = @{}; $subOf = @{}; $top = @(); $cons = $state.cons
    foreach ($op in $ops) {
        if (Has $op 'subassembly') {
            $sd = $op.subassembly
            $defs = @(); foreach ($q in $sd.ops) { if (Has $q 'insert') { $defs += $q.insert } }
            $state.subdefs[$sd.file] = $defs
            if (-not $state.built.ContainsKey($sd.file)) { BuildSubassembly $sd $state }
        } elseif (Has $op 'part_file') {
            if (-not $state.built.ContainsKey($op.part_file.file)) { BuildPartFile $op.part_file $state }
        } elseif (Has $op 'insert') {
            $i = $op.insert
            $path = $state.built[$i.recipe]
            if ($script:FileDeps.ContainsKey([string]$i.recipe)) { foreach ($f in $script:FileDeps[[string]$i.recipe]) { AddExtra $state $f } }
            if (-not $path) { throw ('component ' + $i.recipe + ' was not built in this run') }
            $want = InsertM $i
            if (Has $i 'rotate') {
                [double[]]$tm = $want; $arr = [Array]$tm
                $t = $gf.CreateTransform([ref]$arr)
            } else {
                $t = $gf.CreateTranslationTransformByXYZ($want[12], $want[13], $want[14])
            }
            $p = [string]$path
            Stage ('insert ' + $i.recipe + ' from ' + $p)
            $o = $asm.RootOccurrence.Occurrences.Add([ref]$p, $t)
            $name = InsName $i
            # read the placement back: the full 3x3 and the translation the component got must be the ones asked for
            CheckPose $o $want $true 1e-6 1e-6 ('component ' + $name)
            $occ[$name] = $o; $subOf[$name] = [string]$i.recipe
            if (Has $i 'grounded') { $o.IsAnchored = [bool]$i.grounded; Expect ($o.IsAnchored -eq [bool]$i.grounded) 'grounded' }
            if (Has $i 'flexible') { $o.IsFlexible = [bool]$i.flexible; Expect ($o.IsFlexible -eq [bool]$i.flexible) 'flexible' }
            if (Has $i 'config') {
                $cf = FindConfig $o ([string]$i.config)
                $cfgName = [string]$cf.Name   # the name Alibre gives it (the first configuration is 'Config<1>', not 'Default')
                $o.Configuration = $cf
                [void]$asm.RegenerateDesign($true)
                # the name may read back stale in this session: the saved assembly is checked after it is opened again (reopen)
                if ($o.Configuration.Name -ne $cfgName) { Say ('  occurrence configuration reads ' + $o.Configuration.Name + ', asked ' + $cfgName + ' (checked again after the reopen)') }
            }
            $rs = $true; if (Has $i 'R_scored') { $rs = [bool]$i.R_scored }
            $top += , @{ name = $name; file = [string]$i.recipe; want = $want; occ = $o; rs = $rs; config = $(if (Has $i 'config') { $cfgName } else { '' }) }
            AddTree $state $o ([string]$i.recipe) $want $name $rs $o
        } elseif (Has $op 'component') {
            $o = $occ[$op.component]
            if (Has $op 'grounded') { $o.IsAnchored = [bool]$op.grounded; Expect ($o.IsAnchored -eq [bool]$op.grounded) 'grounded' }
            if (Has $op 'visible') { $o.IsHidden = -not [bool]$op.visible; Expect ($o.IsHidden -eq (-not [bool]$op.visible)) 'visible' }
            if (Has $op 'suppressed') { $o.IsSuppressed = [bool]$op.suppressed; Expect ($o.IsSuppressed -eq [bool]$op.suppressed) 'suppressed' }
        } elseif (Has $op 'constraint') {
            $c = $op.constraint
            $oa = $null; if (Has $c.a 'component') { $oa = $occ[[string]$c.a.component] }
            $ob = $null; if (Has $c.b 'component') { $ob = $occ[[string]$c.b.component] }   # the assembly origin of a ball has no component
            $off = if (Has $c 'offset') { (MM $c.offset) } else { 0.0 }
            $script:MadeC = New-Object System.Collections.ArrayList
            switch ($c.type) {
                'mate' {
                    $fa = SelFace $oa $c.a; $fb = SelFace $ob $c.b
                    [void](AddC $asm (Proxy $asm $oa $fa) (Proxy $asm $ob $fb) 1 $off $false 'Mate')
                    $pa = WorldPlane $oa $fa; $pb = WorldPlane $ob $fb
                    Expect ([math]::Abs((Dot3 $pa[1] $pb[1]) + 1) -lt 1e-6) 'mated faces are not opposed'
                    Expect ([math]::Abs((Dot3 (Sub3 $pa[0] $pb[0]) $pb[1]) - $off) -lt 1e-5) ('mate gap is not ' + $c.offset + ' mm')
                }
                'flush' {
                    $fa = SelFace $oa $c.a; $fb = SelFace $ob $c.b
                    if (Has $c 'limit') {
                        # a slide: Align of two faces whose normal is the travel direction, reversed = false. The stored offset is the SECOND proxy's face
                        # minus the FIRST proxy's face along that normal (probed on 28.1.1). At the recipe's pose the offset is measured, the travel at that
                        # pose is the moving part's own placement along the axis, and the stored bounds are offset0 + s * (limit - travel at the pose),
                        # s = +1 when the moving part is the second proxy and -1 when it is the first.
                        $pa = WorldPlane $oa $fa; $pb = WorldPlane $ob $fb
                        $ax = @{ X = @(1,0,0); Y = @(0,1,0); Z = @(0,0,1) }[[string]$c.limit.axis]
                        $axi = @{ X = 0; Y = 1; Z = 2 }[[string]$c.limit.axis]
                        Expect ([math]::Abs((Dot3 $ax $pa[1]) - 1) -lt 1e-6 -and [math]::Abs((Dot3 $pa[1] $pb[1]) - 1) -lt 1e-6) 'the slide faces do not face the travel direction'
                        $movName = if ((Has $c.limit 'moving') -and [string]$c.limit.moving -eq 'b') { [string]$c.b.component } else { [string]$c.a.component }
                        $sgn = if ($movName -eq [string]$c.b.component) { 1.0 } else { -1.0 }
                        $tk = $null; foreach ($tp in $top) { if ($tp.name -eq $movName) { $tk = $tp.want[12 + $axi] * $MMPerUnit } }
                        if ($tk -eq $null) { throw 'the moving component of a slide is not placed' }
                        $off0 = Dot3 (Sub3 $pb[0] $pa[0]) $pa[1]
                        $b1 = $off0 + $sgn * ((MM $c.limit.min) - (MM $tk)); $b2 = $off0 + $sgn * ((MM $c.limit.max) - (MM $tk))
                        $lo = [math]::Min($b1, $b2); $hi = [math]::Max($b1, $b2)
                        Expect ($off0 -ge $lo - 1e-6 -and $off0 -le $hi + 1e-6) ('the pose is outside the slide limits (offset ' + [math]::Round($off0 * $MMPerUnit, 4) + ' mm, stored ' + [math]::Round($lo * $MMPerUnit, 4) + ' to ' + [math]::Round($hi * $MMPerUnit, 4) + ')')
                        Say ('  slide limit stored as ' + [math]::Round($lo * $MMPerUnit, 4) + ' to ' + [math]::Round($hi * $MMPerUnit, 4) + ' mm (offset at the pose ' + [math]::Round($off0 * $MMPerUnit, 4) + ')')
                        [void](AddCEx $asm (Proxy $asm $oa $fa) (Proxy $asm $ob $fb) 2 5 $lo $hi $false 'Slide' $true)
                    } else {
                        # Align with the offset flag set puts a positive offset along the faces' common outward normal
                        [void](AddC $asm (Proxy $asm $oa $fa) (Proxy $asm $ob $fb) 2 $off ($off -ne 0) 'Flush')
                        $pa = WorldPlane $oa $fa; $pb = WorldPlane $ob $fb
                        Expect ([math]::Abs((Dot3 $pa[1] $pb[1]) - 1) -lt 1e-6) 'flush faces do not face the same way'
                        Expect ([math]::Abs((Dot3 (Sub3 $pa[0] $pb[0]) $pa[1]) - $off) -lt 1e-5) ('flush offset is not ' + $c.offset + ' mm')
                    }
                }
                'angle' {
                    $fa = SelFace $oa $c.a; $fb = SelFace $ob $c.b
                    [void](AddC $asm (Proxy $asm $oa $fa) (Proxy $asm $ob $fb) 4 ([double]$c.angle * [math]::PI / 180.0) $false 'Angle')
                    $pa = WorldPlane $oa $fa; $pb = WorldPlane $ob $fb
                    $ang = [math]::Acos([math]::Max(-1.0, [math]::Min(1.0, (Dot3 $pa[1] $pb[1])))) * 180.0 / [math]::PI
                    Expect ([math]::Abs($ang - [double]$c.angle) -lt 0.01) ('angle is ' + [math]::Round($ang, 3) + ' degrees')
                }
                'angle_limit' {
                    # An Angle between two design planes (revolute about Z: mate + Z axes aligned), value phi, proven on 28.1.1: the pair (fixed ZX plane,
                    # moving YZ plane) gives a turn theta = 90 - phi, whatever the start pose. A signed range [lo, hi] inside -90..90 is therefore the
                    # bounds [90 - hi, 90 - lo] (inside 0..180). A bounded Angle bounds at most a 180 degree span, so a wider range (0..180 of A15c) is
                    # not stored: the part is built at its pose without the limit. Angle bounds cannot be read back; the final pose is checked.
                    $lo = [double]$c.limit.min; $hi = [double]$c.limit.max
                    if ($lo -ge -90 -and $hi -le 90 -and [string]$c.a.plane -eq 'YZ') {
                        $selB = [pscustomobject]@{ component = $c.b.component; plane = 'XZ' }
                        Say ('  angle limit: moving YZ plane against the fixed ZX plane, bounds ' + (90 - $hi) + ' to ' + (90 - $lo) + ' degrees for the turn ' + $lo + ' to ' + $hi)
                        [void](AddCEx $asm (Tgt $asm $oa $c.a) (Tgt $asm $ob $selB) 4 5 ((90.0 - $hi) * [math]::PI / 180.0) ((90.0 - $lo) * [math]::PI / 180.0) $false 'TurnLimit' $false)
                    } else {
                        Say ('  no rotation limit stored: an Alibre angle limit bounds at most a 180 degree span centered on a plane pair, and ' + $lo + ' to ' + $hi + ' is not one')
                    }
                }
                'axis_align' {
                    [void](AddC $asm (Tgt $asm $oa $c.a) (Tgt $asm $ob $c.b) 2 0.0 $false 'AxisAlign')
                    if ((Has $c.a 'axis') -and (Has $c.b 'axis')) {
                        # two design axes Aligned: they point the same (or the opposite) way and are one line. A design axis runs through its part's origin.
                        $ia = @{ X = 0; Y = 1; Z = 2 }[[string]$c.a.axis]; $ib = @{ X = 0; Y = 1; Z = 2 }[[string]$c.b.axis]
                        $wa = WorldM $oa; $wb = WorldM $ob
                        $da = @($wa[4*$ia], $wa[4*$ia + 1], $wa[4*$ia + 2]); $db = @($wb[4*$ib], $wb[4*$ib + 1], $wb[4*$ib + 2])
                        $gap = @(($wa[12] - $wb[12]), ($wa[13] - $wb[13]), ($wa[14] - $wb[14]))
                        $along = Dot3 $gap $db
                        $perp = [math]::Sqrt([math]::Max(0.0, (Dot3 $gap $gap) - $along * $along))
                        Expect ([math]::Abs([math]::Abs((Dot3 $da $db)) - 1) -lt 1e-6 -and $perp -lt 1e-5) ('the two ' + $c.a.axis + ' design axes are not one line')
                    }
                }
                'axis_offset' {
                    # a design axis held at a distance from a design plane, bounded: the travel of a point of the component, whatever its turn
                    [void](AddCEx $asm (Tgt $asm $oa $c.a) (Tgt $asm $ob $c.b) 1 5 (MM $c.limit.min) (MM $c.limit.max) $false 'AxisLimit' $true)
                }
                'point_mate' {
                    # a ball: the component's origin point held on the assembly's origin point; every turn about it stays free
                    $pa = Tgt $asm $oa $c.a
                    $pb = $asm.NewTargetProxy($asm.RootOccurrence, (OriginPoint $asm))
                    [void](AddC $asm $pa $pb 1 0.0 $false 'BallMate')
                    if (Has $c 'cone_limit') { Say ('  no cone limit stored: Alibre has no cone limit (the recipe asks for ' + $c.cone_limit + ' degrees); the pose is made') }
                }
                'insert' {
                    # Alibre mates faces, not edges (an edge target is refused). The end face of the pin mates to the hole's face, then the two
                    # cylinders are aligned; the plane mate has to come first (a cylinder align first leaves the pin where it was).
                    $za = $c.a.edge.through[2] / $MMPerUnit; $zb = $c.b.edge.through[2] / $MMPerUnit
                    $ea = PartExtents $oa.DesignSession; $eb = PartExtents $ob.DesignSession
                    $na = if ([math]::Abs($za - $ea[2]) -lt 1e-6) { -1 } elseif ([math]::Abs($za - $ea[5]) -lt 1e-6) { 1 } else { throw 'the insert edge is not on an end face' }
                    $nb = if ([math]::Abs($zb - $eb[2]) -lt 1e-6) { -1 } elseif ([math]::Abs($zb - $eb[5]) -lt 1e-6) { 1 } else { throw 'the insert edge is not on an end face' }
                    $fa = PlaneFaceAt $oa.DesignSession.Bodies.Item(0) $na $za; $fb = PlaneFaceAt $ob.DesignSession.Bodies.Item(0) $nb $zb
                    $ca = CylinderFaceOf $oa.DesignSession.Bodies.Item(0); $cb = CylinderFaceOf $ob.DesignSession.Bodies.Item(0)
                    [void](AddC $asm (Proxy $asm $oa $fa) (Proxy $asm $ob $fb) 1 $off $false 'InsertMate')
                    [void](AddC $asm (Proxy $asm $oa $ca) (Proxy $asm $ob $cb) 2 0.0 $false 'InsertAxis')
                    $pa = WorldPlane $oa $fa; $pb = WorldPlane $ob $fb
                    Expect ([math]::Abs((Dot3 (Sub3 $pa[0] $pb[0]) $pb[1]) - $off) -lt 1e-5) ('insert end gap is not ' + $c.offset + ' mm')
                    $xa = WorldAxis $oa $ca; $xb = WorldAxis $ob $cb
                    $cr = Sub3 $xa[0] $xb[0]; $along = Dot3 $cr $xb[1]
                    $perp = [math]::Sqrt([math]::Max(0.0, (Dot3 $cr $cr) - $along * $along))
                    Expect ([math]::Abs([math]::Abs((Dot3 $xa[1] $xb[1])) - 1) -lt 1e-6 -and $perp -lt 1e-5) 'the pin and hole axes are not the same line'
                }
                'tangent' {
                    $ca = CylinderFaceOf $oa.DesignSession.Bodies.Item(0); $fb = SelFace $ob $c.b
                    $type = if ($c.solution -eq 'outside') { 6 } else { 5 }
                    [void](AddC $asm (Proxy $asm $oa $ca) (Proxy $asm $ob $fb) $type 0.0 $false 'Tangent')
                    $xa = WorldAxis $oa $ca; $pb = WorldPlane $ob $fb
                    $sd2 = Dot3 (Sub3 $xa[0] $pb[0]) $pb[1]
                    $want2 = if ($c.solution -eq 'outside') { $xa[2] } else { -$xa[2] }
                    Expect ([math]::Abs((Dot3 $xa[1] $pb[1])) -lt 1e-6) 'the pin axis is not parallel to the face'
                    Expect ([math]::Abs($sd2 - $want2) -lt 1e-5) ('the pin axis is ' + [math]::Round($sd2 * $MMPerUnit, 3) + ' mm from the face, not ' + [math]::Round($want2 * $MMPerUnit, 3))
                }
                default { throw ('constraint ' + $c.type + ' is not scripted') }
            }
            if (Has $c 'name') { $cons[[string]$c.name] = @($script:MadeC) }
        } elseif (Has $op 'suppress_constraint') {
            $list = $cons[[string]$op.suppress_constraint]
            if (-not $list) { throw ('there is no constraint named ' + $op.suppress_constraint + ' to suppress') }
            [void]$asm.SuppressConstraints((NewCollector $list))
            foreach ($x in $list) { Expect ($x.IsSuppressed -eq $true) ('constraint ' + $op.suppress_constraint + ' is not suppressed') }
        } elseif (Has $op 'reopen') {
            # save, close and open the assembly again: a part configuration or an edited source part reaches the geometry on the open
            SaveDoc $asm $state.id $false
            CloseDoc $asm
            Stage ('reopen ' + $state.id)
            CloseAllSessions
            NoOpenSessions 'the assembly cannot be opened again'
            $asm = $Root.OpenFile([string](Join-Path $OutputFolder ($state.id + '.AD_ASM')))
            $gf = $asm.GeometryFactory
            $state.asm = $asm; $state.reopened = $true
            $occ = @{}; $state.tree.Clear(); $cons = @{}
            for ($k = 0; $k -lt $top.Count; $k++) {
                $tp = $top[$k]
                $tp.occ = $asm.RootOccurrence.Occurrences.Item($k); $occ[$tp.name] = $tp.occ
                if ($tp.config) { Expect ($tp.occ.Configuration.Name -eq $tp.config) ('part configuration ' + $tp.config + ' did not survive the save') }
                AddTree $state $tp.occ $tp.file $tp.want $tp.name $tp.rs $tp.occ
            }
            if ($state.config_check) {
                $cc = $state.config_check
                Expect ([int]$asm.Configurations.Count -eq $cc.count) ('the saved assembly has ' + $asm.Configurations.Count + ' configurations, not ' + $cc.count)
                Expect ([string]$asm.ActiveConfiguration.Name -eq $cc.active) ('the saved assembly opens with configuration ' + $asm.ActiveConfiguration.Name + ', not ' + $cc.active)
                Say ('  configurations after the reopen: ' + $asm.Configurations.Count + ', active ' + $asm.ActiveConfiguration.Name + ', second ' + $cc.alt)
            }
        } elseif (Has $op 'source_edit') {
            # the source part (a part of its own, made in this run: a copy of the file would carry P01a's document id and Alibre would load P01a
            # instead) is edited, saved and closed, every session closed, and the assembly opened again: the component follows the file
            $se = $op.source_edit; $copy = $state.built[[string]$subOf[[string]$se.component]]
            if (-not $copy) { throw 'source_edit names a component whose part was not built in this run' }
            SaveDoc $asm $state.id $false
            CloseDoc $asm
            CloseAllSessions
            NoOpenSessions 'the source part cannot be edited'
            Stage ('open the source part ' + $copy)
            $ps = $Root.OpenFile([string]$copy)
            try {
                $xf = $null
                for ($k = 0; $k -lt $ps.Features.Count; $k++) { $f = $ps.Features.Item($k); if ($f.Name -like 'Extrude*') { $xf = $f } }
                if (-not $xf) { throw 'the source part has no extrude to edit' }
                $ps.Parameters.OpenParameterTransaction(); $xf.DepthParameter.Value = (MM $se.extrude_depth); $ps.Parameters.CloseParameterTransaction()
                [void]$ps.RegenerateDesign($true)
                [void]$ps.Save()
            } finally { CloseDoc $ps }
            CloseAllSessions
            NoOpenSessions 'the assembly cannot be opened after the source edit'
            Stage ('reopen ' + $state.id + ' after the source edit')
            $asm = $Root.OpenFile([string](Join-Path $OutputFolder ($state.id + '.AD_ASM')))
            $gf = $asm.GeometryFactory
            $state.asm = $asm; $state.reopened = $true
            $occ = @{}; $state.tree.Clear(); $cons = @{}
            for ($k = 0; $k -lt $top.Count; $k++) { $tp = $top[$k]; $tp.occ = $asm.RootOccurrence.Occurrences.Item($k); $occ[$tp.name] = $tp.occ }
            # the edited component is now taller: its own extents show it (the exported STEP is checked as well); the others are where they were
            $lo = $null; $hi = $null; $occ[[string]$se.component].GetExtents([ref]$lo, [ref]$hi)
            # the occurrence extents may not follow the edited file in the open session: log them, and let the exported STEP decide (step_check)
            Say ('  edited component extents read ' + [math]::Round($hi.Z * $MMPerUnit, 4) + ' mm high; recipe ' + $se.extrude_depth)
            foreach ($tp in $top) { AddTree $state $tp.occ $tp.file $tp.want $tp.name $tp.rs $tp.occ }
        } elseif (Has $op 'configuration') {
            # a second assembly configuration, made and left inactive: the first (master) configuration is active again afterwards. A suppression asked
            # for in it is tried (set while it is active) and must not show in the master: Alibre keeps one IsSuppressed flag per occurrence (probed), so
            # a recipe that asks for it fails here by name instead of writing a file whose master configuration lost the component.
            $cf = $op.configuration
            Stage ('assembly configuration ' + $cf.name)
            $masterName = [string]$asm.ActiveConfiguration.Name; $master = $asm.ActiveConfiguration
            $n0 = [int]$asm.Configurations.Count
            $alt = $asm.Configurations.AddConfiguration([string]$cf.name, $true)
            Expect ([int]$asm.Configurations.Count -eq $n0 + 1) ('the assembly has ' + $asm.Configurations.Count + ' configurations, not ' + ($n0 + 1))
            $found = $false; for ($k = 0; $k -lt $asm.Configurations.Count; $k++) { if ([string]$asm.Configurations.Item($k).Name -eq [string]$cf.name) { $found = $true } }
            Expect $found ('the assembly has no configuration named ' + $cf.name)
            if (Has $cf 'suppress') {
                $asm.ActiveConfiguration = $alt
                foreach ($sn in $cf.suppress) { $occ[[string]$sn].IsSuppressed = $true }
            }
            $asm.ActiveConfiguration = $master
            Expect ([string]$asm.ActiveConfiguration.Name -eq $masterName) ('the first configuration ' + $masterName + ' is not active again')
            foreach ($k in $occ.Keys) { Expect (-not $occ[$k].IsSuppressed) ('component ' + $k + ' is suppressed in the first configuration too: Alibre keeps one suppression flag per component') }
            $state.config_check = @{ count = $n0 + 1; active = $masterName; alt = [string]$cf.name }
        } elseif (Has $op 'step_check') {
            $state.step_check = $op.step_check
        } elseif ($op.type -eq 'app_specific' -and $op.op -eq 'appearance') {
            $rgb = $Rgb[[string]$op.params.color]
            $o = $occ[$op.params.target.component]
            $o.Color = [int]$rgb
            Expect (($o.Color -band 0xFFFFFF) -eq $rgb) 'component color did not stick'
            $state.color = $rgb
        } else { throw 'this assembly step is not scripted' }
    }
    $state.occ = $occ
    $state.asm = if ($state.reopened) { $asm } else { $null }
}

function BuildAssembly($d, $asm, $state) {
    AsmOps $d.ops $asm $state
    if ($state.final) { AsmFinal $state }   # A11 and up only: their insert placement is the pose the answer key states; a constraint of A01 to A10 legitimately moves a part
    # a final solved-state record: every component's bounding box
    $boxes = @()
    foreach ($k in ($state.occ.Keys | Sort-Object)) {
        $lo = $null; $hi = $null; $state.occ[$k].GetExtents([ref]$lo, [ref]$hi)
        $boxes += ($k + '=' + (@(($lo.X* $MMPerUnit), ($lo.Y* $MMPerUnit), ($lo.Z* $MMPerUnit), ($hi.X* $MMPerUnit), ($hi.Y* $MMPerUnit), ($hi.Z* $MMPerUnit)) | ForEach-Object { [math]::Round($_, 3) }) -join ',')
    }
    $state.placements = $boxes
}


# Independent size check on the exported STEP: its declared length unit and the box of its vertices, in mm, read from the file
# itself, so a unit error in this script cannot cancel out the way it would between the API's own volume and extents.
$StepPrefixMM = @{ '$' = 1000.0; 'DECI' = 100.0; 'CENTI' = 10.0; 'MILLI' = 1.0; 'MICRO' = 0.001 }
function StepVertexBoxMM($path) {
    $v = StepVerticesMM $path
    $mn = @(1e300, 1e300, 1e300); $mx = @(-1e300, -1e300, -1e300)
    foreach ($xyz in $v) {
        for ($k = 0; $k -lt 3; $k++) { if ($xyz[$k] -lt $mn[$k]) { $mn[$k] = $xyz[$k] }; if ($xyz[$k] -gt $mx[$k]) { $mx[$k] = $xyz[$k] } }
    }
    return @($mn[0], $mn[1], $mn[2], $mx[0], $mx[1], $mx[2])
}
# Every vertex of the STEP must lie in the measured box, and the widest vertex span must reach a fifth of the box's widest side
# (a cylinder's only vertices are on its seam, so a full-box test would be wrong): a body at the wrong scale (a factor of 10 or
# more) fails one of the two.
function CheckStepSize($path, $box) {
    $sb = StepVertexBoxMM $path
    for ($k = 0; $k -lt 3; $k++) {
        if ($sb[$k] -lt $box[$k] - 0.01 -or $sb[$k+3] -gt $box[$k+3] + 0.01) { throw ('the exported STEP reaches outside the measured box: ' + (($sb | ForEach-Object { [math]::Round($_, 3) }) -join ',') + ' mm') }
    }
    $dv = [math]::Max([math]::Max($sb[3] - $sb[0], $sb[4] - $sb[1]), $sb[5] - $sb[2])
    $db = [math]::Max([math]::Max($box[3] - $box[0], $box[4] - $box[1]), $box[5] - $box[2])
    if ($dv -lt 0.2 * $db) { throw ('the exported STEP vertices span ' + [math]::Round($dv, 3) + ' mm, the measured box ' + [math]::Round($db, 3) + ' mm: wrong scale') }
    return $sb
}
function Within($got, $want, $rel) { [math]::Abs($got - $want) -le [math]::Max($rel * [math]::Abs($want), 1e-9) }
$results = @()
$built = @{}
$sw = [Diagnostics.Stopwatch]::StartNew()
# -Only: the named designs and, recursively, every design they place (found by name among their ops)
$wanted = $null
if ($Only.Trim()) {
    $byId = @{}; foreach ($x in $DESIGNS) { $byId[$x.id.ToLower()] = $x }
    $wanted = @{}; $queue = New-Object System.Collections.Queue
    foreach ($n in ($Only -split '[,; ]+' | Where-Object { $_ })) {
        if (-not $byId.ContainsKey($n.ToLower())) { throw ('-Only names ' + $n + ', which is not a recipe id of this script') }
        $queue.Enqueue($n.ToLower())
    }
    while ($queue.Count) {
        $n = $queue.Dequeue()
        if ($wanted.ContainsKey($n)) { continue }
        $wanted[$n] = $true
        foreach ($m in [regex]::Matches((ConvertTo-Json -InputObject $byId[$n].ops -Depth 30 -Compress), '"(?:recipe|base)":"([A-Za-z0-9]+)"')) {
            if ($byId.ContainsKey($m.Groups[1].Value.ToLower())) { $queue.Enqueue($m.Groups[1].Value.ToLower()) }
        }
    }
    Say ('-Only: building ' + (($wanted.Keys | Sort-Object) -join ', '))
}
foreach ($d in $DESIGNS) {
    if ($wanted -and -not $wanted.ContainsKey($d.id.ToLower())) { continue }
    $row = [ordered]@{ id = $d.id; status = 'ok'; error = ''; files = @(); app = 'Alibre Design'; version = $ver; builder = $BUILDER_VERSION; seconds = 0 }
    if ($d.PSObject.Properties.Name -contains 'not_scripted') {
        $row.status = 'not_scripted'; $row.error = $d.not_scripted; $results += [pscustomobject]$row; Say ('recipe=' + $d.id + ' not_scripted'); continue
    }
    $t0 = $sw.Elapsed.TotalSeconds
    $ses = $null
    $state = NewState $built @{} (New-Object System.Collections.ArrayList) (New-Object System.Collections.ArrayList) $d.id
    $state.final = ($d.id -match '^A(1[1-9]|2[0-6])[a-z]$')
    try {
        $script:Stage = ''
        Say ('recipe=' + $d.id + ' step=build')
        $isAsm = ($d.ops[0].type -eq 'assembly')
        if ($isAsm) { $ses = $Root.CreateEmptyAssembly($d.id) } else { $ses = $Root.CreateEmptyPart($d.id, $false) }
        if ($isAsm) { BuildAssembly $d $ses $state; if ($state.asm) { $ses = $state.asm } } else { BuildDesign $d $ses $state }
        if (-not $isAsm) {
            $pp = $ses.PhysicalProperties(2); [void]$pp.calculate()
            $vol = $pp.Volume * [math]::Pow($MMPerUnit, 3)
            $lo = $null; $hi = $null; $pp.GetExtents([ref]$lo, [ref]$hi)
            $box = @(($lo.X* $MMPerUnit), ($lo.Y* $MMPerUnit), ($lo.Z* $MMPerUnit), ($hi.X* $MMPerUnit), ($hi.Y* $MMPerUnit), ($hi.Z* $MMPerUnit))
            if ($state.exact_box) { $eb = ExactBox $ses; $box = @($eb | ForEach-Object { $_ * $MMPerUnit }) }
            $row.volume_mm3 = [math]::Round($vol, 3); $row.bbox_mm = @($box | ForEach-Object { [math]::Round($_, 4) })
            $ex = $d.expect
            if ($ex -and $ex.volume -ne $null -and -not (Within $vol $ex.volume 1e-4)) { throw ('volume ' + [math]::Round($vol, 3) + ' does not match the expected ' + $ex.volume) }
            if ($ex -and $ex.bbox) {
                for ($k = 0; $k -lt 6; $k++) {
                    $w = $ex.bbox[[int][math]::Floor($k / 3)][$k % 3]
                    if ($w -ne $null -and [math]::Abs($box[$k] - $w) -gt 0.01) { throw ('bounding box ' + (($box | ForEach-Object { [math]::Round($_, 3) }) -join ',') + ' does not match the expected bounding box') }
                }
            }
            if ($ex -and $ex.size) {
                for ($k = 0; $k -lt 3; $k++) { if ([math]::Abs(($box[$k+3] - $box[$k]) - $ex.size[$k]) -gt 0.01) { throw ('size does not match the expected ' + ($ex.size -join 'x')) } }
            }
            if ($ex -and $ex.selections) {
                # the picks the recipe records (by geometry) are the picks the script made: same feature, same kind, same order
                $want = @($ex.selections); $got = @($state.selections)
                if ($want.Count -ne $got.Count) { throw ('the recipe records ' + $want.Count + ' selections, the script made ' + $got.Count) }
                for ($k = 0; $k -lt $want.Count; $k++) {
                    if ($want[$k].feature -ne $got[$k].feature -or $want[$k].kind -ne $got[$k].kind -or [int]$want[$k].step -ne [int]$got[$k].step) { throw ('selection ' + $k + ' is ' + $got[$k].feature + ' ' + $got[$k].kind + ', the recipe records ' + $want[$k].feature + ' ' + $want[$k].kind) }
                    if ($got[$k].kind -eq 'fillet_edges' -and @($want[$k].edges).Count -ne @($got[$k].edges_read).Count) { throw ('selection ' + $got[$k].feature + ' picked ' + @($got[$k].edges_read).Count + ' edges, the recipe records ' + @($want[$k].edges).Count) }
                }
            }
            if ($state.color -ne $null) {
                $fc = $ses.Features.Item(0).FaceColor
                if (($fc -band 0xFFFFFF) -ne $state.color -or ($ses.Color -band 0xFFFFFF) -ne $state.color) { throw 'the part color read back differs from the color set' }
                $row.color_rgb = ('{0:X6}' -f $state.color)
            }
            if ($state.selections.Count) { $row.selections = @($state.selections) }
        } else { $row.placements = $state.placements }
        $ses.DesignProperties.Number = ''; $ses.DesignProperties.Description = ''
        $dest = $OutputFolder
        if ($state.reopened) { [void]$ses.Save() } else { $ses.SaveAs([ref]$dest, $d.id) }
        $stp = Join-Path $OutputFolder ($d.id + '.stp')
        $ses.ExportAP214((Join-Path $OutputFolder $d.id))   # Alibre appends .stp
        if (-not (Test-Path $stp)) { throw 'STEP export wrote no file' }
        Move-Item $stp (Join-Path $OutputFolder ($d.id + '.step'))
        NeutralStepHeader (Join-Path $OutputFolder ($d.id + '.step')) ($d.id + '.step')
        if (-not $isAsm) { $row.step_bbox_mm = @(CheckStepSize (Join-Path $OutputFolder ($d.id + '.step')) $box | ForEach-Object { [math]::Round($_, 4) }) }
        if ($isAsm -and $state.step_check) { CheckStepContent (Join-Path $OutputFolder ($d.id + '.step')) $state.step_check }
        $row.files = @(Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $d.id -or $_.Name -like ($d.id + '.*') } | ForEach-Object { $_.Name })
        $row.files += @($state.extra | Where-Object { $_ -notin $row.files })
        $saved = @(Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $d.id -and $_.Extension -like '.AD_*' })
        if ($saved.Count -eq 1) { $built[$d.id] = $saved[0].FullName }
    } catch {
        $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
        $line = ''; $lno = 0
        try { $lno = $_.InvocationInfo.ScriptLineNumber; $line = ([string]$_.InvocationInfo.Line).Trim() } catch { }
        $row.status = 'failed'
        $row.error = ($e.Message + ' [HRESULT 0x' + ('{0:X8}' -f [int]$e.HResult) + ', script line ' + $lno + ': ' + $line + ', last stage: ' + $script:Stage + ']')
    } finally {
        if ($ses) { try { $ses.Close($false) } catch { } }
    }
    # privacy: once the documents are closed, no kept file may carry the profile path, the user name or OneDrive, raw or compressed
    if ($row.status -eq 'ok') {
        foreach ($fn in $row.files) {
            $fp = Join-Path $OutputFolder $fn
            if (-not (Test-Path $fp)) { continue }
            $hit = ScanHit $fp
            if ($hit) { $row.status = 'failed'; $row.error = ('privacy check: ' + $fn + ' contains ' + $hit + '; its files were removed'); break }
        }
    }
    if ($row.status -eq 'failed') {
        # a design that fails a check after saving leaves nothing behind (only the files this run wrote for this id)
        Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $d.id } | ForEach-Object { [void](Purge $_.FullName) }
        $built.Remove($d.id)
        # and the subassembly / part files this design built itself (never the ones an earlier design built)
        foreach ($cn in @($state.created)) {
            Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $cn } | ForEach-Object { [void](Purge $_.FullName) }
            $built.Remove($cn); $script:FileDeps.Remove($cn)
        }
    }
    $row.seconds = [math]::Round($sw.Elapsed.TotalSeconds - $t0, 1)
    Say ('recipe=' + $d.id + ' ' + $row.status + $(if ($row.error) { ': ' + $row.error } else { '' }))
    $results += [pscustomobject]$row
}
$ResultsPath = Join-Path $OutputFolder 'results.json'
function WriteResults() { [IO.File]::WriteAllText($ResultsPath, (Scrub (ConvertTo-Json -InputObject @($results) -Depth 6)), $Utf8) }
WriteResults
# Privacy sweep: every file in the run folder, listed by a row or not (a partial export, a temporary file, the log itself)
$sweep = SweepFolder $OutputFolder $results
foreach ($x in $sweep.removed) { Say ('privacy sweep: removed ' + $x) }
WriteResults
$pidsAfter = @(Get-Process -Name 'Alibre Design' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
Say ('done: ' + (@($results | Where-Object { $_.status -eq 'ok' }).Count) + ' ok, ' + (@($results | Where-Object { $_.status -eq 'failed' }).Count) + ' failed, ' + (@($results | Where-Object { $_.status -eq 'not_scripted' }).Count) + ' not scripted; Alibre windows before/after: ' + $pidsBefore.Count + '/' + $pidsAfter.Count)
# and once more after the last log line, so the log and results.json are checked as they will be zipped
$last = SweepFolder $OutputFolder $results
$script:Swept = $true
$stuck = @($sweep.stuck) + @($last.stuck | Where-Object { @($sweep.stuck) -notcontains $_ })
if ($stuck.Count) {
    Write-Host ('Privacy: ' + $stuck.Count + ' file(s) in the output folder hold a private path and could not be removed (' + ($stuck -join ', ') + '). No zip was made; delete the output folder, do not send it.') -ForegroundColor Red
    exit 1
}
# The run folder goes into one zip next to it, to send as it is.
# Entries are written one by one with '/' separators: ZipFile.CreateFromDirectory on .NET Framework writes '\', which the zip
# format does not allow (unzip on Linux and macOS then sees one flat file name).
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$run = (Resolve-Path $OutputFolder).Path.TrimEnd('\')
$zip = $run + '.zip'
if (-not (Test-Path $zip)) {
    $top = Split-Path $run -Leaf
    $za = [IO.Compression.ZipFile]::Open($zip, [IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($f in (Get-ChildItem $run -File -Recurse)) {
            $rel = $f.FullName.Substring($run.Length + 1).Replace('\', '/')
            [void][IO.Compression.ZipFileExtensions]::CreateEntryFromFile($za, $f.FullName, ($top + '/' + $rel), [IO.Compression.CompressionLevel]::Optimal)
        }
    } finally { $za.Dispose() }
}
$okN = @($results | Where-Object { $_.status -eq 'ok' }).Count; $nsN = @($results | Where-Object { $_.status -eq 'not_scripted' }).Count
Write-Output ('Output folder: ' + $run)
Write-Output ([string]$results.Count + ' recipes: ' + $okN + ' built, ' + ($results.Count - $okN - $nsN) + ' failed, ' + $nsN + ' not scripted (details in FixtureBuilder.log).')
Write-Output 'Next: send this zip to Dutchy in a Discord direct message:'
Write-Output $zip
# A person at a console gets the zip selected in Explorer; FIXTURE_UNATTENDED=1, a redirected or a scheduled run never opens a window.
if ($env:FIXTURE_UNATTENDED -ne '1' -and [Environment]::UserInteractive -and -not [Console]::IsOutputRedirected -and -not [Console]::IsInputRedirected) {
    try { Start-Process -FilePath 'explorer.exe' -ArgumentList ('/select,"' + $zip + '"') } catch { }
}
} finally { CrashSweep }
