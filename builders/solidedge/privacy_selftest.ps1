# privacy_selftest.ps1: runs the privacy code of build_solidedge.ps1 on made-up files. It compiles the builder's own VB
# module (the builder and its host, SolidEdgeFixtureHost, the same code FixtureBuilder-SolidEdge.exe runs) from the script
# and calls the host. Needs Windows PowerShell 5.1 and .NET 4.x, no Solid Edge. Prints one line per check and exits 1 when
# any fails. Usage:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File privacy_selftest.ps1 [-Builder <path of build_solidedge.ps1>]
param([string]$Builder = (Join-Path $PSScriptRoot '..\dist\solidedge\build_solidedge.ps1'))
$ErrorActionPreference = 'Stop'
$text = [IO.File]::ReadAllText($Builder)
$v = $text.IndexOf("`$source = @'")
$w = $text.IndexOf("`n'@", $v)
if ($v -lt 0 -or $w -lt $v) { throw 'the builder module was not found' }
if (-not ('SolidEdgeFixtureHost' -as [type])) {
    Add-Type -TypeDefinition $text.Substring($v + 13, $w - $v - 13) -Language VisualBasic -ReferencedAssemblies 'System.dll','System.Core.dll','Microsoft.VisualBasic.dll','System.Web.Extensions.dll','System.IO.Compression.dll','System.IO.Compression.FileSystem.dll'
}
Add-Type -AssemblyName System.Web.Extensions
# The checks below were written against the earlier PowerShell host; these names now call the VB host.
function Get-PrivatePattern { return [SolidEdgeFixtureBuilder]::PrivatePatternText() }
function Get-NamePattern { return [SolidEdgeFixtureHost]::NamePattern() }
function Hide-PrivatePath([string]$text, [switch]$Json) { return [SolidEdgeFixtureHost]::HidePrivatePath($text, [bool]$Json) }
function Test-PrivateText([string]$text, [switch]$Json) { return [SolidEdgeFixtureHost]::TestPrivateText($text, [bool]$Json) }
function Test-BuildFolder([string]$folder) { return [SolidEdgeFixtureHost]::BuildFolderProblem($folder) }
function Test-PrivateBytes([byte[]]$bytes, [string]$names = '') { return [SolidEdgeFixtureBuilder]::PrivateInBytes($bytes, $names) }
function Invoke-PrivacySweep([string]$run) { [SolidEdgeFixtureHost]::PrivacySweep($run) }
function Update-PrivacyResults([string]$run) { [SolidEdgeFixtureHost]::UpdatePrivacyResults($run) }

$script:failures = 0
function Check([string]$name, [bool]$ok) {
    if ($ok) { Write-Output ('PASS ' + $name) } else { Write-Output ('FAIL ' + $name); $script:failures++ }
}
$realUser = $env:USERNAME
$env:USERNAME = 'jdoezz'   # a made-up account name; restored at the end
$latin = [Text.Encoding]::GetEncoding(28591)
function Deflate([byte[]]$data) {
    $ms = New-Object IO.MemoryStream
    $z = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionMode]::Compress, $true)
    $z.Write($data, 0, $data.Length); $z.Dispose()
    return $ms.ToArray()
}

# 0. The host is the builder's own: one pattern, the neutral root under Public.
Check 'host loaded from the builder' ((Get-PrivatePattern).Length -gt 20 -and [SolidEdgeFixtureHost]::PublicRoot().EndsWith('\FixtureOut'))

# 1. Where the builder builds: straight in a folder under C:\Users\Public that names no one, else in C:\Users\Public\FixtureOut.
Check 'build in C:\Users\Public\FixtureOut' (-not (Test-BuildFolder 'C:\Users\Public\FixtureOut'))
Check 'not in C:\Users\<name>\Documents' ([bool](Test-BuildFolder 'C:\Users\someone\Documents\FixtureOut'))
Check 'not in an 8.3 user folder' ([bool](Test-BuildFolder 'C:\Users\JOSEPE~1\out'))
Check 'not in a custom folder (D:\Acme\out)' ([bool](Test-BuildFolder 'D:\Acme\out'))
Check 'not in a Public folder holding the user name' ([bool](Test-BuildFolder 'C:\Users\Public\jdoezz-work'))
Check 'not on a share' ([bool](Test-BuildFolder '\\server\Users\someone\out'))

# 2. The pattern: exemptions end at any delimiter; user folders without a drive; Cyrillic names.
Check 'quoted C:\Users\Public is exempt' (-not ('"C:\Users\Public"; C:\Users\Public x' -match (Get-PrivatePattern)))
Check 'C:\Users\Shared and Default are exempt' (-not ('C:\Users\Shared\x C:\Users\Default\y' -match (Get-PrivatePattern)))
Check 'a share''s \Users\<name> matches' ('\\server\Users\someone\x' -match (Get-PrivatePattern))
$cyr = -join ([char[]](0x0418, 0x0432, 0x0430, 0x043D))   # a Cyrillic name, built from code points (the file stays ASCII)
Check 'a Cyrillic user folder matches' (('C:\Users\' + $cyr + '\x') -match (Get-PrivatePattern))
Check 'scan: a Cyrillic user folder in UTF-8 bytes' ([bool](Test-PrivateBytes ([Text.Encoding]::UTF8.GetBytes('C:\Users\' + $cyr + '\x'))))

# 3. Console and log text.
$shown = Hide-PrivatePath ("Exception at C:\Users\someone\OneDrive - Acme Corp\Documents\x.ps1:3`r`nfolder D:\jdoezz-work\out, see C:\Users\JOSEPE~1. on " + $env:COMPUTERNAME)
Check 'console: no user folder' ($shown -notmatch '(?i)users\\(someone|JOSEPE)')
Check 'console: the OneDrive company name goes with the path' ($shown -notmatch '(?i)Acme')
Check 'console: no user name' ($shown -notmatch '(?i)jdoezz')
Check 'console: no computer name' ($env:COMPUTERNAME.Length -lt 3 -or $shown.IndexOf($env:COMPUTERNAME, [StringComparison]::OrdinalIgnoreCase) -lt 0)
Check 'words that contain the name survive' ((Hide-PrivatePath 'Array of jdoezzle') -eq 'Array of jdoezzle')
Check 'path tail: the last segment with a space goes' ((Hide-PrivatePath 'see C:\Users\bob\Dropbox (Acme Corp). next') -notmatch '(?i)Acme|bob')
Check 'path tail: a file name with a space goes' ((Hide-PrivatePath 'C:\Users\bob\My Part.x') -eq '%USERPROFILE%')
Check 'path tail: a long name component goes whole' ((Hide-PrivatePath ('C:\Users\' + ('x' * 90) + 'TAILWORD\y')) -notmatch 'TAILWORD')
Check 'share: the prefix and its tail go' ((Hide-PrivatePath 'open \\srv\share\Acme Corp\x.par now') -notmatch '(?i)srv|share\\|Acme')
Check 'Public.<x> and Shared.<x> are not exempt' (('C:\Users\Public.ACME\x' -match (Get-PrivatePattern)) -and ('C:\Users\Shared.ACME\x' -match (Get-PrivatePattern)))
Check 'Public paths stay' ((Hide-PrivatePath 'C:\Users\Public\FixtureOut') -eq 'C:\Users\Public\FixtureOut')
$env:USERNAME = 'status'
$json = '{"status":"ok","files":["D:\\status\\x.par"]}'
$clean = Hide-PrivatePath $json -Json
Check 'JSON: a key equal to the user name survives' ($clean.StartsWith('{"status":"ok"'))
Check 'JSON: the name inside a path is hidden' ($clean -match '<private>' -and -not (Test-PrivateText $clean -Json))
$env:USERNAME = 'jdoezz'

# 4. The byte scan (VB), including compressed streams.
$names = Get-NamePattern
foreach ($shape in @(@('at the start of a file', 'jdoezz wrote'), @('after a tab', "x`tjdoezz"), @('inside ["...]', '["jdoezz"]'), @('alone on a line', "a`r`njdoezz`r`nb"))) {
    Check ('names: ' + $shape[0] + ', UTF-8') ([bool](Test-PrivateBytes ([Text.Encoding]::UTF8.GetBytes($shape[1])) $names))
    Check ('names: ' + $shape[0] + ', UTF-16 odd offset') ([bool](Test-PrivateBytes ([byte[]](@(1) + [Text.Encoding]::Unicode.GetBytes($shape[1]))) $names))
}
Check 'names: after a binary length byte' ([bool](Test-PrivateBytes ([byte[]](@(0, 6) + $latin.GetBytes('jdoezz'))) $names))
Check 'names: not inside a longer word' (-not (Test-PrivateBytes ($latin.GetBytes('xjdoezzy jdoezz2')) $names))
# A short (3-letter) name, the shared rule of privacy_runtime.py: only with printable text around it. The D01e bytes are the
# real 90 bytes around the chance hit in a Solid Edge 2026 PDF stream, with the name bytes replaced by the made-up 'Jdo'.
$env:USERNAME = 'jdo'
$short = [SolidEdgeFixtureHost]::BytesNamePattern()
Check 'short name: in text' ([bool](Test-PrivateBytes ($latin.GetBytes("saved by Jdo`r`n")) $short))
Check 'short name: in UTF-16 text' ([bool](Test-PrivateBytes ([Text.Encoding]::Unicode.GetBytes('saved by Jdo now')) $short))
Check 'short name: between binary bytes is not a name' (-not (Test-PrivateBytes ([byte[]](0x92, 0xCE, 0x4A, 0x64, 0x6F, 0x3C, 0xF6)) $short))
$d01e = [byte[]]@(for ($k = 0; $k -lt 180; $k += 2) { [Convert]::ToByte('336cdef872a5c82365d5add6dc03ed606a35817edd7592337b6512da4ec98fd7e414919ea7be9806866ae000c5b16758383e838d9edb5d5bdb3892ce4a646f3cf6a6f865799f2a5fdc39848af6e192573db05f5d3500d4906490644322'.Substring($k, 2), 16) })
Check 'short name: the D01e stream bytes pass' (-not (Test-PrivateBytes $d01e $short))
Check 'short name: logs keep the strict pattern' ([bool]([Text.RegularExpressions.Regex]::IsMatch('x:Jdo', (Get-NamePattern))))
$env:USERNAME = 'jdoezz'
Check 'long name: the byte pattern still finds it after a length byte' ([bool](Test-PrivateBytes ([byte[]](@(0, 6) + $latin.GetBytes('jdoezz'))) ([SolidEdgeFixtureHost]::BytesNamePattern())))
$path = 'C:\Users\someone\Documents\P01a.par'
Check 'scan: plain UTF-16 at an odd offset' ([bool](Test-PrivateBytes ([byte[]](@(7) + [Text.Encoding]::Unicode.GetBytes($path)))))
$z = Deflate ([Text.Encoding]::Unicode.GetBytes($path))
Check 'scan: a zlib stream' ([bool](Test-PrivateBytes ([byte[]](@(1, 2, 3, 0x78, 0x9C) + $z))))
$gz = New-Object IO.MemoryStream; $g = New-Object IO.Compression.GZipStream($gz, [IO.Compression.CompressionMode]::Compress, $true); $raw = $latin.GetBytes($path); $g.Write($raw, 0, $raw.Length); $g.Dispose()
Check 'scan: a gzip member' ([bool](Test-PrivateBytes ([byte[]](@(9, 9) + $gz.ToArray()))))
$zipFile = [IO.Path]::Combine($env:PUBLIC, 'privacy-selftest-' + [Guid]::NewGuid().ToString('N') + '.zip')
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$za = [IO.Compression.ZipFile]::Open($zipFile, 'Create'); $e = $za.CreateEntry('a.txt'); $s = $e.Open(); $s.Write($raw, 0, $raw.Length); $s.Dispose(); $za.Dispose()
Check 'scan: a zip entry' ([bool](Test-PrivateBytes ([IO.File]::ReadAllBytes($zipFile))))
[IO.File]::Delete($zipFile)
# A tiny valid deflate block (03 00, an empty fixed-Huffman final block) right before a real stream: every offset is tried,
# nothing is skipped after a short decode, so the stream behind it is still found (the fixtures reference scanner's gap).
Check 'scan: a real stream right behind a tiny valid deflate block' ([bool](Test-PrivateBytes ([byte[]](@(0x78, 0x9C, 0x03, 0x00, 0x78, 0x9C) + $z))))
Check 'scan: a compressed Public path is clean' (-not (Test-PrivateBytes ([byte[]](@(0x78, 0x9C) + (Deflate ($latin.GetBytes('C:\Users\Public\FixtureOut\x.par')))))))

# 5. The sweep, on a made-up run folder.
$run = Join-Path $env:PUBLIC ('privacy-selftest-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory((Join-Path $run 'sub'))
$t0 = [DateTime]::UtcNow
[IO.File]::WriteAllBytes((Join-Path $run 'A01a.asm'), [byte[]](@(0, 1, 2) + [Text.Encoding]::Unicode.GetBytes('C:\Users\someone\Documents\P01a.par')))
[IO.File]::WriteAllBytes((Join-Path $run 'sub\A12-sub.asm'), $latin.GetBytes('link C:/Users/someone/x.par'))
[IO.File]::WriteAllBytes((Join-Path $run 'P02a.par'), $latin.GetBytes('clean C:\Users\Public\FixtureOut\P02a.par'))
[IO.File]::WriteAllBytes((Join-Path $run 'F01a.par'), [byte[]](@(7) + [Text.Encoding]::Unicode.GetBytes('\Users\someone\x.par')))
[IO.File]::WriteAllBytes((Join-Path $run 'S01a.par'), [byte[]](@(0x78, 0x9C) + (Deflate ($latin.GetBytes('C:\Users\someone\x')))))
$step = "ISO-10303-21;`r`nHEADER;`r`nFILE_DESCRIPTION((''),'2;1');`r`nFILE_NAME('D:\\Acme Corp\\out\\P02a.step','2026-11-25T10:00:00',`r`n('jdoezz'),('Acme Corp'),'ST-DEVELOPER','Solid Edge','Acme');`r`nFILE_SCHEMA(('AUTOMOTIVE_DESIGN'));`r`nENDSEC;`r`nDATA;`r`nENDSEC;`r`nEND-ISO-10303-21;`r`n"
[IO.File]::WriteAllBytes((Join-Path $run 'P02a.step'), $latin.GetBytes($step))
# the shape Solid Edge 2026 writes: a comment before each field
$seStep = "ISO-10303-21;`r`nHEADER;`r`n/* Generated by software containing ST-Developer */`r`nFILE_DESCRIPTION(`r`n/* description */ ('Unknown'),`r`n/* implementation_level */ '2;1');`r`n`r`nFILE_NAME(`r`n/* name */ 'D:\\Acme Corp\\P01a',`r`n/* time_stamp */ '2026-11-25T20:40:15-05:00',`r`n/* author */ ('jdoezz'),`r`n/* organization */ ('Acme Corp'),`r`n/* preprocessor_version */ 'ST-DEVELOPER v20',`r`n/* originating_system */ 'Solid Edge',`r`n/* authorisation */ 'Acme');`r`n`r`nFILE_SCHEMA (('AUTOMOTIVE_DESIGN {1 0 10303 214 3 1 1}'));`r`nENDSEC;`r`nDATA;`r`nENDSEC;`r`nEND-ISO-10303-21;`r`n"
[IO.File]::WriteAllBytes((Join-Path $run 'P01a.step'), $latin.GetBytes($seStep))
[IO.File]::WriteAllBytes((Join-Path $run 'A01a.log'), $latin.GetBytes("Source File: C:\Users\someone\OneDrive - Acme Corp\A01a.step`r`nUser: jdoezz`r`n"))
[IO.File]::WriteAllBytes((Join-Path $run 'P01a.log'), [byte[]]([Text.Encoding]::Unicode.GetPreamble() + [Text.Encoding]::Unicode.GetBytes('Source File: C:\Users\someone\P01a.step')))
[IO.File]::WriteAllBytes((Join-Path $run 'P03a.par'), $latin.GetBytes('locked C:\Users\someone\x'))
[IO.File]::WriteAllBytes((Join-Path $run 'stray.xyz'), [Text.Encoding]::Unicode.GetBytes('saved by jdoezz'))
[IO.File]::WriteAllBytes((Join-Path $run 'D01a.dxf'), $latin.GetBytes("  9`r`n`$LASTSAVEDBY`r`n  1`r`njdoezz`r`n  0`r`nEOF`r`n"))
[IO.File]::WriteAllBytes((Join-Path $run 'P04a.par'), [Text.Encoding]::Unicode.GetBytes('Last Author jdoezz'))   # a native: names expected, no path
$rows = @(
    @{ id = 'A01a'; status = 'ok'; files = @('A01a.asm', 'A01a.step'); started_utc = $t0.AddSeconds(-60).ToString('o'); seconds = 1.0 },
    @{ id = 'A12a'; status = 'ok'; files = @('A12a.asm'); started_utc = $t0.AddSeconds(-1).ToString('o'); seconds = 30.0 },
    @{ id = 'P02a'; status = 'ok'; files = @('P02a.par', 'P02a.step'); started_utc = $t0.AddSeconds(-120).ToString('o'); seconds = 1.0 },
    @{ id = 'P03a'; status = 'ok'; files = @('P03a.par'); started_utc = $t0.AddSeconds(-180).ToString('o'); seconds = 1.0 })
[IO.File]::WriteAllText((Join-Path $run 'results.json'), (New-Object System.Web.Script.Serialization.JavaScriptSerializer).Serialize($rows))
$lock = [IO.File]::Open((Join-Path $run 'P03a.par'), 'Open', 'ReadWrite', 'None')   # unreadable and undeletable while open
try { Invoke-PrivacySweep $run } finally { $lock.Dispose() }
Update-PrivacyResults $run
Check 'sweep: a linked file with the path (UTF-16) removed' (-not (Test-Path (Join-Path $run 'A01a.asm')))
Check 'sweep: an unlisted file in a subfolder removed' (-not (Test-Path (Join-Path $run 'sub\A12-sub.asm')))
Check 'sweep: UTF-16 at an odd offset without a drive removed' (-not (Test-Path (Join-Path $run 'F01a.par')))
Check 'sweep: a path inside a zlib stream removed' (-not (Test-Path (Join-Path $run 'S01a.par')))
Check 'sweep: a file with only a Public path kept' ((Test-Path (Join-Path $run 'P02a.par')) -and -not [SolidEdgeFixtureHost]::Dropped.ContainsKey((Join-Path $run 'P02a.par')))
$st = $latin.GetString([IO.File]::ReadAllBytes((Join-Path $run 'P02a.step')))
Check 'STEP: FILE_NAME is the bare file name' ($st -match "FILE_NAME\('P02a\.step','2026-11-25T10:00:00',\(''\),\(''\),'ST-DEVELOPER','Solid Edge',''\)")
Check 'STEP: no custom folder, author or organization left' ($st -notmatch '(?i)Acme|jdoezz')
$st2 = $latin.GetString([IO.File]::ReadAllBytes((Join-Path $run 'P01a.step')))
Check 'STEP (Solid Edge shape, comments between fields): rewritten and kept' ($st2 -match "FILE_NAME\('P01a\.step','2026-11-25T20:40:15-05:00',\(''\),\(''\),'ST-DEVELOPER v20','Solid Edge',''\)" -and $st2 -notmatch '(?i)Acme|jdoezz')
$log = $latin.GetString([IO.File]::ReadAllBytes((Join-Path $run 'A01a.log')))
Check 'log: kept and scrubbed (OneDrive company name too)' ($log -match 'Source File: %USERPROFILE%' -and $log -notmatch '(?i)someone|jdoezz|Acme')
$u = [IO.File]::ReadAllBytes((Join-Path $run 'P01a.log'))
Check 'log: UTF-16 keeps its BOM and is scrubbed' ($u[0] -eq 0xFF -and $u[1] -eq 0xFE -and [Text.Encoding]::Unicode.GetString($u, 2, $u.Length - 2) -notmatch '(?i)someone')
Check 'a stray file of any extension holding a name is removed' (-not (Test-Path (Join-Path $run 'stray.xyz')))
$dxf = $latin.GetString([IO.File]::ReadAllBytes((Join-Path $run 'D01a.dxf')))
Check 'DXF: kept, the name scrubbed' ($dxf -match 'LASTSAVEDBY' -and $dxf -notmatch '(?i)jdoezz')
Check 'a native with only the names is kept (central redaction removes those)' (Test-Path (Join-Path $run 'P04a.par'))
Check 'a locked file fails closed (left out of the zip)' ([SolidEdgeFixtureHost]::Dropped.ContainsKey((Join-Path $run 'P03a.par')))
$back = (New-Object System.Web.Script.Serialization.JavaScriptSerializer).DeserializeObject([IO.File]::ReadAllText((Join-Path $run 'results.json')))
$byId = @{}; foreach ($r in $back) { $byId[$r['id']] = $r }
Check 'results: A01a failed, its files cleared' ($byId['A01a']['status'] -eq 'failed' -and @($byId['A01a']['files']).Count -eq 0)
Check 'results: the unlisted sub\A12-sub.asm fails A12a, the recipe running when it was written' ($byId['A12a']['status'] -eq 'failed')
Check 'results: P03a failed' ($byId['P03a']['status'] -eq 'failed')
Check 'results: P02a still ok' ($byId['P02a']['status'] -eq 'ok')
Check 'notes name files, not paths or names' (@([SolidEdgeFixtureHost]::Notes | Where-Object { $_ -match '(?i)someone|jdoezz|Acme' }).Count -eq 0 -and [SolidEdgeFixtureHost]::Notes.Count -ge 5)

# 6. The zip: forward-slash names under the run folder's name, files the sweep removed left out.
$zip = [SolidEdgeFixtureHost]::WriteZip($run)
$za = [IO.Compression.ZipFile]::OpenRead($zip)
$entries = @($za.Entries | ForEach-Object { $_.FullName }); $za.Dispose()
$top = Split-Path -Leaf $run
Check 'zip: entries under the run folder, forward slashes' (@($entries | Where-Object { -not $_.StartsWith($top + '/') -or $_.Contains('\') }).Count -eq 0 -and $entries -contains ($top + '/P02a.par'))
Check 'zip: removed files are not in it' ($entries -notcontains ($top + '/A01a.asm') -and $entries -notcontains ($top + '/sub/A12-sub.asm'))
[IO.File]::Delete($zip)

# 7. Parts of about 20 in order, a family of variants never split, and the Desktop as Windows resolves it.
$list = '[' + ((1..45 | ForEach-Object { '{"id":"R' + $_ + '"}' }) -join ',') + ']'
$p3 = (New-Object System.Web.Script.Serialization.JavaScriptSerializer).DeserializeObject([SolidEdgeFixtureHost]::PartPayload($list, 3))
Check 'parts: 45 recipes make 3 parts, part 3 holds R41 to R45' ([SolidEdgeFixtureHost]::PartCount($list) -eq 3 -and @($p3).Count -eq 5 -and $p3[0]['id'] -eq 'R41')
Check 'parts: part 0 is the whole run' ([SolidEdgeFixtureHost]::PartPayload($list, 0) -eq $list)
$fam = '[' + (((1..19 | ForEach-Object { '{"id":"R' + $_ + '"}' }) + @('{"id":"F20a"}', '{"id":"F20b"}', '{"id":"F20c"}') + (21..25 | ForEach-Object { '{"id":"R' + $_ + '"}' })) -join ',') + ']'
$f1 = (New-Object System.Web.Script.Serialization.JavaScriptSerializer).DeserializeObject([SolidEdgeFixtureHost]::PartPayload($fam, 1))
Check 'parts: a family is never split (F20a to F20c stay in part 1 of 2)' ([SolidEdgeFixtureHost]::PartCount($fam) -eq 2 -and @($f1).Count -eq 22 -and $f1[21]['id'] -eq 'F20c')
$desk = [SolidEdgeFixtureHost]::DesktopFolder()
Check 'Desktop: resolved by Windows, an existing folder' ($desk -and [IO.Directory]::Exists($desk))

[IO.Directory]::Delete($run, $true)
$env:USERNAME = $realUser
Write-Output ('{0} failed' -f $script:failures)
if ($script:failures) { exit 1 }
