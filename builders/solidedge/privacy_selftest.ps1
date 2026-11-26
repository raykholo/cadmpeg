# privacy_selftest.ps1: runs the privacy functions of build_solidedge.ps1 (the block between its '---- privacy functions'
# markers, loaded from the script itself) on made-up files. Needs Windows PowerShell 5.1, no Solid Edge. Prints one line per
# check and exits 1 when any fails. Usage:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File privacy_selftest.ps1 [-Builder <path of build_solidedge.ps1>]
param([string]$Builder = (Join-Path $PSScriptRoot '..\dist\solidedge\build_solidedge.ps1'))
$ErrorActionPreference = 'Stop'
$text = [IO.File]::ReadAllText($Builder)
$a = $text.IndexOf('# ---- privacy functions (begin) ----')
$b = $text.IndexOf('# ---- privacy functions (end) ----')
if ($a -lt 0 -or $b -lt $a) { throw 'privacy block not found' }
. ([ScriptBlock]::Create($text.Substring($a, $b - $a)))
Add-Type -AssemblyName System.Web.Extensions

$script:failures = 0
function Check([string]$name, [bool]$ok) {
    if ($ok) { Write-Output ('PASS ' + $name) } else { Write-Output ('FAIL ' + $name); $script:failures++ }
}
$realUser = $env:USERNAME
$env:USERNAME = 'jdoezz'   # a made-up account name for the name checks; restored at the end

# 1. Output folders: refused inside any user folder or when a folder name holds the user name; Public is fine.
Check 'refuse C:\Users\<name>\Documents' ([bool](Test-PrivateOutputFolder 'C:\Users\someone\Documents\FixtureOut'))
Check 'refuse an 8.3 user folder' ([bool](Test-PrivateOutputFolder 'C:\Users\JOSEPE~1\out'))
Check 'refuse a name inside a folder name' ([bool](Test-PrivateOutputFolder 'D:\jdoezz-work\out'))
Check 'accept C:\Users\Public\FixtureOut' (-not (Test-PrivateOutputFolder 'C:\Users\Public\FixtureOut'))
Check 'accept D:\FixtureOut' (-not (Test-PrivateOutputFolder 'D:\FixtureOut'))
Check 'refuse a user folder without a drive letter' ([bool](Test-PrivateOutputFolder '\\server\Users\someone\out'))
Check 'accept C:\Users\Shared and C:\Users\Default' ((-not (Test-PrivateOutputFolder 'C:\Users\Shared\out')) -and (-not (Test-PrivateOutputFolder 'C:\Users\Default\out')))
$env:USERNAME = 'admin'
Check 'a common account name is not searched' (-not (Test-PrivateOutputFolder 'D:\admin-tools\out'))
$env:USERNAME = 'jdoezz'

# 2. Console text: user folders, the user name and the machine name are hidden, also at the end of a sentence.
$shown = Hide-PrivatePath ("Exception at C:\Users\someone\Documents\x.ps1:3`r`nfolder D:\jdoezz-work, see C:\Users\JOSEPE~1. on " + $env:COMPUTERNAME)
Check 'traceback: no user folder' ($shown -notmatch '(?i)users\\(someone|JOSEPE)')
Check 'traceback: no user name' ($shown -notmatch '(?i)jdoezz')
Check 'traceback: no machine name' ($env:COMPUTERNAME.Length -lt 3 -or $shown.IndexOf($env:COMPUTERNAME, [StringComparison]::OrdinalIgnoreCase) -lt 0)
Check 'words that contain the name survive' ((Hide-PrivatePath 'Array of jdoezzle') -eq 'Array of jdoezzle')
Check 'traceback: Public paths stay' ((Hide-PrivatePath 'C:\Users\Public\FixtureOut') -eq 'C:\Users\Public\FixtureOut')

# 3. The sweep, on a made-up run folder.
$run = Join-Path $env:PUBLIC ('privacy-selftest-' + [Guid]::NewGuid().ToString('N'))
[void][IO.Directory]::CreateDirectory((Join-Path $run 'sub'))
$latin = [Text.Encoding]::GetEncoding(28591)
[IO.File]::WriteAllBytes((Join-Path $run 'A01a.asm'), [byte[]](@(0, 1, 2) + [Text.Encoding]::Unicode.GetBytes('C:\Users\someone\Documents\P01a.par')))
[IO.File]::WriteAllBytes((Join-Path $run 'sub\A12-sub.asm'), $latin.GetBytes('link C:/Users/someone/x.par'))
[IO.File]::WriteAllBytes((Join-Path $run 'P01a.step'), $latin.GetBytes('FILE_NAME(''C:\\Users\\JOSEPE~1\\P01a.step'')'))
[IO.File]::WriteAllBytes((Join-Path $run 'P02a.par'), $latin.GetBytes('clean C:\Users\Public\FixtureOut\P02a.par'))
[IO.File]::WriteAllBytes((Join-Path $run 'F01a.par'), [byte[]](@(7) + [Text.Encoding]::Unicode.GetBytes('\Users\someone\x.par')))   # UTF-16 at an odd offset, no drive
[IO.File]::WriteAllBytes((Join-Path $run 'A01a.log'), $latin.GetBytes("Source File: C:\Users\someone\Documents\A01a.step`r`nUser: jdoezz`r`n"))
[IO.File]::WriteAllBytes((Join-Path $run 'P01a.log'), [byte[]]([Text.Encoding]::Unicode.GetPreamble() + [Text.Encoding]::Unicode.GetBytes('Source File: C:\Users\someone\P01a.step')))
[IO.File]::WriteAllBytes((Join-Path $run 'P03a.par'), $latin.GetBytes('locked C:\Users\someone\x'))
$rows = @(
    @{ id = 'A01a'; status = 'ok'; files = @('A01a.asm', 'A01a.step') },
    @{ id = 'P02a'; status = 'ok'; files = @('P02a.par') },
    @{ id = 'P03a'; status = 'ok'; files = @('P03a.par') })
[IO.File]::WriteAllText((Join-Path $run 'results.json'), (New-Object System.Web.Script.Serialization.JavaScriptSerializer).Serialize($rows))
$lock = [IO.File]::Open((Join-Path $run 'P03a.par'), 'Open', 'ReadWrite', 'None')   # unreadable and undeletable while open
try { Invoke-PrivacySweep $run } finally { $lock.Dispose() }
Update-PrivacyResults $run
Check 'linked file with the path (UTF-16) removed' (-not (Test-Path (Join-Path $run 'A01a.asm')))
Check 'unlisted file in a subfolder removed' (-not (Test-Path (Join-Path $run 'sub\A12-sub.asm')))
Check 'STEP with a doubled-slash 8.3 path removed' (-not (Test-Path (Join-Path $run 'P01a.step')))
Check 'UTF-16 path at an odd offset, no drive letter, removed' (-not (Test-Path (Join-Path $run 'F01a.par')))
Check 'file with only a Public path kept' ((Test-Path (Join-Path $run 'P02a.par')) -and -not $script:PrivacyDropped.ContainsKey((Join-Path $run 'P02a.par')))
$log = $latin.GetString([IO.File]::ReadAllBytes((Join-Path $run 'A01a.log')))
Check 'ANSI log kept and scrubbed' ($log -match 'Source File: %USERPROFILE%' -and $log -notmatch '(?i)someone|jdoezz')
$u = [IO.File]::ReadAllBytes((Join-Path $run 'P01a.log'))
Check 'UTF-16 log keeps its BOM and is scrubbed' ($u[0] -eq 0xFF -and $u[1] -eq 0xFE -and [Text.Encoding]::Unicode.GetString($u, 2, $u.Length - 2) -notmatch '(?i)someone')
Check 'locked file fails closed (left out of the zip)' ($script:PrivacyDropped.ContainsKey((Join-Path $run 'P03a.par')))
$back = (New-Object System.Web.Script.Serialization.JavaScriptSerializer).DeserializeObject([IO.File]::ReadAllText((Join-Path $run 'results.json')))
$byId = @{}; foreach ($r in $back) { $byId[$r['id']] = $r }
Check 'results: A01a failed, its files cleared' ($byId['A01a']['status'] -eq 'failed' -and @($byId['A01a']['files']).Count -eq 0)
Check 'results: P03a failed' ($byId['P03a']['status'] -eq 'failed')
Check 'results: P02a still ok' ($byId['P02a']['status'] -eq 'ok')
Check 'notes name files, not paths' (@($script:PrivacyNotes | Where-Object { $_ -match '(?i)someone|jdoezz' }).Count -eq 0 -and $script:PrivacyNotes.Count -ge 4)

[IO.Directory]::Delete($run, $true)
$env:USERNAME = $realUser
Write-Output ('{0} failed' -f $script:failures)
if ($script:failures) { exit 1 }
