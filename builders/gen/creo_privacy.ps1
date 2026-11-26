# Privacy (shared by probe_creo.ps1 and pack_creo.ps1; builders/gen/creo_privacy.ps1). CAD programs write the folder
# they saved in into the file, often inside a compressed stream, so a file is scanned raw and inflated.
# What names this person: the profile path, the user name (as a folder, or inside a folder name such as D:\ray-work),
# the PC name. C:\Users\Public and /Users/Shared name nobody.
$Secrets = @()
if ($env:USERPROFILE -and $env:USERPROFILE.Length -ge 3) { $Secrets += $env:USERPROFILE }
if ($env:COMPUTERNAME -and $env:COMPUTERNAME.Length -ge 4) { $Secrets += $env:COMPUTERNAME }
if ($env:USERNAME -and $env:USERNAME.Length -ge 2) { $Secrets += ('\' + $env:USERNAME + '\'); $Secrets += ('/' + $env:USERNAME + '/') }
$Secrets = @($Secrets | Sort-Object Length -Descending)
# The user name as a word of its own (D:\ray-work, ray.log), when it is long enough and not a common word.
$CommonNames = @('admin', 'administrator', 'user', 'users', 'owner', 'public', 'shared', 'guest', 'default', 'test', 'home',
                 'work', 'data', 'local', 'system', 'dev', 'cad', 'creo', 'ptc', 'pc')
$NamePattern = $null
if ($env:USERNAME -and $env:USERNAME.Length -ge 3 -and $CommonNames -notcontains $env:USERNAME.ToLower()) {
    $NamePattern = '(?<![A-Za-z0-9])' + [regex]::Escape($env:USERNAME) + '(?![A-Za-z0-9])'
}
# Any profile folder but Public/Default/All Users (also 8.3 names like JOSEPE~1 and JSON-escaped backslashes), any
# OneDrive, any home folder but /Users/Shared: a path that names a person.
$ProfilePattern = '[A-Za-z]:[\\/]+(Users|Documents and Settings)[\\/]+(?!(Public|Default|All Users)([\\/"]|$))[^\\/"<>|\r\n]+'
$HomePattern = '/(home|Users)/(?!Shared(/|$))[^/\x00"<>|\r\n]{1,64}'
$PersonalPattern = $ProfilePattern + '|OneDrive|' + $HomePattern

# A folder whose path names the person (their profile, OneDrive, their user or PC name).
function Personal([string]$path) {
    if (-not $path) { return $false }
    if ($env:USERPROFILE -and $path.StartsWith($env:USERPROFILE, [StringComparison]::OrdinalIgnoreCase)) { return $true }
    foreach ($secret in $Secrets) { if (($path + '\').IndexOf($secret, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
    if ($NamePattern -and [regex]::IsMatch($path, $NamePattern, 'IgnoreCase')) { return $true }
    return [regex]::IsMatch($path, $PersonalPattern, 'IgnoreCase')
}

# Text with the person taken out: %USERPROFILE%, %USERNAME%, %COMPUTERNAME% (also JSON-escaped paths).
function Scrub([object]$text) {
    if ($null -eq $text) { return $null }
    $s = [string]$text
    if ($env:USERPROFILE) {
        foreach ($form in @($env:USERPROFILE, $env:USERPROFILE.Replace('\', '\\'), $env:USERPROFILE.Replace('\', '/'))) {
            $s = [regex]::Replace($s, [regex]::Escape($form), '%USERPROFILE%', 'IgnoreCase')
        }
    }
    $s = [regex]::Replace($s, $ProfilePattern, '%USERPROFILE%', 'IgnoreCase')
    $s = [regex]::Replace($s, $HomePattern, '/%USERPROFILE%')
    $s = [regex]::Replace($s, 'OneDrive[^\\/"<>|\r\n]*', '%OneDrive%', 'IgnoreCase')
    if ($env:COMPUTERNAME) { $s = [regex]::Replace($s, [regex]::Escape($env:COMPUTERNAME), '%COMPUTERNAME%', 'IgnoreCase') }
    if ($env:USERDOMAIN -and $env:USERDOMAIN.Length -ge 3) { $s = [regex]::Replace($s, [regex]::Escape($env:USERDOMAIN), '%USERDOMAIN%', 'IgnoreCase') }
    if ($env:USERNAME -and $env:USERNAME.Length -ge 2) {
        $s = [regex]::Replace($s, '(?<=[\\/])' + [regex]::Escape($env:USERNAME) + '(?=[\\/])', '%USERNAME%', 'IgnoreCase')
    }
    if ($NamePattern) { $s = [regex]::Replace($s, $NamePattern, '%USERNAME%', 'IgnoreCase') }
    return $s
}

function HitText([string]$text) {
    foreach ($secret in $Secrets) { if ($text.IndexOf($secret, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $true } }
    if ($NamePattern -and [regex]::IsMatch($text, $NamePattern, 'IgnoreCase')) { return $true }
    return [regex]::IsMatch($text, $PersonalPattern, 'IgnoreCase')
}
# Bytes read as Latin-1 and as UTF-16 at both alignments.
function HitBytes([byte[]]$bytes) {
    if ($bytes.Length -lt 2) { return $false }
    if (HitText ([Text.Encoding]::GetEncoding(28591).GetString($bytes))) { return $true }
    if (HitText ([Text.Encoding]::Unicode.GetString($bytes, 0, $bytes.Length - ($bytes.Length % 2)))) { return $true }
    return (HitText ([Text.Encoding]::Unicode.GetString($bytes, 1, ($bytes.Length - 1) - (($bytes.Length - 1) % 2))))
}
# The inflated bytes of a deflate stream starting at $at (up to 8 MB), or $null when it is not one.
function Inflate([byte[]]$bytes, [int]$at) {
    try {
        $source = [IO.MemoryStream]::new($bytes, $at, $bytes.Length - $at)
        $inflater = [IO.Compression.DeflateStream]::new($source, [IO.Compression.CompressionMode]::Decompress)
        $out = [IO.MemoryStream]::new()
        $buffer = New-Object byte[] 65536
        while ($out.Length -lt 8MB) {
            $n = $inflater.Read($buffer, 0, $buffer.Length)
            if ($n -le 0) { break }
            $out.Write($buffer, 0, $n)
        }
        if ($out.Length -ge 16) { return ,$out.ToArray() }
    } catch { }
    return $null
}
# Where the deflate data of a zlib (78 xx), gzip (1F 8B 08) or zip entry (PK 03 04, method 8) header at $i starts.
function StreamStart([byte[]]$bytes, [int]$i) {
    $b0 = [int]$bytes[$i]; $b1 = [int]$bytes[$i + 1]
    if ($b0 -eq 0x78 -and (($b0 * 256 + $b1) % 31) -eq 0 -and ($b1 -band 0x20) -eq 0) { return $i + 2 }
    if ($b0 -eq 0x1F -and $b1 -eq 0x8B -and $bytes[$i + 2] -eq 8) { return $i + 10 }
    if ($b0 -eq 0x50 -and $b1 -eq 0x4B -and $bytes[$i + 2] -eq 3 -and $bytes[$i + 3] -eq 4 -and $bytes[$i + 8] -eq 8) {
        return $i + 30 + [int]$bytes[$i + 26] + 256 * [int]$bytes[$i + 27] + [int]$bytes[$i + 28] + 256 * [int]$bytes[$i + 29]
    }
    return -1
}
# True when the file, or any compressed stream inside it, names the person.
# Fails closed: a file that cannot be read or scanned (locked by antivirus, out of memory) counts as leaking.
function Leaks([string]$path) {
    try { return (ScanFile $path) } catch { return $true }
}
function ScanFile([string]$path) {
    $bytes = [IO.File]::ReadAllBytes($path)
    if (HitBytes $bytes) { return $true }
    foreach ($marker in 0x78, 0x1F, 0x50) {
        $i = [Array]::IndexOf($bytes, [byte]$marker)
        while ($i -ge 0 -and $i -lt $bytes.Length - 30) {
            $at = StreamStart $bytes $i
            if ($at -gt 0 -and $at -lt $bytes.Length) {
                $inner = Inflate $bytes $at
                if ($null -ne $inner -and (HitBytes $inner)) { return $true }
            }
            $i = [Array]::IndexOf($bytes, [byte]$marker, $i + 1)
        }
    }
    return $false
}
