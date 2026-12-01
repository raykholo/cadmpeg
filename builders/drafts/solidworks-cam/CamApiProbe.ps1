# CamApiProbe.ps1 - one-shot listing of the SOLIDWORKS CAM API installed on this computer.
# It reads the CAM type libraries and .NET interop assemblies that SOLIDWORKS CAM installs and writes
# every interface, enum, method and property name with its signature to one text file on your Desktop:
#   SolidWorksCAM-API.txt
# It reads names only. It changes nothing, installs nothing, and needs no admin rights.
# File paths are written as file names only, so your user name is never in the output.
# Run: right-click this file > Run with PowerShell (or: powershell -ExecutionPolicy Bypass -File CamApiProbe.ps1)

$ErrorActionPreference = 'Continue'
$out = Join-Path ([Environment]::GetFolderPath('Desktop')) 'SolidWorksCAM-API.txt'
$lines = New-Object System.Collections.Generic.List[string]
$lines.Add("SOLIDWORKS CAM API listing, CamApiProbe 2026.12.01.1, $(Get-Date -Format s)")
$lines.Add("PowerShell $($PSVersionTable.PSVersion), .NET $([Environment]::Version), 64-bit process: $([Environment]::Is64BitProcess)")
$pattern = 'CAM|CAMWorks|CWApp|TechDB'

function Add-TypeMembers([Type[]]$types, [string]$source) {
    foreach ($t in ($types | Sort-Object FullName)) {
        if (-not $t.IsPublic) { continue }
        $kind = if ($t.IsEnum) { 'enum' } elseif ($t.IsInterface) { 'interface' } elseif ($t.IsClass) { 'class' } else { 'type' }
        $lines.Add("")
        $lines.Add("$kind $($t.FullName)    [$source]")
        if ($t.IsEnum) {
            foreach ($n in [Enum]::GetNames($t)) {
                $v = [Convert]::ToInt64([Enum]::Parse($t, $n))
                $lines.Add("  $n = $v")
            }
            continue
        }
        $flags = [Reflection.BindingFlags]'Public,Instance,Static,DeclaredOnly'
        foreach ($p in ($t.GetProperties($flags) | Sort-Object Name)) {
            $idx = ($p.GetIndexParameters() | ForEach-Object { "$($_.ParameterType.Name) $($_.Name)" }) -join ', '
            $rw = @(); if ($p.CanRead) { $rw += 'get' }; if ($p.CanWrite) { $rw += 'set' }
            $lines.Add("  property $($p.PropertyType.Name) $($p.Name)$(if ($idx) { "[$idx]" }) {$($rw -join ' ')}")
        }
        foreach ($m in ($t.GetMethods($flags) | Where-Object { -not $_.IsSpecialName } | Sort-Object Name)) {
            $ps = ($m.GetParameters() | ForEach-Object {
                $dir = if ($_.IsOut -and $_.ParameterType.IsByRef) { 'out ' } elseif ($_.ParameterType.IsByRef) { 'ref ' } else { '' }
                $opt = if ($_.IsOptional) { ' [optional]' } else { '' }
                "$dir$($_.ParameterType.Name.TrimEnd('&')) $($_.Name)$opt"
            }) -join ', '
            $lines.Add("  method $($m.ReturnType.Name) $($m.Name)($ps)")
        }
    }
}

# 1. Registered type libraries whose name mentions CAM (HKEY_CLASSES_ROOT\TypeLib).
Add-Type -TypeDefinition @'
using System;
using System.Reflection;
using System.Runtime.InteropServices;
public class TlbSink : ITypeLibImporterNotifySink {
    // A library that references another (for example SolidWorks' own sldworks library) gets that one converted too.
    static int n = 0;
    public void ReportEvent(ImporterEventKind k, int c, string m) { }
    public Assembly ResolveRef(object t) {
        n++;
        return new TypeLibConverter().ConvertTypeLibToAssembly(t, "ProbeRef" + n + ".dll", TypeLibImporterFlags.None, this, null, null, null, null);
    }
}
public static class Tlb {
    [DllImport("oleaut32.dll", CharSet = CharSet.Unicode, PreserveSig = false)]
    public static extern void LoadTypeLibEx(string file, int regKind, [MarshalAs(UnmanagedType.Interface)] out object lib);
    public static Assembly Convert(string file, string name) {
        object lib; LoadTypeLibEx(file, 2, out lib);
        var conv = new TypeLibConverter();
        var ab = conv.ConvertTypeLibToAssembly(lib, name + ".dll", TypeLibImporterFlags.None, new TlbSink(), null, null, null, null);
        return ab;
    }
}
'@ -ErrorAction SilentlyContinue

$seen = @{}
$tlbKeys = Get-ChildItem 'Registry::HKEY_CLASSES_ROOT\TypeLib' -ErrorAction SilentlyContinue
foreach ($g in $tlbKeys) {
    foreach ($ver in (Get-ChildItem $g.PSPath -ErrorAction SilentlyContinue)) {
        $desc = (Get-ItemProperty $ver.PSPath -ErrorAction SilentlyContinue).'(default)'
        if (-not $desc -or $desc -notmatch $pattern) { continue }
        $file = $null
        foreach ($arch in 'win64', 'win32') {
            $k = Join-Path $ver.PSPath "0\$arch"
            if (Test-Path $k) { $file = (Get-ItemProperty $k -ErrorAction SilentlyContinue).'(default)'; if ($file) { break } }
        }
        if (-not $file -or -not (Test-Path $file) -or $seen[$file]) { continue }
        $seen[$file] = $true
        $leaf = Split-Path $file -Leaf
        $lines.Add("")
        $lines.Add("=== type library: $desc ($leaf, version $(Split-Path $ver.PSPath -Leaf), $(Split-Path $g.PSPath -Leaf))")
        try {
            $asm = [Tlb]::Convert($file, 'Probe' + $seen.Count)
            Add-TypeMembers $asm.GetTypes() $leaf
        } catch { $lines.Add("  could not read: $($_.Exception.GetType().Name): $($_.Exception.Message -replace '[A-Za-z]:\\[^ ]*','<path>')") }
    }
}

# 2. .NET interop assemblies shipped with SOLIDWORKS CAM (Program Files only).
$roots = @("$env:ProgramFiles\SOLIDWORKS Corp", "${env:ProgramFiles(x86)}\SOLIDWORKS Corp", "$env:ProgramFiles\Common Files\SOLIDWORKS Shared") | Where-Object { $_ -and (Test-Path $_) }
foreach ($r in $roots) {
    $dlls = Get-ChildItem $r -Recurse -Include '*Interop*.dll', '*CAM*.dll' -ErrorAction SilentlyContinue | Where-Object { $_.Name -match $pattern }
    foreach ($d in $dlls) {
        if ($seen[$d.FullName]) { continue }
        $seen[$d.FullName] = $true
        try {
            $asm = [Reflection.Assembly]::ReflectionOnlyLoadFrom($d.FullName)
            $types = try { $asm.GetTypes() } catch [Reflection.ReflectionTypeLoadException] { $_.Exception.Types | Where-Object { $_ } }
            if (-not $types) { continue }
            $lines.Add("")
            $lines.Add("=== assembly: $($d.Name) ($($asm.GetName().Version))")
            Add-TypeMembers $types $d.Name
        } catch { }
    }
}

# 3. The SolidWorks add-in registration for CAM (ProgID and add-in name), for the macro's add-in check.
foreach ($k in 'HKLM:\SOFTWARE\SolidWorks\AddIns', 'HKLM:\SOFTWARE\WOW6432Node\SolidWorks\AddIns') {
    foreach ($a in (Get-ChildItem $k -ErrorAction SilentlyContinue)) {
        $p = Get-ItemProperty $a.PSPath -ErrorAction SilentlyContinue
        if ("$($p.Title) $($p.Description)" -match $pattern) { $lines.Add(""); $lines.Add("=== add-in: $($a.PSChildName) title '$($p.Title)'") }
    }
}
foreach ($progid in (Get-ChildItem 'Registry::HKEY_CLASSES_ROOT' -ErrorAction SilentlyContinue | Where-Object { $_.PSChildName -match '^(CAMWorks|SWCAM|SolidWorksCAM|CW)[A-Za-z0-9]*\.' } | Select-Object -First 50)) {
    $lines.Add("progid: $($progid.PSChildName)")
}

$lines.Add("")
$lines.Add("end of listing: $($lines.Count) lines")
# Strip anything that still looks like a user folder before writing.
$clean = $lines | ForEach-Object { $_ -replace '(?i)[A-Z]:\\Users\\[^\\ ]+', '<user folder>' }
$clean | Set-Content -Path $out -Encoding UTF8
Write-Host "Done. Please send this file: $out"
