# compile_exe.ps1: builds FixtureBuilder-SolidEdge.exe from the generated FixtureBuilder-SolidEdge.vb with the .NET Framework
# 4.x VB compiler every Windows has (the same compiler Add-Type uses for build_solidedge.ps1). Operator tool: volunteers get
# the finished exe, packed by pack_exe.py into dist\solidedge\FixtureBuilder-SolidEdge.zip. Warnings are errors, as under
# Add-Type. The source's SHA-256 is stamped into the exe's informational version, so a test can tell which source an exe
# was built from.
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -File compile_exe.ps1 [-Source <vb>] [-Out <exe>]
param([string]$Source = (Join-Path $PSScriptRoot '..\dist\solidedge\FixtureBuilder-SolidEdge.vb'),
      [string]$Out = (Join-Path ([IO.Path]::GetTempPath()) 'FixtureBuilder-SolidEdge.exe'))
$ErrorActionPreference = 'Stop'
$vbc = Join-Path ([Runtime.InteropServices.RuntimeEnvironment]::GetRuntimeDirectory()) 'vbc.exe'
if (-not (Test-Path $vbc)) { throw ('no VB compiler at ' + $vbc) }
$text = [IO.File]::ReadAllText($Source)
$sha = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash([IO.File]::ReadAllBytes($Source))).Replace('-', '').ToLowerInvariant()
$version = ([regex]::Match($text, 'BuilderVersion As String = "([0-9.]+)"')).Groups[1].Value
$stamp = Join-Path ([IO.Path]::GetTempPath()) ('sefb-stamp-' + [guid]::NewGuid().ToString('N') + '.vb')
[IO.File]::WriteAllText($stamp, "<Assembly: System.Reflection.AssemblyTitle(""Solid Edge Fixture Builder"")>`r`n<Assembly: System.Reflection.AssemblyFileVersion(""" + $version + """)>`r`n<Assembly: System.Reflection.AssemblyInformationalVersion(""" + $version + " source-sha256 " + $sha + """)>`r`n")
try {
    $refs = 'System.dll,System.Core.dll,Microsoft.VisualBasic.dll,System.Web.Extensions.dll,System.IO.Compression.dll,System.IO.Compression.FileSystem.dll,System.Windows.Forms.dll'
    & $vbc /nologo /utf8output /target:winexe /optimize+ /warnaserror+ /main:FixtureBuilderProgram "/out:$Out" "/r:$refs" $Source $stamp
    if ($LASTEXITCODE -ne 0) { throw ('vbc failed with exit code ' + $LASTEXITCODE) }
} finally { Remove-Item -LiteralPath $stamp -ErrorAction SilentlyContinue }
Write-Output ('built ' + $Out + ' from source-sha256 ' + $sha)
