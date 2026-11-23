# Alibre Design Fixture Builder runtime (PowerShell 5.1). Hosts Alibre's own API engine inside THIS process
# (AlibreX.AutomationHook), so it never attaches to, or disturbs, an Alibre window you have open.
# Everything below the DESIGNS line is fixed code; the designs are data.
param([Parameter(Mandatory = $true)][string]$OutputFolder)
$ErrorActionPreference = 'Stop'
$Program = $null
foreach ($root in @($env:ProgramFiles, ${env:ProgramFiles(x86)})) {
    if (-not $root) { continue }
    foreach ($d in (Get-ChildItem -Path $root -Directory -Filter 'Alibre Design*' -ErrorAction SilentlyContinue | Sort-Object Name -Descending)) {
        if (Test-Path (Join-Path $d.FullName 'Program\AlibreX.dll')) { $Program = Join-Path $d.FullName 'Program'; break }
    }
    if ($Program) { break }
}
if (-not $Program) { throw 'Alibre Design is not installed (no Program\AlibreX.dll under Program Files)' }
if (Test-Path $OutputFolder) { if (Get-ChildItem $OutputFolder -Force | Select-Object -First 1) { throw 'Output folder is not empty: pick a new folder' } }
else { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$Log = Join-Path $OutputFolder 'FixtureBuilder.log'
function Say($m) { $l = (Get-Date -Format 'HH:mm:ss') + ' builder=' + $BUILDER_VERSION + ' ' + $m; Add-Content -Path $Log -Value $l; Write-Host $l }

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

function MM($v) { [double]$v / 1000.0 }
$PlaneName = @{ XY = 'XY-Plane'; XZ = 'ZX-Plane'; YZ = 'YZ-Plane' }
# world (x,y,z) mm -> sketch (u,v) mm on each base plane (measured: the ZX plane's sketch axes are world X and minus world Z)
function UV($plane, $p) {
    switch ($plane) { 'XY' { return @($p[0], $p[1]) } 'XZ' { return @($p[0], - $p[2]) } 'YZ' { return @($p[1], $p[2]) } }
}
function NewCollector($items) {
    $oc = New-Object com.alibre.automation.ObjectCollector
    foreach ($i in $items) { $oc.Add($i) }
    return $oc
}
function Near($a, $b) { [math]::Abs($a - $b) -lt 1e-4 }
function FaceBySelector($body, $sel) {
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
        $off = ($p[0]/1000.0 - $r.X)*$axis[0] + ($p[1]/1000.0 - $r.Y)*$axis[1] + ($p[2]/1000.0 - $r.Z)*$axis[2]
        if ([math]::Abs($off) -lt 1e-6) { $hits += $f }
    }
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
        for ($k = 0; $k -lt 3; $k++) { if ($k -ne $axis -and -not (Near $a[$k] ($p[$k]/1000.0))) { $ok = $false } }
        if (-not $ok) { continue }
        $lo = [math]::Min($a[$axis], $b[$axis]); $hi = [math]::Max($a[$axis], $b[$axis])
        if ($p[$axis]/1000.0 -ge $lo - 1e-6 -and $p[$axis]/1000.0 -le $hi + 1e-6) { $hits += $e }
    }
    if ($hits.Count -ne 1) { throw ('edge selector matched ' + $hits.Count + ' edges') }
    return $hits[0]
}

function BuildDesign($d, $ses) {
    $sketch = $null; $sketchPlane = $null; $n = 0
    foreach ($op in $d.ops) {
        $n++
        switch ($op.type) {
            'sketch' {
                $pl = $op.plane; $planeObj = $null; $frame = 'XY'; $onFace = $false
                if ($op.PSObject.Properties.Name -contains 'on_face' -and $op.on_face) {
                    $planeObj = FaceBySelector $ses.Bodies.Item(0) $op.on_face; $onFace = $true
                } elseif ($pl -is [string]) {
                    $planeObj = $ses.DesignPlanes.Item($PlaneName[$pl]); $frame = $pl
                } elseif ($pl.PSObject.Properties.Name -contains 'base') {
                    if ($pl.base -ne 'XY') { throw 'offset plane from a base other than XY is not scripted' }
                    $planeObj = $ses.DesignPlanes.CreateAtOffsetToPlane($null, $ses.DesignPlanes.Item('XY-Plane'), (MM $pl.offset), 'Offset' + $n)
                } else { throw 'sketch plane form is not scripted' }
                $sk = $ses.Sketches.AddSketch($null, $planeObj, 'Sketch' + $n)
                $sk.BeginChange()
                foreach ($e in $op.entities) {
                    if ($e.PSObject.Properties.Name -contains 'construction' -and $e.construction) { throw 'construction entities are not scripted' }
                    switch ($e.type) {
                        'rect_center' {
                            if ($onFace) { throw 'rectangles on a face are not scripted' }
                            $c = UV $frame $e.c; $hw = $e.w / 2.0; $hh = $e.h / 2.0
                            [void]$sk.Figures.AddRectangle((MM ($c[0]-$hw)), (MM ($c[1]-$hh)), (MM ($c[0]+$hw)), (MM ($c[1]+$hh)))
                        }
                        'rect_2pt' {
                            $a = UV $frame $e.p1; $b = UV $frame $e.p2
                            [void]$sk.Figures.AddRectangle((MM ([math]::Min($a[0],$b[0]))), (MM ([math]::Min($a[1],$b[1]))), (MM ([math]::Max($a[0],$b[0]))), (MM ([math]::Max($a[1],$b[1]))))
                        }
                        'circle' {
                            $c = if ($onFace) { @(0, 0) } else { UV $frame $e.c }
                            [void]$sk.Figures.AddCircle((MM $c[0]), (MM $c[1]), (MM $e.r))
                        }
                        'point' { [void]$sk.Figures.AddSketchPoint(0.0, 0.0) }
                        default { throw ('sketch entity ' + $e.type + ' is not scripted') }
                    }
                }
                $sk.EndChange()
                $sketch = $sk; $sketchPlane = $frame
            }
            'extrude' {
                if ($op.extent -ne 'distance' -or $op.direction -ne '+' -or $op.op -notin @('new', 'join')) { throw 'this extrude form is not scripted' }
                [void]$ses.Features.AddExtrudedBoss($sketch, (MM $op.distance), 0, $null, $null, 0.0, 0, $null, $null, $false, $null, $false, ('Extrude' + $n), ('Depth' + $n), ('Angle' + $n))
            }
            'revolve' {
                $ax = $ses.DesignAxes.Item('Z-Axis')
                [void]$ses.Features.AddRevolvedBoss($sketch, $null, $ax, ([double]$op.angle * [math]::PI / 180.0), ('Revolve' + $n))
            }
            'hole' {
                if ($op.hole_type -ne 'simple' -or -not $op.through_all) { throw 'only simple through-all holes are scripted' }
                $face = FaceBySelector $ses.Bodies.Item(0) $op.on_face
                if ($op.on_face.face.normal -ne '+Z') { throw 'a hole on a face other than +Z is not scripted' }
                $hs = $ses.Sketches.AddSketch($null, $face, 'HoleSketch' + $n)
                $hs.BeginChange(); [void]$hs.Figures.AddSketchPoint((MM $op.at[0]), (MM $op.at[1])); $hs.EndChange()
                [void]$ses.Features.AddSimpleHole($hs, (MM 1), (MM $op.dia), $false, $null, 3, $null, $null, 0.0, ('Hole' + $n), ('HoleDepth' + $n))
            }
            'fillet' {
                $es = @(); foreach ($s in $op.edges) { $es += EdgeBySelector $ses.Bodies.Item(0) $s }
                [void]$ses.Features.AddConstantRadiusFilletFeature((NewCollector $es), (MM $op.r), $false, ('FilletR' + $n), ('Fillet' + $n))
            }
            'chamfer' {
                $e = EdgeBySelector $ses.Bodies.Item(0) $op.edge
                if ($op.mode -eq 'distance') {
                    [void]$ses.Features.AddEdgeChamferFeature((NewCollector @($e)), 2, (MM $op.d1), (MM $op.d1), 0.0, $false, ('ChD1_' + $n), ('ChD2_' + $n), ('ChA_' + $n), ('Chamfer' + $n))
                } elseif ($op.mode -eq 'two_distances' -and -not $op.flip) {
                    [void]$ses.Features.AddEdgeChamferFeature((NewCollector @($e)), 0, (MM $op.d1), (MM $op.d2), 0.0, $false, ('ChD1_' + $n), ('ChD2_' + $n), ('ChA_' + $n), ('Chamfer' + $n))
                } else { throw 'this chamfer form is not scripted' }
            }
            default { throw ('operation ' + $op.type + ' is not scripted') }
        }
    }
}

function Within($got, $want, $rel) { [math]::Abs($got - $want) -le [math]::Max($rel * [math]::Abs($want), 1e-9) }
$results = @()
$sw = [Diagnostics.Stopwatch]::StartNew()
foreach ($d in $DESIGNS) {
    $row = [ordered]@{ id = $d.id; status = 'ok'; error = ''; files = @(); app = 'Alibre Design'; version = $ver; builder = $BUILDER_VERSION; seconds = 0 }
    if ($d.PSObject.Properties.Name -contains 'not_scripted') {
        $row.status = 'not_scripted'; $row.error = $d.not_scripted; $results += [pscustomobject]$row; Say ('recipe=' + $d.id + ' not_scripted'); continue
    }
    $t0 = $sw.Elapsed.TotalSeconds
    $ses = $null
    try {
        Say ('recipe=' + $d.id + ' step=build')
        $ses = $Root.CreateEmptyPart($d.id, $false)
        BuildDesign $d $ses
        $pp = $ses.PhysicalProperties(2); [void]$pp.calculate()
        $vol = $pp.Volume * 1e9
        $lo = $null; $hi = $null; $pp.GetExtents([ref]$lo, [ref]$hi)
        $box = @(($lo.X*1000), ($lo.Y*1000), ($lo.Z*1000), ($hi.X*1000), ($hi.Y*1000), ($hi.Z*1000))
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
        $ses.DesignProperties.Number = ''; $ses.DesignProperties.Description = ''
        $dest = $OutputFolder
        $ses.SaveAs([ref]$dest, $d.id)
        $stp = Join-Path $OutputFolder ($d.id + '.stp')
        $ses.ExportAP214((Join-Path $OutputFolder $d.id))   # Alibre appends .stp
        if (-not (Test-Path $stp)) { throw 'STEP export wrote no file' }
        Move-Item $stp (Join-Path $OutputFolder ($d.id + '.step'))
        $row.files = @(Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $d.id -or $_.Name -like ($d.id + '.*') } | ForEach-Object { $_.Name })
    } catch {
        $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }
        $row.status = 'failed'; $row.error = $e.Message
    } finally {
        if ($ses) { try { $ses.Close($false) } catch { } }
    }
    $row.seconds = [math]::Round($sw.Elapsed.TotalSeconds - $t0, 1)
    Say ('recipe=' + $d.id + ' ' + $row.status + $(if ($row.error) { ': ' + $row.error } else { '' }))
    $results += [pscustomobject]$row
}
$results | ConvertTo-Json -Depth 6 | Set-Content -Path (Join-Path $OutputFolder 'results.json') -Encoding UTF8
$pidsAfter = @(Get-Process -Name 'Alibre Design' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
Say ('done: ' + (@($results | Where-Object { $_.status -eq 'ok' }).Count) + ' ok, ' + (@($results | Where-Object { $_.status -eq 'failed' }).Count) + ' failed, ' + (@($results | Where-Object { $_.status -eq 'not_scripted' }).Count) + ' not scripted; Alibre windows before/after: ' + $pidsBefore.Count + '/' + $pidsAfter.Count)
