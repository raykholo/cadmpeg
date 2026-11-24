# Alibre Design Fixture Builder runtime (PowerShell 5.1). Hosts Alibre's own API engine inside THIS process
# (AlibreX.AutomationHook), so it never attaches to, or disturbs, an Alibre window you have open.
# Everything below the DESIGNS line is fixed code; the designs are data.
# -OutputFolder: where the files go (must not exist or be empty). Without it, a new run folder under Documents\FixtureBuilder.
# -Only: comma-separated recipe ids (A12a,A15b); only those are built, plus the designs they place. Without it, every design.
param([string]$OutputFolder = '', [string]$Only = '')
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
if (-not $OutputFolder) {
    $OutputFolder = Join-Path (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'FixtureBuilder') ('alibre-' + $BUILDER_VERSION + '-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
}
if (Test-Path $OutputFolder) { if (Get-ChildItem $OutputFolder -Force | Select-Object -First 1) { throw 'Output folder is not empty: pick a new folder' } }
else { New-Item -ItemType Directory -Path $OutputFolder | Out-Null }
$Log = Join-Path $OutputFolder 'FixtureBuilder.log'
# Text files are UTF-8 without a byte-order mark (Windows PowerShell 5.1's Set-Content with UTF8 writes one, and JSON readers refuse it).
$Utf8 = New-Object Text.UTF8Encoding $false
function Say($m) { $l = (Get-Date -Format 'HH:mm:ss') + ' builder=' + $BUILDER_VERSION + ' ' + $m; [IO.File]::AppendAllText($Log, $l + "`r`n", $Utf8); Write-Host $l }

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

# AlibreX lengths are centimetres (Alibre's own STEP export of an API-built part declares SI_UNIT(.CENTI.,.METRE.), and a 20 mm
# parameter reads RawValue 2 through AlibreScript); volumes are cm3. Every length crosses the API through these two names.
$MMPerUnit = 10.0
function MM($v) { [double]$v / $MMPerUnit }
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
                $pl = $op.plane; $planeObj = $null; $frame = 'XY'; $onFace = $false
                if (Has $op 'on_face') {
                    $planeObj = FaceBySelector $ses.Bodies.Item(0) $op.on_face; $onFace = $true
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
                if ($op.extent -ne 'distance' -or $op.direction -ne '+' -or $op.op -notin @('new', 'join')) { throw 'this extrude form is not scripted' }
                $xf = $ses.Features.AddExtrudedBoss($sketch, (MM $op.distance), 0, $null, $null, 0.0, 0, $null, $null, $false, $null, $false, ('Extrude' + $n), ('Depth' + $n), ('Angle' + $n))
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
                # the answer key has no volume for a variable fillet, so check which end is larger: the centre of gravity moves toward the smaller radius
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
                        # evaluates to the API's centimetres, so a sketch dimension or a depth driven by it comes out right
                        $p = $op.params
                        $up = $ses.Parameters.NewParameter($p.name, 0)
                        $ses.Parameters.OpenParameterTransaction(); $up.Units = 200; $up.Value = [double]$p.value; $ses.Parameters.CloseParameterTransaction()
                    }
                    'appearance' {
                        if ($op.params.target -ne 'part') { throw 'only the colour of the whole part is scripted' }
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
            if (Test-Path $stp) { Move-Item $stp (Join-Path $OutputFolder ($name + '.step')) } else { Say ('  no STEP written for ' + $name) }
        } catch { Say ('  STEP export of ' + $name + ' failed: ' + $_.Exception.Message) }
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
    if (-not $m.Success) { throw 'the exported STEP declares no metre-based length unit' }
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
              tree = (New-Object System.Collections.ArrayList); cons = @{}; step_check = $null; asm = $null; reopened = $false; final = $true }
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
                        Say ('  no rotation limit stored: an Alibre angle limit bounds at most a 180 degree span centred on a plane pair, and ' + $lo + ' to ' + $hi + ' is not one')
                    }
                }
                'axis_align' {
                    [void](AddC $asm (Tgt $asm $oa $c.a) (Tgt $asm $ob $c.b) 2 0.0 $false 'AxisAlign')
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
        } elseif (Has $op 'step_check') {
            $state.step_check = $op.step_check
        } elseif ($op.type -eq 'app_specific' -and $op.op -eq 'appearance') {
            $rgb = $Rgb[[string]$op.params.color]
            $o = $occ[$op.params.target.component]
            $o.Color = [int]$rgb
            Expect (($o.Color -band 0xFFFFFF) -eq $rgb) 'component colour did not stick'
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
            if ($state.color -ne $null) {
                $fc = $ses.Features.Item(0).FaceColor
                if (($fc -band 0xFFFFFF) -ne $state.color -or ($ses.Color -band 0xFFFFFF) -ne $state.color) { throw 'the part colour read back differs from the colour set' }
                $row.color_rgb = ('{0:X6}' -f $state.color)
            }
        } else { $row.placements = $state.placements }
        $ses.DesignProperties.Number = ''; $ses.DesignProperties.Description = ''
        $dest = $OutputFolder
        if ($state.reopened) { [void]$ses.Save() } else { $ses.SaveAs([ref]$dest, $d.id) }
        $stp = Join-Path $OutputFolder ($d.id + '.stp')
        $ses.ExportAP214((Join-Path $OutputFolder $d.id))   # Alibre appends .stp
        if (-not (Test-Path $stp)) { throw 'STEP export wrote no file' }
        Move-Item $stp (Join-Path $OutputFolder ($d.id + '.step'))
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
        # a design that fails a check after saving leaves nothing behind (only the files this run wrote for this id)
        Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $d.id } | Remove-Item -ErrorAction SilentlyContinue
        $built.Remove($d.id)
        # and the subassembly / part files this design built itself (never the ones an earlier design built)
        foreach ($cn in @($state.created)) {
            Get-ChildItem $OutputFolder -File | Where-Object { $_.BaseName -eq $cn } | Remove-Item -ErrorAction SilentlyContinue
            $built.Remove($cn); $script:FileDeps.Remove($cn)
        }
    } finally {
        if ($ses) { try { $ses.Close($false) } catch { } }
    }
    $row.seconds = [math]::Round($sw.Elapsed.TotalSeconds - $t0, 1)
    Say ('recipe=' + $d.id + ' ' + $row.status + $(if ($row.error) { ': ' + $row.error } else { '' }))
    $results += [pscustomobject]$row
}
[IO.File]::WriteAllText((Join-Path $OutputFolder 'results.json'), (ConvertTo-Json -InputObject @($results) -Depth 6), $Utf8)
$pidsAfter = @(Get-Process -Name 'Alibre Design' -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
Say ('done: ' + (@($results | Where-Object { $_.status -eq 'ok' }).Count) + ' ok, ' + (@($results | Where-Object { $_.status -eq 'failed' }).Count) + ' failed, ' + (@($results | Where-Object { $_.status -eq 'not_scripted' }).Count) + ' not scripted; Alibre windows before/after: ' + $pidsBefore.Count + '/' + $pidsAfter.Count)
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
