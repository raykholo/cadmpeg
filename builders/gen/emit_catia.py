"""Clean-room CATIA V5 CATScript first-run builder, using the shared part specs.

Coverage stays conservative until the topology read-back has execution evidence.
"""
import json
try:
    from . import core
except ImportError:
    import core

BUILDER_VERSION = '2026.12.10.2'


def designs():
    # A27 is limited to the five assembly programs named in the booklet.
    return ([d for d in core.iter_recipes(core.load_spec('inventor')) if not d['id'].startswith('A27')] +
            list(core.iter_recipes(core.load_spec(core.BUILDERS/'spec/recipes/catia.json'))))


def reason(d):
    if d['recipe_id'].startswith('C'):
        return '' if d['scripted'] else d['why_not']
    ops = d['ops']
    if d['id'] in ('P01a', 'P01b', 'P04a', 'P04b', 'P04c'):
        return ''
    missing = {
        'revolve': 'Shaft.RevoluteAxis reference and partial-angle orientation are unconfirmed',
        'hole': 'ShapeFactory.AddNewHoleFromPoint support-face selection and Hole.BottomLimit through-all members are unconfirmed',
        'fillet_variable': 'ShapeFactory.AddNewVarRadEdgeFillet radius-point members are unconfirmed',
        'chamfer': 'ShapeFactory.AddNewChamfer mode/orientation enum values and reference-face members are unconfirmed',
        'extrude': 'offset sketch support and general curved-edge bounding-box read-back are not implemented (HybridShapeFactory.AddNewPlaneOffset reference setup unconfirmed)',
        'sketch': 'general profile support and curved-edge extrema read-back are not implemented',
    }
    features = [o['type'] for o in ops if o['type'] not in ('sketch', 'extrude')]
    return '; '.join(dict.fromkeys(missing.get(k, k+' build and read-back not implemented') for k in features or [o['type'] for o in ops]))


def results():
    return [dict(id=d['id'], status='not_scripted' if reason(d) else 'ok', error=reason(d)) for d in designs()]


def quote(s):
    return '"'+str(s).replace('"', '""')+'"'


def emit():
    rows = designs()
    calls = []
    routines = []
    for d in rows:
        did = d['id']
        if reason(d):
            calls.append('  WriteResult '+quote(did)+', "not_scripted", "", '+quote(reason(d)))
            continue
        calls.append('  Run_'+did)
        e = d['ops'][0]['entities'][0]
        x, y = e['c'][:2]
        w, h = e['w'], e['h']
        points = [(x-w/2,y-h/2),(x+w/2,y-h/2),(x+w/2,y+h/2),(x-w/2,y+h/2)]
        lines = []
        for a,b in zip(points, points[1:]+points[:1]):
            lines.append('  Set edge = factory.CreateLine('+', '.join(map(str, a+b))+')')
        finish = []
        for op in d['ops'][2:]:
            selectors = op['edges']
            for n, selector in enumerate(selectors):
                q = selector['edge']
                finish.append('    Set ref = FindEdge(doc, Array('+', '.join(map(str, q['through']))+'), '+quote(q['dir'])+')')
                if n == 0:
                    finish.append('    Set blend = part.ShapeFactory.AddNewEdgeFilletWithConstantRadius(ref, 1, '+str(op['r'])+')')
                else:
                    finish.append('    blend.AddObjectToFillet ref')
            finish.append('    part.Update')
        face_check = ('    CheckFaces doc, '+str(d['expect']['faces'])+'\n'
                      if 'faces' in d['expect'] else '')
        routines.append('''Sub Run_@@ID@@()
  On Error Resume Next
  Dim doc, part, body, sketch, factory, edge, pad, ref, blend
  stage = "Documents.Add Part"
  Set doc = CATIA.Documents.Add("Part")
  If Err.Number = 0 Then
    stage = "Part.MainBody / Sketches.Add PlaneXY"
    Set part = doc.Part
    Set body = part.MainBody
    Set sketch = body.Sketches.Add(part.OriginElements.PlaneXY)
  End If
  If Err.Number = 0 Then
    stage = "Sketch.OpenEdition / Factory2D.CreateLine"
    Set factory = sketch.OpenEdition()
@@LINES@@
    sketch.CloseEdition
    part.Update
  End If
  If Err.Number = 0 Then
    stage = "ShapeFactory.AddNewPad"
    Set pad = part.ShapeFactory.AddNewPad(sketch, @@DEPTH@@)
    part.Update
  End If
  If Err.Number = 0 Then
    stage = "Exact geometric edge selection / constant radius fillet"
@@FINISH@@
  End If
  If Err.Number = 0 Then
    stage = "Check volume, bodies, vertex bounds"
    CheckBlock doc, @@VOLUME@@, Array(@@LO@@), Array(@@HI@@), 1
@@FACE_CHECK@@
  End If
  If Err.Number = 0 Then
    stage = "SaveAs CATPart"
    doc.SaveAs output & "\\@@ID@@.CATPart"
  End If
  If Err.Number <> 0 Then
    WriteResult "@@ID@@", "failed", stage, CStr(Err.Number) & ": " & Err.Description
    Err.Clear
  Else
    WriteResult "@@ID@@", "ok", "", ""
  End If
  If IsObject(doc) Then doc.Close
  Err.Clear
End Sub
'''.replace('@@FACE_CHECK@@', face_check).replace('@@ID@@',did).replace('@@LINES@@','\n'.join(lines)).replace('@@DEPTH@@',str(d['ops'][1]['distance'])).replace('@@VOLUME@@',str(d['expect']['volume'])).replace('@@LO@@', ', '.join(map(str, d['expect']['bbox'][0]))).replace('@@HI@@', ', '.join(map(str, d['expect']['bbox'][1]))).replace('@@FINISH@@', '\n'.join(finish)))
    runtime = '''Language="VBSCRIPT"
Option Explicit
Dim output, report, stage, first
Sub CATMain()
  Dim fs, parent, base, number
  output = InputBox("Choose an existing output parent folder", "CATIA Fixture Builder")
  If output = "" Then Exit Sub
  Set fs = CreateObject("Scripting.FileSystemObject")
  If Not fs.FolderExists(output) Then Err.Raise 5, , "Output folder must exist"
  parent = output
  base = "FixtureBuilder-CATIA-@@VERSION@@"
  output = fs.BuildPath(parent, base)
  number = 1
  Do While fs.FolderExists(output) Or fs.FileExists(output)
    number = number + 1
    output = fs.BuildPath(parent, base & "-" & CStr(number))
  Loop
  ' CreateFolder fails on a concurrent collision; never reuse another run.
  fs.CreateFolder output
  Set report = fs.CreateTextFile(output & "\\results.json", False, False)
  report.Write "["
  first = True
@@CALLS@@
  report.WriteLine "]"
  report.Close
End Sub

Function J(s)
  s = Replace(CStr(s), "\\", "\\\\")
  s = Replace(s, Chr(34), "\\" & Chr(34))
  s = Replace(s, vbCr, "\\r")
  s = Replace(s, vbLf, "\\n")
  s = Replace(s, vbTab, "\\t")
  J = Chr(34) & s & Chr(34)
End Function

Sub WriteResult(id, status, callName, message)
  If Not first Then report.Write ","
  first = False
  report.WriteLine "{" & J("id") & ":" & J(id) & "," & J("status") & ":" & J(status) & "," & J("call") & ":" & J(callName) & "," & J("error") & ":" & J(message) & "}"
End Sub

Function FindEdge(doc, point, axis)
  Dim sel, spa, m, i, k, coords(8), matches, found, ok, direction, span, lo, hi
  Set sel = doc.Selection
  Set spa = doc.GetWorkbench("SPAWorkbench")
  sel.Clear
  sel.Search "Topology.Edge,all"
  matches = 0
  direction = InStr("XYZ", axis) - 1
  For i = 1 To sel.Count2
    Set m = spa.GetMeasurable(sel.Item2(i).Reference)
    m.GetPointsOnCurve coords
    ' Straight: the curve's midpoint lies halfway between its ends. Along the axis: only that coordinate changes.
    ' The selector's point must lie on the edge. Positions are read in metres, as CheckBlock reads vertices.
    ok = True
    For k = 0 To 2
      If Abs(coords(k+3) - (coords(k)+coords(k+6))/2) > 0.00000001 Then ok = False
      If k <> direction Then
        If Abs(coords(k+6)-coords(k)) > 0.00000001 Then ok = False
        If Abs(coords(k)*1000-point(k)) > 0.01 Then ok = False
      End If
    Next
    If Abs(coords(direction+6)-coords(direction)) < 0.00000001 Then ok = False
    lo = coords(direction)*1000
    hi = coords(direction+6)*1000
    If lo > hi Then
      span = lo
      lo = hi
      hi = span
    End If
    If point(direction) < lo - 0.01 Or point(direction) > hi + 0.01 Then ok = False
    If ok Then
      matches = matches + 1
      Set found = sel.Item2(i).Reference
    End If
  Next
  sel.Clear
  If matches <> 1 Then Err.Raise 5, , "Exact geometric edge selector must match one edge"
  Set FindEdge = found
End Function

Sub CheckFaces(doc, expected)
  Dim sel
  Set sel = doc.Selection
  sel.Clear
  sel.Search "Topology.Face,all"
  If sel.Count2 <> expected Then Err.Raise 5, , "Face count mismatch"
  sel.Clear
End Sub

Sub CheckBlock(doc, volume, expectedLo, expectedHi, bodies)
  Dim spa, measured, sel, ref, i, k, p(2), lo(2), hi(2)
  Set spa = doc.GetWorkbench("SPAWorkbench")
  Set ref = doc.Part.CreateReferenceFromObject(doc.Part.MainBody)
  Set measured = spa.GetMeasurable(ref)
  If Abs(measured.Volume * 1000000000 - volume) > 0.1 Then Err.Raise 5, , "Volume mismatch (mm3)"
  If doc.Part.Bodies.Count <> bodies Then Err.Raise 5, , "Body count mismatch"
  Set sel = doc.Selection
  sel.Clear
  sel.Search "Topology.Vertex,all"
  If sel.Count2 = 0 Then Err.Raise 5, , "Missing vertices"
  For k = 0 To 2
    lo(k) = 1E+30
    hi(k) = -1E+30
  Next
  For i = 1 To sel.Count2
    Set measured = spa.GetMeasurable(sel.Item2(i).Reference)
    measured.GetPoint p
    For k = 0 To 2
      If p(k) * 1000 < lo(k) Then lo(k) = p(k) * 1000
      If p(k) * 1000 > hi(k) Then hi(k) = p(k) * 1000
    Next
  Next
  For k = 0 To 2
    If Abs(lo(k)-expectedLo(k)) > 0.01 Or Abs(hi(k)-expectedHi(k)) > 0.01 Then Err.Raise 5, , "Bounding box mismatch (mm)"
  Next
  sel.Clear
End Sub
'''
    return {'builders/dist/catia/FixtureBuilder.CATScript': runtime.replace('@@VERSION@@', BUILDER_VERSION).replace('Option Explicit', "' Builder version: "+BUILDER_VERSION+'\nOption Explicit\nConst BuilderVersion = "'+BUILDER_VERSION+'"', 1).replace('@@CALLS@@','\n'.join(calls))+'\n'+'\n'.join(routines)}
