"""Clean-room CATIA V5 CATScript first-run builder, using the shared part specs.

Coverage stays conservative until the topology read-back has execution evidence.
"""
import json
try:
    from . import core
except ImportError:
    import core

BUILDER_VERSION = '2026.12.06.1'


def designs():
    return list(core.iter_recipes(core.load_spec('inventor')))


def reason(d):
    if d['id'] in ('P01a', 'P01b'):
        return 'Guarded first-run pad implementation; CATIA topology read-back unverified (no CATIA host).'
    kinds = sorted({o['type'] for o in d['ops']})
    return 'CATIA implementation and read-back not yet available for this recipe: '+', '.join(kinds)


def results():
    return [dict(id=d['id'], status='not_scripted', error=reason(d)) for d in designs()]


def quote(s):
    return '"'+str(s).replace('"', '""')+'"'


def emit():
    rows = designs()
    calls = []
    routines = []
    for d in rows:
        did = d['id']
        if did not in ('P01a', 'P01b'):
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
        routines.append('''Sub Run_@@ID@@()
  On Error Resume Next
  Dim doc, part, body, sketch, factory, edge, pad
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
    stage = "Check volume, bodies, faces, vertex bounds"
    CheckBlock doc, @@VOLUME@@, @@DEPTH@@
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
'''.replace('@@ID@@',did).replace('@@LINES@@','\n'.join(lines)).replace('@@DEPTH@@',str(d['ops'][1]['distance'])).replace('@@VOLUME@@',str(d['expect']['volume'])))
    runtime = '''Language="VBSCRIPT"
Option Explicit
Dim output, report, stage, first
Sub CATMain()
  Dim fs
  output = InputBox("Choose an existing empty output folder", "CATIA Fixture Builder")
  If output = "" Then Exit Sub
  Set fs = CreateObject("Scripting.FileSystemObject")
  If Not fs.FolderExists(output) Then Err.Raise 5, , "Output folder must exist"
  If fs.GetFolder(output).Files.Count <> 0 Then Err.Raise 5, , "Output folder must be empty"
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

Sub CheckBlock(doc, volume, depth)
  Dim spa, measured, sel, ref, i, k, p(2), lo(2), hi(2), expectedLo, expectedHi
  Set spa = doc.GetWorkbench("SPAWorkbench")
  Set ref = doc.Part.CreateReferenceFromObject(doc.Part.MainBody)
  Set measured = spa.GetMeasurable(ref)
  If Abs(measured.Volume * 1000000000 - volume) > 0.1 Then Err.Raise 5, , "Volume mismatch (mm3)"
  If doc.Part.Bodies.Count <> 1 Then Err.Raise 5, , "Body count mismatch"
  Set sel = doc.Selection
  sel.Clear
  sel.Search "Topology.Face,all"
  If sel.Count2 <> 6 Then Err.Raise 5, , "Face count mismatch"
  sel.Clear
  sel.Search "Topology.Vertex,all"
  If sel.Count2 < 8 Then Err.Raise 5, , "Missing vertices"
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
  expectedLo = Array(-10, -15, 0)
  expectedHi = Array(10, 15, depth)
  For k = 0 To 2
    If Abs(lo(k)-expectedLo(k)) > 0.01 Or Abs(hi(k)-expectedHi(k)) > 0.01 Then Err.Raise 5, , "Bounding box mismatch (mm)"
  Next
  sel.Clear
End Sub
'''
    return {'builders/dist/catia/FixtureBuilder.CATScript': runtime.replace('Option Explicit', "' Builder version: "+BUILDER_VERSION+'\nOption Explicit').replace('@@CALLS@@','\n'.join(calls))+'\n'+'\n'.join(routines)}
