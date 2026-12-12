"""Session-only 3DX adaptation; no unverified export-service methods guessed."""
import re
try:
    from . import emit_catia as v5
except ImportError:
    import emit_catia as v5

BUILDER_VERSION = '2026.12.11.1'
SERVICES = ('PLMNewService', 'PLMOpenService', 'PLMPropagateService', 'PLMExportService',
            'XCADExchangeService', 'PLMProductService', 'VisuServices', 'SearchService')


def guard(source):
    """Capture errors immediately, preserving the exact failing statement."""
    out = []
    for line in source.splitlines():
        s = line.strip()
        if ('.' in s or s.startswith(('CheckBlock ', 'CheckFaces ', 'Set ref = FindEdge'))) and not s.startswith(("'", 'If ', 'For ', 'Dim ', 'stage =')):
            out.extend(['  Err.Clear', '  stage = '+v5.quote(s), line,
                        '  Capture stage', '  If failed Then Exit '+('Function' if source.startswith('Function ') else 'Sub')])
        else:
            out.append(line)
    return '\n'.join(out)


def emit():
    old = next(iter(v5.emit().values()))
    helpers = old[old.index('Function FindEdge'):old.index('Sub Run_')]
    helpers = helpers.replace('doc.Part', 'part')
    helpers = helpers.replace('Set spa = doc.GetWorkbench("SPAWorkbench")', 'Set spa = Workbench(doc)')
    helpers = helpers.replace('    measured.GetPoint p', '    measured.GetPoint p\n    Note "vertex metres", Join(p, ",")')
    helpers = helpers.replace('  If Abs(measured.Volume', '  Note "volume m3", measured.Volume\n  Note "body count", part.Bodies.Count\n  If Abs(measured.Volume')
    helpers = '\n\n'.join(guard(x) for x in re.split(r'\n\n(?=(?:Sub|Function) )', helpers.strip()))
    routines = []
    for name, body in re.findall(r'Sub Run_(\w+)\(\)(.*?)End Sub', old, re.S):
        body = body[body.index('  If Err.Number = 0 Then'):]
        body = body.replace('    Set part = doc.Part\n', '')
        body = body[:body.index('  If Err.Number = 0 Then\n    stage = "SaveAs')]
        body = '\n'.join(l for l in body.splitlines() if l.strip() not in ('If Err.Number = 0 Then', 'End If') and not l.strip().startswith('stage ='))
        routines.append('Sub Run_'+name+'()\n  On Error Resume Next\n  Dim body, sketch, factory, edge, pad, ref, blend\n'+guard(body)+'\nEnd Sub')
    common = r'''Option Explicit
Const BuilderVersion = "@@VERSION@@"
Dim output, report, transcript, first, failed, stage, part, doc, editor
Sub Note(callName, value)
  If Not first Then report.Write ","
  first = False
  report.WriteLine "{" & J("call") & ":" & J(callName) & "," & J("value") & ":" & J(value) & "}"
  transcript.WriteLine callName & ": " & CStr(value)
End Sub
Sub Capture(callName)
  Dim n, description
  n = Err.Number
  description = Err.Description
  Err.Clear
  If n <> 0 Then
    failed = True
    Note callName, CStr(n) & ": " & description
  Else
    Note callName, "ok"
  End If
End Sub
Function J(s)
  s = Replace(CStr(s), "\", "\\")
  s = Replace(s, Chr(34), "\" & Chr(34))
  s = Replace(s, vbCr, "\r")
  s = Replace(s, vbLf, "\n")
  s = Replace(s, vbTab, "\t")
  J = Chr(34) & s & Chr(34)
End Function
Sub OpenOutput(base)
  On Error Resume Next
  Dim fs, shell, root, n
  Set fs = CreateObject("Scripting.FileSystemObject")
  Set shell = CreateObject("WScript.Shell")
  root = shell.ExpandEnvironmentStrings("%USERPROFILE%") & "\Documents\FixtureOut-3DX"
  If Not fs.FolderExists(root) Then fs.CreateFolder root
  output = root & "\" & base
  n = 1
  Do While fs.FolderExists(output) Or fs.FileExists(output)
    n = n + 1
    output = root & "\" & base & "-" & CStr(n)
  Loop
  fs.CreateFolder output
  If Err.Number <> 0 Then Exit Sub
  Set report = fs.CreateTextFile(output & "\" & base & ".json", False, True)
  Set transcript = fs.CreateTextFile(output & "\" & base & ".txt", False, True)
  If Err.Number <> 0 Then Exit Sub
  report.Write "["
  first = True
End Sub
Sub NewPart()
  On Error Resume Next
  Dim service, active
  Set editor = Nothing
  Set doc = Nothing
  Set part = Nothing
  Err.Clear
  Set service = CATIA.GetSessionService("PLMNewService")
  Capture "CATIA.GetSessionService(PLMNewService)"
  If failed Then Exit Sub
  Err.Clear
  service.PLMCreate "3DPart", editor
  Capture "CATIA.GetSessionService(PLMNewService).PLMCreate 3DPart, editor"
  If failed Then Exit Sub
  Err.Clear
  Set active = editor.ActiveObject
  Capture "editor.ActiveObject"
  If failed Then Exit Sub
  Note "TypeName(editor.ActiveObject)", TypeName(active)
  Err.Clear
  Set part = active.GetItem("Part")
  Capture "editor.ActiveObject.GetItem(Part)"
  failed = False
  If part Is Nothing Then Set part = active
  Err.Clear
  Note "editor.ActiveObject[.GetItem(Part)].Bodies.Count", part.Bodies.Count
  Capture "editor.ActiveObject[.GetItem(Part)].Bodies.Count"
  Set doc = editor
End Sub
Function Workbench(host)
  On Error Resume Next
  Dim spa, document
  Set spa = Nothing
  Err.Clear
  Set spa = host.GetWorkbench("SPAWorkbench")
  Capture "editor.GetWorkbench(SPAWorkbench)"
  If spa Is Nothing Then
    failed = False
    Err.Clear
    Set document = host.Document
    Capture "editor.Document"
    Err.Clear
    Set spa = document.GetWorkbench("SPAWorkbench")
    Capture "editor.Document.GetWorkbench(SPAWorkbench)"
  End If
  Set Workbench = spa
End Function
Sub ClosePart()
  On Error Resume Next
  ' Explicit false: discard session changes; never request persistence.
  Err.Clear
  If Not editor Is Nothing Then editor.Close False
  Capture "editor.Close False (discard)"
End Sub
'''.replace('@@VERSION@@', BUILDER_VERSION)
    # Closing Editors is release dependent too: record failure, never fall back to saving.
    calls = []
    for d in v5.designs():
        calls.append('  Note "design", '+v5.quote(d['id']))
        if v5.reason(d):
            calls.append('  Note "not_scripted", '+v5.quote(v5.reason(d)))
            calls.append('  Note "built", "False"')
            continue
        calls += ['  failed = False', '  NewPart', '  If Not failed Then Run_'+d['id'],
                  '  Note "built", CStr(Not failed)',
                  '  Note "export", "no local export route found: service method signatures unverified"', '  ClosePart']
    builder = 'Sub CATMain()\n  OpenOutput "results"\n'+ '\n'.join(calls)+'\n  report.WriteLine "]"\n  report.Close\n  transcript.Close\nEnd Sub\n'
    probe_calls = ['  On Error Resume Next', '  Dim config, value, service, active', '  OpenOutput "probe-3dx"']
    for statement in ('Set config = CATIA.SystemConfiguration', 'Note "CATIA.SystemConfiguration.Version", config.Version',
                      'Note "CATIA.SystemConfiguration.Release", config.Release', 'Note "CATIA.SystemConfiguration.ServicePack", config.ServicePack',
                      'Note "CATIA.Name", CATIA.Name', 'Set active = CATIA.ActiveEditor'):
        probe_calls += ['  Err.Clear', '  '+statement, '  Capture '+v5.quote(statement)]
    for name in SERVICES:
        statement = 'Set service = CATIA.GetSessionService("'+name+'")'
        probe_calls += ['  Err.Clear', '  '+statement, '  Capture '+v5.quote(statement)]
    probe_calls += ['  failed = False', '  NewPart', '  If Not failed Then Run_P01a', '  ClosePart', '  report.WriteLine "]"', '  report.Close', '  transcript.Close']
    probe = 'Sub CATMain()\n'+'\n'.join(probe_calls)+'\nEnd Sub\n'
    runtime = common+'\n'+helpers+'\n'+'\n'.join(routines)
    return {'builders/dist/catia/3dx/FixtureBuilder-3DX.catvbs': runtime+builder,
            'builders/dist/catia/3dx/probe_3dx.catvbs': runtime+probe}
