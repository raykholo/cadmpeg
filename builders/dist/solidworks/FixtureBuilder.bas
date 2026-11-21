Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
Private Const swDefaultTemplatePart As Long = 8
Private Const swDefaultTemplateAssembly As Long = 9
Private Const swDefaultTemplateDrawing As Long = 10
Private Const swFileLocationsDocumentTemplates As Long = 6
Private app As Object
Private doc As Object
Private refs As Object
Private lastFeature As Object
Private root As String
Private currentFolder As String
Private components As Object
Private loadedDocs As Collection

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, rows As String, i As Long
    Dim oldStep As Long, fs As Object, shell As Object, command As String, preferenceSet As Boolean
    On Error GoTo Fatal
    Set app = Application.SldWorks
    revision = app.RevisionNumber()
    pieces = Split(revision, ".")
    version = CStr(CLng(pieces(0)) + 1992)
    build = "0"
    If UBound(pieces) > 0 Then
        build = pieces(1)
        For i = 2 To UBound(pieces)
            build = build & "-" & pieces(i)
        Next i
    End If
    target = InputBox("Existing output folder", "Fixture builder", CurDir$)
    If Len(target) = 0 Then Exit Sub
    Set fs = CreateObject("Scripting.FileSystemObject")
    root = "SolidWorks-" & version & "-" & build
    folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    fs.CreateFolder folder
    oldStep = app.GetUserPreferenceIntegerValue(78)
    If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
    preferenceSet = True
    rows = "["
    For i = 0 To 99 - 1
        If i > 0 Then rows = rows & ","
        rows = rows & RunDesign(i, folder, version, build, CLng(pieces(0)))
    Next i
    rows = rows & "]"
    WriteUtf8 fs.BuildPath(folder, "results.json"), rows
    app.SetUserPreferenceIntegerValue 78, oldStep
    preferenceSet = False
    Set shell = CreateObject("WScript.Shell")
    command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    If shell.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
    MsgBox "Created " & root & ".zip"
    Exit Sub
Fatal:
    MsgBox "Fixture builder: " & Err.Description
    On Error Resume Next
    If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
End Sub

Private Function RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long) As String
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    On Error GoTo Failed
    started = Timer
    identity = DesignId(index)
    status = "failed"
    files = "[]"
    currentFolder = folder
    message = Unsupported(index)
    If Len(message) = 0 Then message = MissingDependency(index, folder)
    If major < 26 Then message = "needs SolidWorks 2018+"
    If Len(message) > 0 Then
        status = "not_scripted"
        GoTo Finished
    End If
    Set refs = CreateObject("Scripting.Dictionary")
    Set components = CreateObject("Scripting.Dictionary")
    Set loadedDocs = New Collection
    Set lastFeature = Nothing
    template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    Set doc = app.NewDocument(template, 0, 0#, 0#)
    If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    BuildDesign index
    If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
    Set fs = CreateObject("Scripting.FileSystemObject")
    native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
    stepFile = identity & ".step"
    BlankProperties
    SaveFile fs.BuildPath(folder, native)
    BlankProperties
    SaveFile fs.BuildPath(folder, stepFile)
    status = "ok"
    files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
    GoTo Finished
Failed:
    message = Err.Description
Finished:
    On Error Resume Next
    If status <> "ok" Then
        Set fs = CreateObject("Scripting.FileSystemObject")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
        If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
        If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
    If Not doc Is Nothing Then app.CloseDoc doc.GetTitle()
    Set doc = Nothing
    If Not loadedDocs Is Nothing Then
        For Each title In loadedDocs
            app.CloseDoc CStr(title)
        Next title
    End If
    Set loadedDocs = Nothing
    elapsed = Timer - started
    If elapsed < 0 Then elapsed = elapsed + 86400#
    RunDesign = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(tried) > 0 Then tried = tried & "; "
    tried = tried & path
    If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
    Set fs = CreateObject("Scripting.FileSystemObject")
    Select Case kind
        Case "part"
            override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
            override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
            override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
    If Len(override) > 0 Then
        candidate = TryTemplate(override, tried)
        If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    defaultTemplate = app.GetUserPreferenceStringValue(preference)
    If Len(defaultTemplate) > 0 Then
        candidate = TryTemplate(defaultTemplate, tried)
        If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    install = app.GetExecutablePath()
    If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    extension = fs.GetExtensionName(filename)
    For Each folder In Split(folders, ";")
        folder = Trim$(CStr(folder))
        If Len(folder) > 0 Then
            candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
            If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
            match = fs.BuildPath(folder, "*." & extension)
            If Len(tried) > 0 Then tried = tried & "; "
            tried = tried & match
            If fs.FolderExists(folder) Then
                match = Dir$(match)
                Do While Len(match) > 0
                    candidate = TryTemplate(fs.BuildPath(folder, match), tried)
                    If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
                    match = Dir$()
                Loop
            End If
        End If
    Next folder
    Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
    If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
    If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, name As Variant
    doc.SummaryInfo(2) = ""
    doc.SummaryInfo(4) = ""
    doc.SummaryInfo(5) = ""
    Set manager = doc.Extension.CustomPropertyManager("")
    For Each name In Array("Author", "Company", "DrawnBy", "CheckedBy")
        manager.Delete2 CStr(name)
        If manager.Add3(CStr(name), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next name
    configs = doc.GetConfigurationNames()
    If Not IsEmpty(configs) Then
        For Each config In configs
            Set manager = doc.Extension.CustomPropertyManager(CStr(config))
            For Each name In Array("Author", "Company", "DrawnBy", "CheckedBy")
                manager.Delete2 CStr(name)
                If manager.Add3(CStr(name), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next name
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    text = Replace(text, "\", "\\")
    text = Replace(text, Chr$(34), "\" & Chr$(34))
    text = Replace(text, vbCr, "\r")
    text = Replace(text, vbLf, "\n")
    text = Replace(text, vbTab, "\t")
    Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
    If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
    Set regex = CreateObject("VBScript.RegExp")
    regex.Global = True
    regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
    CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binary As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText text
    stream.Position = 0
    stream.Type = 1
    stream.Position = 3
    Set binary = CreateObject("ADODB.Stream")
    binary.Type = 1
    binary.Open
    stream.CopyTo binary
    binary.SaveToFile path, 2
    binary.Close
    stream.Close
End Sub

Private Function Ref(ByVal name As String) As Object
    If name = "last" Then
        Set Ref = lastFeature
    Else
        Set Ref = refs(name)
    End If
End Function

Private Sub Remember(ByVal name As String, ByVal feature As Object)
    Require feature, "Feature API returned no feature"
    Set lastFeature = feature
    Set refs(name) = feature
    doc.ClearSelection2 True
End Sub

Private Sub Pick(ByVal entity As Object, ByVal append As Boolean, ByVal mark As Long)
    Dim data As Object
    Set data = doc.SelectionManager.CreateSelectData()
    data.Mark = mark
    If Not entity.Select4(append, data) Then Err.Raise 5, , "Entity selection failed"
End Sub

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim close As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
    bodies = doc.GetBodies2(0, False)
    If Not IsEmpty(bodies) Then
        For Each body In bodies
            If kind = "face" Then
                entities = body.GetFaces()
            Else
                entities = body.GetEdges()
            End If
            If Not IsEmpty(entities) Then
                For Each entity In entities
                    close = entity.GetClosestPointOn(x, y, z)
                    distance = (close(0) - x) ^ 2 + (close(1) - y) ^ 2 + (close(2) - z) ^ 2
                    matches = False
                    If distance <= 0.0000001 ^ 2 Then
                        If kind = "face" Then
                            normal = entity.Normal
                            If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
                            Set curve = entity.GetCurve()
                            tangent = curve.Evaluate2(close(3), 1)
                            length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
                            If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
                    If matches Then
                        count = count + 1
                        Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
    If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    doc.ClearSelection2 True
    If Not face Is Nothing Then
        Pick face, False, 0
    Else
        wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
        Set feature = doc.FirstFeature()
        Do While Not feature Is Nothing
            If feature.GetTypeName2() = "RefPlane" Then
                If count = wanted Then Exit Do
                count = count + 1
            End If
            Set feature = feature.GetNextFeature()
        Loop
        Require feature, "Principal plane not found"
        If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
        If offset <> 0 Then
            Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
            Require referencePlane, "Reference plane creation failed"
            doc.ClearSelection2 True
            Set feature = doc.FeatureByPositionReverse(0)
            If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    doc.SketchManager.InsertSketch True
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal name As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
    path = currentFolder & "\" & recipe & ".sldprt"
    Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
    Require model, "Component unavailable"
    loadedDocs.Add model.GetTitle()
    Set active = app.ActivateDoc3(doc.GetTitle(), False, 0, errors)
    Require active, "Assembly activation failed"
    If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    Set component = doc.AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
    Require component, "Component insertion failed"
    Set component.Transform2 = app.GetMathUtility().CreateTransform(transform)
    Set components(name) = component
    Ground component, grounded
    Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    doc.ClearSelection2 True
    If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
    If grounded Then
        doc.FixComponent
    Else
        doc.UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
    Set assemblyDoc = doc
    On Error GoTo Failed
    Set component = components(componentName)
    Set doc = component.GetModelDoc2()
    Require doc, "Component model is not loaded"
    Set entity = Geom(kind, x, y, z, nx, ny, nz)
    Set doc = assemblyDoc
    Set ComponentGeom = component.GetCorrespondingEntity(entity)
    Require ComponentGeom, "Component entity mapping failed"
    Exit Function
Failed:
    message = Err.Description
    Set doc = assemblyDoc
    Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal width As Long) As Object
    Dim errors As Long
    Set CreateMate = doc.AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, width, errors)
    If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
    Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
    wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    Set feature = doc.FirstFeature()
    Do While Not feature Is Nothing
        If feature.GetTypeName2() = "RefPlane" Then
            If count = wanted Then Exit Do
            count = count + 1
        End If
        Set feature = feature.GetNextFeature()
    Loop
    Require feature, "Principal plane missing"
    doc.ClearSelection2 True
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
    If offset <> 0 Then
        Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
        Require feature, "Reference plane failed"
        Set feature = doc.FeatureByPositionReverse(0)
    End If
    Require feature, "Reference plane failed"
    Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
    Require segment, "Axis line failed"
    segment.ConstructionGeometry = True
    doc.SketchManager.Insert3DSketch True
    doc.ClearSelection2 True
    Pick segment, False, 0
    If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    Set WorldAxis = doc.FeatureByPositionReverse(0)
    Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    Set vertex = edge.GetStartVertex()
    Require vertex, "Variable fillet start vertex missing"
    point = vertex.GetPoint()
    vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
    For i = 0 To 1
        Set vertex = vertices(i)
        Require vertex, "Variable fillet endpoint missing"
        point = vertex.GetPoint()
        If PointDistance(point, startPoint) <= 0.0000001 Then
            radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
            radii(i) = endRadius
        Else
            Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
    If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
    EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
    PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal append As Boolean)
    Dim close As Variant
    close = face.GetClosestPointOn(point(0), point(1), point(2))
    If PointDistance(close, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, append, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object
    Set point = app.GetMathUtility().CreatePoint(Array(x, y, z))
    Set point = point.MultiplyTransform(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
    LocalPoint = point.ArrayData
End Function

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object
    doc.ClearSelection2 True
    If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    Set display = doc.AddDimension2(x, y, z)
    Require display, "Dimension creation failed"
    display.GetDimension2(0).SystemValue = size
End Sub

Private Function DesignId(ByVal index As Long) As String
    Select Case index
        Case 0: DesignId = "P01a"
        Case 1: DesignId = "P01b"
        Case 2: DesignId = "P02a"
        Case 3: DesignId = "P02b"
        Case 4: DesignId = "P03a"
        Case 5: DesignId = "P03b"
        Case 6: DesignId = "P04a"
        Case 7: DesignId = "P04b"
        Case 8: DesignId = "P04c"
        Case 9: DesignId = "P04d"
        Case 10: DesignId = "P04e"
        Case 11: DesignId = "P05a"
        Case 12: DesignId = "P05b"
        Case 13: DesignId = "P05c"
        Case 14: DesignId = "P05d"
        Case 15: DesignId = "P05e"
        Case 16: DesignId = "P05f"
        Case 17: DesignId = "P06a"
        Case 18: DesignId = "P06b"
        Case 19: DesignId = "P07a"
        Case 20: DesignId = "P07b"
        Case 21: DesignId = "P08a"
        Case 22: DesignId = "P08b"
        Case 23: DesignId = "P09a"
        Case 24: DesignId = "P09b"
        Case 25: DesignId = "P10a"
        Case 26: DesignId = "P10b"
        Case 27: DesignId = "P11a"
        Case 28: DesignId = "P11b"
        Case 29: DesignId = "P12a"
        Case 30: DesignId = "P12b"
        Case 31: DesignId = "P13a"
        Case 32: DesignId = "P13b"
        Case 33: DesignId = "P14a"
        Case 34: DesignId = "P14b"
        Case 35: DesignId = "P15a"
        Case 36: DesignId = "P15b"
        Case 37: DesignId = "P16a"
        Case 38: DesignId = "S01a"
        Case 39: DesignId = "S01b"
        Case 40: DesignId = "S02a"
        Case 41: DesignId = "S02b"
        Case 42: DesignId = "S02c"
        Case 43: DesignId = "S02d"
        Case 44: DesignId = "S02e"
        Case 45: DesignId = "S02f"
        Case 46: DesignId = "S02g"
        Case 47: DesignId = "S02h"
        Case 48: DesignId = "S02i"
        Case 49: DesignId = "S03a"
        Case 50: DesignId = "S03b"
        Case 51: DesignId = "S03c"
        Case 52: DesignId = "S03d"
        Case 53: DesignId = "S03e"
        Case 54: DesignId = "S03f"
        Case 55: DesignId = "S04a"
        Case 56: DesignId = "S04b"
        Case 57: DesignId = "S04c"
        Case 58: DesignId = "S04d"
        Case 59: DesignId = "S04e"
        Case 60: DesignId = "S04f"
        Case 61: DesignId = "S04g"
        Case 62: DesignId = "S05a"
        Case 63: DesignId = "S06a"
        Case 64: DesignId = "S06b"
        Case 65: DesignId = "S06c"
        Case 66: DesignId = "S06d"
        Case 67: DesignId = "S07a"
        Case 68: DesignId = "S07b"
        Case 69: DesignId = "S07c"
        Case 70: DesignId = "S13a"
        Case 71: DesignId = "S13b"
        Case 72: DesignId = "S13c"
        Case 73: DesignId = "S13d"
        Case 74: DesignId = "A01a"
        Case 75: DesignId = "A01b"
        Case 76: DesignId = "A01c"
        Case 77: DesignId = "A01d"
        Case 78: DesignId = "A01e"
        Case 79: DesignId = "A02a"
        Case 80: DesignId = "A02b"
        Case 81: DesignId = "A03a"
        Case 82: DesignId = "A03b"
        Case 83: DesignId = "A04a"
        Case 84: DesignId = "A04b"
        Case 85: DesignId = "A05a"
        Case 86: DesignId = "A05b"
        Case 87: DesignId = "A06a"
        Case 88: DesignId = "A06b"
        Case 89: DesignId = "A07a"
        Case 90: DesignId = "A07b"
        Case 91: DesignId = "A08a"
        Case 92: DesignId = "A08b"
        Case 93: DesignId = "A09a"
        Case 94: DesignId = "A09b"
        Case 95: DesignId = "A10a"
        Case 96: DesignId = "A10b"
        Case 97: DesignId = "D04a"
        Case 98: DesignId = "D05a"
    End Select
End Function

Private Function Unsupported(ByVal index As Long) As String
    Select Case index
        Case 0: Unsupported = ""
        Case 1: Unsupported = ""
        Case 2: Unsupported = ""
        Case 3: Unsupported = ""
        Case 4: Unsupported = ""
        Case 5: Unsupported = ""
        Case 6: Unsupported = ""
        Case 7: Unsupported = ""
        Case 8: Unsupported = ""
        Case 9: Unsupported = ""
        Case 10: Unsupported = ""
        Case 11: Unsupported = ""
        Case 12: Unsupported = ""
        Case 13: Unsupported = ""
        Case 14: Unsupported = ""
        Case 15: Unsupported = "chamfer reference-face orientation is not implemented"
        Case 16: Unsupported = "chamfer reference-face orientation is not implemented"
        Case 17: Unsupported = ""
        Case 18: Unsupported = ""
        Case 19: Unsupported = ""
        Case 20: Unsupported = ""
        Case 21: Unsupported = ""
        Case 22: Unsupported = ""
        Case 23: Unsupported = ""
        Case 24: Unsupported = ""
        Case 25: Unsupported = ""
        Case 26: Unsupported = ""
        Case 27: Unsupported = ""
        Case 28: Unsupported = ""
        Case 29: Unsupported = "app_specific parameter: native feature/state adapter is not implemented"
        Case 30: Unsupported = "app_specific parameter: native feature/state adapter is not implemented"
        Case 31: Unsupported = ""
        Case 32: Unsupported = ""
        Case 33: Unsupported = ""
        Case 34: Unsupported = ""
        Case 35: Unsupported = ""
        Case 36: Unsupported = ""
        Case 37: Unsupported = ""
        Case 38: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 39: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 40: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 41: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 42: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 43: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 44: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 45: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 46: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 47: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 48: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 49: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 50: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 51: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 52: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 53: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 54: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 55: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 56: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 57: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 58: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 59: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 60: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 61: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 62: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 63: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 64: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 65: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 66: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 67: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 68: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 69: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 70: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 71: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 72: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 73: Unsupported = "sheetmetal base_flange: bend, relief and corner-rule feature data are not implemented"
        Case 74: Unsupported = ""
        Case 75: Unsupported = ""
        Case 76: Unsupported = ""
        Case 77: Unsupported = ""
        Case 78: Unsupported = ""
        Case 79: Unsupported = ""
        Case 80: Unsupported = ""
        Case 81: Unsupported = ""
        Case 82: Unsupported = ""
        Case 83: Unsupported = ""
        Case 84: Unsupported = ""
        Case 85: Unsupported = ""
        Case 86: Unsupported = ""
        Case 87: Unsupported = "assembly constraint: tangent solution-side selection is not implemented"
        Case 88: Unsupported = "assembly constraint: tangent solution-side selection is not implemented"
        Case 89: Unsupported = ""
        Case 90: Unsupported = ""
        Case 91: Unsupported = "app_specific configuration: native feature/state adapter is not implemented"
        Case 92: Unsupported = "app_specific configuration: native feature/state adapter is not implemented"
        Case 93: Unsupported = "app_specific display_state: native feature/state adapter is not implemented"
        Case 94: Unsupported = "app_specific display_state: native feature/state adapter is not implemented"
        Case 95: Unsupported = ""
        Case 96: Unsupported = ""
        Case 97: Unsupported = ""
        Case 98: Unsupported = "drawing: sheet templates, projected views, model dimensions and DXF export adapter are not implemented"
    End Select
End Function

Private Sub BuildDesign(ByVal index As Long)
    Select Case index
        Case 0: Build0
        Case 1: Build1
        Case 2: Build2
        Case 3: Build3
        Case 4: Build4
        Case 5: Build5
        Case 6: Build6
        Case 7: Build7
        Case 8: Build8
        Case 9: Build9
        Case 10: Build10
        Case 11: Build11
        Case 12: Build12
        Case 13: Build13
        Case 14: Build14
        Case 15: Build15
        Case 16: Build16
        Case 17: Build17
        Case 18: Build18
        Case 19: Build19
        Case 20: Build20
        Case 21: Build21
        Case 22: Build22
        Case 23: Build23
        Case 24: Build24
        Case 25: Build25
        Case 26: Build26
        Case 27: Build27
        Case 28: Build28
        Case 29: Build29
        Case 30: Build30
        Case 31: Build31
        Case 32: Build32
        Case 33: Build33
        Case 34: Build34
        Case 35: Build35
        Case 36: Build36
        Case 37: Build37
        Case 38: Build38
        Case 39: Build39
        Case 40: Build40
        Case 41: Build41
        Case 42: Build42
        Case 43: Build43
        Case 44: Build44
        Case 45: Build45
        Case 46: Build46
        Case 47: Build47
        Case 48: Build48
        Case 49: Build49
        Case 50: Build50
        Case 51: Build51
        Case 52: Build52
        Case 53: Build53
        Case 54: Build54
        Case 55: Build55
        Case 56: Build56
        Case 57: Build57
        Case 58: Build58
        Case 59: Build59
        Case 60: Build60
        Case 61: Build61
        Case 62: Build62
        Case 63: Build63
        Case 64: Build64
        Case 65: Build65
        Case 66: Build66
        Case 67: Build67
        Case 68: Build68
        Case 69: Build69
        Case 70: Build70
        Case 71: Build71
        Case 72: Build72
        Case 73: Build73
        Case 74: Build74
        Case 75: Build75
        Case 76: Build76
        Case 77: Build77
        Case 78: Build78
        Case 79: Build79
        Case 80: Build80
        Case 81: Build81
        Case 82: Build82
        Case 83: Build83
        Case 84: Build84
        Case 85: Build85
        Case 86: Build86
        Case 87: Build87
        Case 88: Build88
        Case 89: Build89
        Case 90: Build90
        Case 91: Build91
        Case 92: Build92
        Case 93: Build93
        Case 94: Build94
        Case 95: Build95
        Case 96: Build96
        Case 97: Build97
        Case 98: Build98
    End Select
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
    Select Case index
        Case 0: IsAssembly = False
        Case 1: IsAssembly = False
        Case 2: IsAssembly = False
        Case 3: IsAssembly = False
        Case 4: IsAssembly = False
        Case 5: IsAssembly = False
        Case 6: IsAssembly = False
        Case 7: IsAssembly = False
        Case 8: IsAssembly = False
        Case 9: IsAssembly = False
        Case 10: IsAssembly = False
        Case 11: IsAssembly = False
        Case 12: IsAssembly = False
        Case 13: IsAssembly = False
        Case 14: IsAssembly = False
        Case 15: IsAssembly = False
        Case 16: IsAssembly = False
        Case 17: IsAssembly = False
        Case 18: IsAssembly = False
        Case 19: IsAssembly = False
        Case 20: IsAssembly = False
        Case 21: IsAssembly = False
        Case 22: IsAssembly = False
        Case 23: IsAssembly = False
        Case 24: IsAssembly = False
        Case 25: IsAssembly = False
        Case 26: IsAssembly = False
        Case 27: IsAssembly = False
        Case 28: IsAssembly = False
        Case 29: IsAssembly = False
        Case 30: IsAssembly = False
        Case 31: IsAssembly = False
        Case 32: IsAssembly = False
        Case 33: IsAssembly = False
        Case 34: IsAssembly = False
        Case 35: IsAssembly = False
        Case 36: IsAssembly = False
        Case 37: IsAssembly = False
        Case 38: IsAssembly = False
        Case 39: IsAssembly = False
        Case 40: IsAssembly = False
        Case 41: IsAssembly = False
        Case 42: IsAssembly = False
        Case 43: IsAssembly = False
        Case 44: IsAssembly = False
        Case 45: IsAssembly = False
        Case 46: IsAssembly = False
        Case 47: IsAssembly = False
        Case 48: IsAssembly = False
        Case 49: IsAssembly = False
        Case 50: IsAssembly = False
        Case 51: IsAssembly = False
        Case 52: IsAssembly = False
        Case 53: IsAssembly = False
        Case 54: IsAssembly = False
        Case 55: IsAssembly = False
        Case 56: IsAssembly = False
        Case 57: IsAssembly = False
        Case 58: IsAssembly = False
        Case 59: IsAssembly = False
        Case 60: IsAssembly = False
        Case 61: IsAssembly = False
        Case 62: IsAssembly = False
        Case 63: IsAssembly = False
        Case 64: IsAssembly = False
        Case 65: IsAssembly = False
        Case 66: IsAssembly = False
        Case 67: IsAssembly = False
        Case 68: IsAssembly = False
        Case 69: IsAssembly = False
        Case 70: IsAssembly = False
        Case 71: IsAssembly = False
        Case 72: IsAssembly = False
        Case 73: IsAssembly = False
        Case 74: IsAssembly = True
        Case 75: IsAssembly = True
        Case 76: IsAssembly = True
        Case 77: IsAssembly = True
        Case 78: IsAssembly = True
        Case 79: IsAssembly = True
        Case 80: IsAssembly = True
        Case 81: IsAssembly = True
        Case 82: IsAssembly = True
        Case 83: IsAssembly = True
        Case 84: IsAssembly = True
        Case 85: IsAssembly = True
        Case 86: IsAssembly = True
        Case 87: IsAssembly = True
        Case 88: IsAssembly = True
        Case 89: IsAssembly = True
        Case 90: IsAssembly = True
        Case 91: IsAssembly = True
        Case 92: IsAssembly = True
        Case 93: IsAssembly = True
        Case 94: IsAssembly = True
        Case 95: IsAssembly = True
        Case 96: IsAssembly = True
        Case 97: IsAssembly = False
        Case 98: IsAssembly = False
    End Select
End Function

Private Function MissingDependency(ByVal index As Long, ByVal folder As String) As String
    Select Case index
        Case 0
        Case 1
        Case 2
        Case 3
        Case 4
        Case 5
        Case 6
        Case 7
        Case 8
        Case 9
        Case 10
        Case 11
        Case 12
        Case 13
        Case 14
        Case 15
        Case 16
        Case 17
        Case 18
        Case 19
        Case 20
        Case 21
        Case 22
        Case 23
        Case 24
        Case 25
        Case 26
        Case 27
        Case 28
        Case 29
        Case 30
        Case 31
        Case 32
        Case 33
        Case 34
        Case 35
        Case 36
        Case 37
        Case 38
        Case 39
        Case 40
        Case 41
        Case 42
        Case 43
        Case 44
        Case 45
        Case 46
        Case 47
        Case 48
        Case 49
        Case 50
        Case 51
        Case 52
        Case 53
        Case 54
        Case 55
        Case 56
        Case 57
        Case 58
        Case 59
        Case 60
        Case 61
        Case 62
        Case 63
        Case 64
        Case 65
        Case 66
        Case 67
        Case 68
        Case 69
        Case 70
        Case 71
        Case 72
        Case 73
        Case 74
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
            If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
            If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
            If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
            If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
            If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
            If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.02#, 0.0#, 0.0#)
    q = LocalPoint(0.03#, 0.0#, 0.04#)
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    doc.EditSketch
    p = LocalPoint(0#, 0#, 0#)
    q = LocalPoint(0.0#, 0.0#, 0.01#)
    If Abs(q(2)) > 0.0000001 Or Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2) < 0.0000001 Then Err.Raise 5, , "Axis must lie in sketch plane"
    Set segment = doc.SketchManager.CreateCenterLine(p(0), p(1), p(2), q(0), q(1), q(2))
    doc.SketchManager.InsertSketch True
    doc.ClearSelection2 True
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    Pick segment, True, 4
    Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
    Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.02#, 0.0#, 0.0#)
    q = LocalPoint(0.03#, 0.0#, 0.04#)
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    doc.EditSketch
    p = LocalPoint(0#, 0#, 0#)
    q = LocalPoint(0.0#, 0.0#, 0.01#)
    If Abs(q(2)) > 0.0000001 Or Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2) < 0.0000001 Then Err.Raise 5, , "Axis must lie in sketch plane"
    Set segment = doc.SketchManager.CreateCenterLine(p(0), p(1), p(2), q(0), q(1), q(2))
    doc.SketchManager.InsertSketch True
    doc.ClearSelection2 True
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    Pick segment, True, 4
    Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
    Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.005#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(0.0#, 8.0#, 139.0#, "M5", 1.0#, 0.005#, 0.0#, -1.0#, 0.009000000000000001#, 0.003#, 0.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#), False, 1
    Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
    Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#), False, 1
    Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
    Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#), False, 1
    Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#), True, 1
    Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
    Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#)
    radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
    Pick segment, False, 1
    Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
    Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#)
    radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
    Pick segment, False, 1
    Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
    Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1.0#, 0.0#, 0.0#), False, 0
    Set feature = doc.FeatureManager.InsertFeatureChamfer(4.0#, 1.0#, 0.001#, 0.7853981633974483#, 0.0#, 0.0#, 0.0#, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1.0#, 0.0#, 0.0#), False, 0
    Set feature = doc.FeatureManager.InsertFeatureChamfer(4.0#, 1.0#, 0.0015#, 0.7853981633974483#, 0.0#, 0.0#, 0.0#, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1.0#, 0.0#, 0.0#), False, 0
    Set feature = doc.FeatureManager.InsertFeatureChamfer(4.0#, 2.0#, 0.0#, 0.0#, 0.0#, 0.001#, 0.002#, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1.0#, 0.0#, 0.0#), False, 0
    Set feature = doc.FeatureManager.InsertFeatureChamfer(4.0#, 2.0#, 0.0#, 0.0#, 0.0#, 0.002#, 0.001#, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build15()

End Sub

Private Sub Build16()

End Sub

Private Sub Build17()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), False, 1
    doc.InsertFeatureShell 0.0015#, False
    Set feature = doc.FeatureByPositionReverse(0)
    Require feature, "Shell API created no feature"
    If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
    Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Pick Geom("face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), False, 1
    doc.InsertFeatureShell 0.002#, False
    Set feature = doc.FeatureByPositionReverse(0)
    Require feature, "Shell API created no feature"
    If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
    Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = LocalPoint(0.06#, 0.04#, 0.0#)
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.004#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "hole", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(1.0#, 0.0#, 0.0#)
    Set axis2 = WorldAxis(0.0#, 1.0#, 0.0#)
    doc.ClearSelection2 True
    If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
    Set feature = Ref("hole")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    Set feature = doc.FeatureManager.FeatureLinearPattern3(3.0#, 0.01#, 2.0#, 0.01#, False, False, "", "", False, False)
    Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = LocalPoint(0.06#, 0.04#, 0.0#)
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.004#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "hole", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(1.0#, 0.0#, 0.0#)
    Set axis2 = WorldAxis(0.0#, 1.0#, 0.0#)
    doc.ClearSelection2 True
    If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
    Set feature = Ref("hole")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    Set feature = doc.FeatureManager.FeatureLinearPattern3(4.0#, 0.01#, 2.0#, 0.01#, False, False, "", "", False, False)
    Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
    Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.006#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "hole", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(0.0#, 0.0#, 1.0#)
    doc.ClearSelection2 True
    If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    Set feature = Ref("hole")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    Set feature = doc.FeatureManager.FeatureCircularPattern4(6.0#, 6.283185307179586#, False, "", False, True, False)
    Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
    Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.006#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "hole", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(0.0#, 0.0#, 1.0#)
    doc.ClearSelection2 True
    If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    Set feature = Ref("hole")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    Set feature = doc.FeatureManager.FeatureCircularPattern4(8.0#, 6.283185307179586#, False, "", False, True, False)
    Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0.0#, 1.0#, 0.0#), 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.015#, 0.005#)
    q = p
    p(0) = p(0) - 0.0025#
    p(1) = p(1) - 0.0025#
    q(0) = q(0) + 0.0025#
    q(1) = q(1) + 0.0025#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "boss_profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
    Remember "boss", feature
    doc.ClearSelection2 True
    Set feature = ReferencePlane("XZ", 0.0#)
    doc.ClearSelection2 True
    If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
    Set feature = Ref("boss")
    If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
    Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0.0#, 1.0#, 0.0#), 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.015#, 0.005#)
    q = p
    p(0) = p(0) - 0.003#
    p(1) = p(1) - 0.0025#
    q(0) = q(0) + 0.003#
    q(1) = q(1) + 0.0025#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "boss_profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
    Remember "boss", feature
    doc.ClearSelection2 True
    Set feature = ReferencePlane("XZ", 0.0#)
    doc.ClearSelection2 True
    If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
    Set feature = Ref("boss")
    If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
    Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = LocalPoint(0.03#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.03#, 0.0#, 0.0#)
    q = LocalPoint(0.04#, 0.01#, 0.0#)
    middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
    Dimension segment, 0.01#, middle(0), middle(1), middle(2)
    p = LocalPoint(0.04#, 0.01#, 0.0#)
    q = LocalPoint(0.04#, 0.03#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "path", feature
    doc.ClearSelection2 True
    StartSketch "YZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
    Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("profile")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = Ref("path")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = LocalPoint(0.03#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.03#, 0.0#, 0.0#)
    q = LocalPoint(0.04#, 0.01#, 0.0#)
    middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
    Dimension segment, 0.01#, middle(0), middle(1), middle(2)
    p = LocalPoint(0.04#, 0.01#, 0.0#)
    q = LocalPoint(0.04#, 0.03#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "path", feature
    doc.ClearSelection2 True
    StartSketch "YZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
    Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("profile")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = Ref("path")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.01#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.01#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "bottom", feature
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.03#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.03#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
    Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "top", feature
    doc.ClearSelection2 True
    Set feature = Ref("bottom")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
    Set feature = Ref("top")
    If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
    Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.01#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.01#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "bottom", feature
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.04#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.04#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
    Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "top", feature
    doc.ClearSelection2 True
    Set feature = Ref("bottom")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
    Set feature = Ref("top")
    If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
    Remember "2", feature
End Sub

Private Sub Build29()

End Sub

Private Sub Build30()

End Sub

Private Sub Build31()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.015#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.015#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
    Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.02#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.02#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
    Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set active = doc.SketchManager.ActiveSketch
    p = Array(0.0#, 0.0#, 0.0#)
    q = Array(0.02#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = Array(0.02#, 0.0#, 0.0#)
    q = Array(0.02#, 0.02#, 0.01#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set feature = active.GetFeature()
    Remember "path", feature
    doc.ClearSelection2 True
    StartSketch "YZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
    Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("profile")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = Ref("path")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set active = doc.SketchManager.ActiveSketch
    p = Array(0.0#, 0.0#, 0.0#)
    q = Array(0.02#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = Array(0.02#, 0.0#, 0.0#)
    q = Array(0.02#, 0.02#, 0.015#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    doc.ClearSelection2 True
    doc.SketchManager.Insert3DSketch True
    Set feature = active.GetFeature()
    Remember "path", feature
    doc.ClearSelection2 True
    StartSketch "YZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
    Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "profile", feature
    doc.ClearSelection2 True
    Set feature = Ref("profile")
    If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = Ref("path")
    If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
    Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = doc
    support.MaterialPropertyValues = Array(1.0#, 0.0#, 0.0#, 0.3#, 0.8#, 0.3#, 0.3#, 0.0#, 0.0#)
    doc.GraphicsRedraw2
    Set feature = lastFeature
    Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim active As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = p
    p(0) = p(0) - 0.01#
    p(1) = p(1) - 0.015#
    q(0) = q(0) + 0.01#
    q(1) = q(1) + 0.015#
    segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
    Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
    Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = doc
    support.MaterialPropertyValues = Array(1.0#, 0.0#, 0.0#, 0.3#, 0.8#, 0.3#, 0.3#, 0.0#, 0.0#)
    doc.GraphicsRedraw2
    Set feature = lastFeature
    Remember "2", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#)
    support.MaterialPropertyValues = Array(0.0#, 0.0#, 1.0#, 0.3#, 0.8#, 0.3#, 0.3#, 0.0#, 0.0#)
    doc.GraphicsRedraw2
    Set feature = lastFeature
    Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    doc.ClearSelection2 True
    StartSketch "XY", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
    Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
End Sub

Private Sub Build38()

End Sub

Private Sub Build39()

End Sub

Private Sub Build40()

End Sub

Private Sub Build41()

End Sub

Private Sub Build42()

End Sub

Private Sub Build43()

End Sub

Private Sub Build44()

End Sub

Private Sub Build45()

End Sub

Private Sub Build46()

End Sub

Private Sub Build47()

End Sub

Private Sub Build48()

End Sub

Private Sub Build49()

End Sub

Private Sub Build50()

End Sub

Private Sub Build51()

End Sub

Private Sub Build52()

End Sub

Private Sub Build53()

End Sub

Private Sub Build54()

End Sub

Private Sub Build55()

End Sub

Private Sub Build56()

End Sub

Private Sub Build57()

End Sub

Private Sub Build58()

End Sub

Private Sub Build59()

End Sub

Private Sub Build60()

End Sub

Private Sub Build61()

End Sub

Private Sub Build62()

End Sub

Private Sub Build63()

End Sub

Private Sub Build64()

End Sub

Private Sub Build65()

End Sub

Private Sub Build66()

End Sub

Private Sub Build67()

End Sub

Private Sub Build68()

End Sub

Private Sub Build69()

End Sub

Private Sub Build70()

End Sub

Private Sub Build71()

End Sub

Private Sub Build72()

End Sub

Private Sub Build73()

End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set feature = components("block")
    Ground feature, False
    Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set feature = components("ring")
    Ground feature, True
    Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set feature = components("ring")
    feature.Visible = 0
    Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set feature = components("ring")
    If feature.SetSuppression2(0) <> 0 Then Err.Raise 5, , "Component suppression failed"
    Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), False, 1
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), True, 1
    Set feature = CreateMate(0.0#, 1.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), False, 1
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), True, 1
    Set feature = CreateMate(5.0#, 1.0#, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), False, 1
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, 1
    Set feature = CreateMate(0.0#, 0.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), False, 1
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#), True, 1
    Set feature = CreateMate(5.0#, 0.0#, False, 0.005#, 0.005#, 0.005#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), False, 1
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0.0#, 0.0#, 1.0#), True, 1
    Set feature = CreateMate(6.0#, 2.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0.0#, 0.0#, 1.0#), False, 1
    Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0.0#, 0.0#, 1.0#), True, 1
    Set feature = CreateMate(6.0#, 2.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P03a", "P03a", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P16a", "P16a", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#), False, 1
    Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0.0#, 1.0#, 0.0#), True, 1
    Set feature = CreateMate(1.0#, 2.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    doc.ClearSelection2 True
    Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#), False, 1
    Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0.0#, 1.0#, 0.0#), True, 1
    Set feature = CreateMate(0.0#, 1.0#, False, 0.0#, 0.0#, 0.0#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P03a", "P03a", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P16a", "P16a", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    doc.ClearSelection2 True
    Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#), False, 1
    Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0.0#, 1.0#, 0.0#), True, 1
    Set feature = CreateMate(1.0#, 2.0#, False, 0.002#, 0.002#, 0.002#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    doc.ClearSelection2 True
    Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#), False, 1
    Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0.0#, 1.0#, 0.0#), True, 1
    Set feature = CreateMate(5.0#, 1.0#, False, 0.002#, 0.002#, 0.002#, 1.0#, 1.0#, 0.0#, 0.0#, 0.0#, False, False, 0.0#)
    Remember "2", feature
End Sub

Private Sub Build87()

End Sub

Private Sub Build88()

End Sub

Private Sub Build89()
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(1.0#, 0.0#, 0.0#)
    Set axis2 = WorldAxis(0.0#, 1.0#, 0.0#)
    doc.ClearSelection2 True
    Set feature = components("ring")
    If Not feature.Select4(False, Nothing, False) Then Err.Raise 5, , "Component pattern selection failed"
    If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    Set feature = doc.FeatureManager.FeatureLinearPattern3(3.0#, 0.07#, 1.0#, 0.07#, False, False, "", "", False, False)
    Remember "2", feature
End Sub

Private Sub Build90()
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set axis1 = WorldAxis(1.0#, 0.0#, 0.0#)
    Set axis2 = WorldAxis(0.0#, 1.0#, 0.0#)
    doc.ClearSelection2 True
    Set feature = components("ring")
    If Not feature.Select4(False, Nothing, False) Then Err.Raise 5, , "Component pattern selection failed"
    If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    Set feature = doc.FeatureManager.FeatureLinearPattern3(4.0#, 0.07#, 1.0#, 0.07#, False, False, "", "", False, False)
    Remember "2", feature
End Sub

Private Sub Build91()

End Sub

Private Sub Build92()

End Sub

Private Sub Build93()

End Sub

Private Sub Build94()

End Sub

Private Sub Build95()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = components("block")
    support.MaterialPropertyValues = Array(0.0#, 0.0#, 1.0#, 0.3#, 0.8#, 0.3#, 0.3#, 0.0#, 0.0#)
    doc.GraphicsRedraw2
    Set feature = lastFeature
    Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P01a", "block", transform, True)
    Remember "0", feature
    doc.ClearSelection2 True
    transform = Array(1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#, 1.0#, 0.1#, 0.0#, 0.0#, 1.0#, 0.0#, 0.0#, 0.0#)
    Set feature = InsertComponent("P02a", "ring", transform, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = components("block")
    support.MaterialPropertyValues = Array(0.0#, 1.0#, 0.0#, 0.3#, 0.8#, 0.3#, 0.3#, 0.0#, 0.0#)
    doc.GraphicsRedraw2
    Set feature = lastFeature
    Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim active As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    doc.ClearSelection2 True
    StartSketch "XZ", Nothing, 0.0#
    Set active = doc.SketchManager.ActiveSketch
    p = LocalPoint(0.0#, 0.0#, 0.0#)
    q = LocalPoint(0.04#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.04#, 0.0#, 0.0#)
    q = LocalPoint(0.04#, 0.0#, 0.005#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.04#, 0.0#, 0.005#)
    q = LocalPoint(0.005#, 0.0#, 0.005#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.005#, 0.0#, 0.005#)
    q = LocalPoint(0.005#, 0.0#, 0.03#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.005#, 0.0#, 0.03#)
    q = LocalPoint(0.0#, 0.0#, 0.03#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    p = LocalPoint(0.0#, 0.0#, 0.03#)
    q = LocalPoint(0.0#, 0.0#, 0.0#)
    Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
    segment.ConstructionGeometry = False
    Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    doc.ClearSelection2 True
    doc.SketchManager.InsertSketch True
    Set feature = active.GetFeature()
    Remember "0", feature
    doc.ClearSelection2 True
    Set feature = Ref("last")
    If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    Set feature = doc.FeatureManager.FeatureExtrusion2(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
    Remember "1", feature
    doc.ClearSelection2 True
    Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0.0#, 0.0#, 1.0#)
    HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0.0#, 0.0#, 1.0#), False
    Set feature = doc.FeatureManager.HoleWizard5(2.0#, 8.0#, 144.0#, "M5", 1.0#, 0.006#, 0.0#, -1.0#, 0.0#, 3.141592653589793#, 0.0#, 0.0#, 0.0#, 0.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
    Remember "2", feature
End Sub

Private Sub Build98()

End Sub
