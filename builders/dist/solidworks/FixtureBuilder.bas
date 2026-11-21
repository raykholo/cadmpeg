Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
Private Const swInputDimValOnCreate As Long = 10
Private Const swShowErrorsEveryRebuild As Long = 77
Private Const swRebuildActiveDoc As Long = 2
Private Const swWarnSaveUpdateErrors As Long = 329
Private Const swRebuildErrorAction As Long = 306
Private Const swContinueResponse_Stop As Long = 1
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
Private stepLabel As String
Private currentIdentity As String

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, rows As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String
37     On Error GoTo Fatal
38     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
40     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
42     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
43     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
45     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
47     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
48     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
50     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
52     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
53     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
55     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
57     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
58     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
60     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
62     revision = app.RevisionNumber()
63     pieces = Split(revision, ".")
64     version = CStr(CLng(pieces(0)) + 1992)
65     build = "0"
66     If UBound(pieces) > 0 Then
67         build = pieces(1)
68         For i = 2 To UBound(pieces)
69             build = build & "-" & pieces(i)
        Next i
    End If
72     target = InputBox("Existing output folder", "Fixture builder", CurDir$)
73     If Len(target) = 0 Then GoTo Cleanup
74     Set fs = CreateObject("Scripting.FileSystemObject")
75     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
77     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
80     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder"
82     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
84     oldStep = app.GetUserPreferenceIntegerValue(78)
85     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
87     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
88     rows = "["
89     For i = 0 To 99 - 1
90         If i > 0 Then rows = rows & ","
91         rows = rows & RunDesign(i, folder, version, build, CLng(pieces(0)))
    Next i
93     rows = rows & "]"
    stepLabel = currentIdentity & ": BuildPath"
95     WriteUtf8 fs.BuildPath(folder, "results.json"), rows
96     Set shellApp = CreateObject("WScript.Shell")
97     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
101     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
102     finalMessage = "Created " & root & ".zip"
103     GoTo Cleanup
Fatal:
105     finalMessage = stepLabel & " (line " & CStr(Erl) & "): " & Err.Description
106     Resume Cleanup
Cleanup:
108     On Error Resume Next
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
110     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
112     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
114     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
116     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
118     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
119     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Function RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long) As String
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
127     On Error GoTo Failed
128     started = Timer
129     identity = DesignId(index)
130     currentIdentity = identity
131     stepLabel = identity & ": preflight"
132     status = "failed"
133     files = "[]"
134     currentFolder = folder
135     message = Unsupported(index)
136     If Len(message) = 0 Then message = MissingDependency(index, folder)
137     If major < 26 Then message = "needs SolidWorks 2018+"
138     If Len(message) > 0 Then
139         status = "not_scripted"
140         GoTo Finished
    End If
142     Set refs = CreateObject("Scripting.Dictionary")
143     Set components = CreateObject("Scripting.Dictionary")
144     Set loadedDocs = New Collection
145     Set lastFeature = Nothing
146     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
148     Set doc = app.NewDocument(template, 0, 0#, 0#)
149     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
151     oldFeatureErrors = doc.ShowFeatureErrorDialog
152     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
154     doc.ShowFeatureErrorDialog = False
155     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
157     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
158     Set fs = CreateObject("Scripting.FileSystemObject")
159     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
160     stepFile = identity & ".step"
161     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
163     SaveFile fs.BuildPath(folder, native)
164     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
166     SaveFile fs.BuildPath(folder, stepFile)
167     status = "ok"
168     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
169     GoTo Finished
Failed:
171     message = stepLabel & " (line " & CStr(Erl) & "): " & Err.Description
Finished:
173     On Error Resume Next
174     If status <> "ok" Then
175         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
177         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
179         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
181         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
183     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
185         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
187         app.CloseDoc doc.GetTitle()
    End If
189     Set doc = Nothing
190     If Not loadedDocs Is Nothing Then
191         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
193             app.CloseDoc CStr(title)
        Next title
    End If
196     Set loadedDocs = Nothing
197     elapsed = Timer - started
198     If elapsed < 0 Then elapsed = elapsed + 86400#
199     RunDesign = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
End Function

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
207     Set fs = CreateObject("Scripting.FileSystemObject")
208     If Len(tried) > 0 Then tried = tried & "; "
209     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
211     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
218     Set fs = CreateObject("Scripting.FileSystemObject")
219     Select Case kind
        Case "part"
221             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
223             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
225             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
227     If Len(override) > 0 Then
228         candidate = TryTemplate(override, tried)
229         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
232     defaultTemplate = app.GetUserPreferenceStringValue(preference)
233     If Len(defaultTemplate) > 0 Then
234         candidate = TryTemplate(defaultTemplate, tried)
235         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
238     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
240     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
242     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
244     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
246     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
248     extension = fs.GetExtensionName(filename)
249     For Each folder In Split(folders, ";")
250         folder = Trim$(CStr(folder))
251         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
253             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
254             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
256             match = fs.BuildPath(folder, "*." & extension)
257             If Len(tried) > 0 Then tried = tried & "; "
258             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
260             If fs.FolderExists(folder) Then
261                 match = Dir$(match)
262                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
264                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
265                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
266                     match = Dir$()
                Loop
            End If
        End If
    Next folder
271     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
275     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
281     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
282     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
288     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
290     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
292     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
294     Set manager = doc.Extension.CustomPropertyManager("")
295     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
297         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
299         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
302     configs = doc.GetConfigurationNames()
303     If Not IsEmpty(configs) Then
304         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
306             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
307             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
309                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
311                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
318     text = Replace(text, "\", "\\")
319     text = Replace(text, Chr$(34), "\" & Chr$(34))
320     text = Replace(text, vbCr, "\r")
321     text = Replace(text, vbLf, "\n")
322     text = Replace(text, vbTab, "\t")
323     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
328     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
329     Set regex = CreateObject("VBScript.RegExp")
    stepLabel = currentIdentity & ": Global"
331     regex.Global = True
    stepLabel = currentIdentity & ": Pattern"
333     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
    stepLabel = currentIdentity & ": Replace"
335     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binary As Object
340     Set stream = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
342     stream.Type = 2
    stepLabel = currentIdentity & ": Charset"
344     stream.Charset = "utf-8"
    stepLabel = currentIdentity & ": Open"
346     stream.Open
    stepLabel = currentIdentity & ": WriteText"
348     stream.WriteText text
    stepLabel = currentIdentity & ": Position"
350     stream.Position = 0
    stepLabel = currentIdentity & ": Type"
352     stream.Type = 1
    stepLabel = currentIdentity & ": Position"
354     stream.Position = 3
355     Set binary = CreateObject("ADODB.Stream")
    stepLabel = currentIdentity & ": Type"
357     binary.Type = 1
    stepLabel = currentIdentity & ": Open"
359     binary.Open
    stepLabel = currentIdentity & ": CopyTo"
361     stream.CopyTo binary
    stepLabel = currentIdentity & ": SaveToFile"
363     binary.SaveToFile path, 2
    stepLabel = currentIdentity & ": Close"
365     binary.Close
    stepLabel = currentIdentity & ": Close"
367     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
371     If itemName = "last" Then
372         Set Ref = lastFeature
    Else
374         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
379     Require feature, "Feature API returned no feature"
380     Set lastFeature = feature
381     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
383     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
387     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
391     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal append As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    stepLabel = currentIdentity & ": CreateSelectData"
397     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
399     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
401     If TypeOf entity Is SldWorks.SketchSegment Then
402         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4"
404         If Not sketchSegment.Select4(append, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
406         Set topology = entity
    stepLabel = currentIdentity & ": Select4"
408         If Not topology.Select4(append, data) Then Err.Raise 5, , "Entity selection failed"
    End If
End Sub

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
    stepLabel = currentIdentity & ": GetBodies2"
417     bodies = PartDocument(doc).GetBodies2(0, False)
418     If Not IsEmpty(bodies) Then
419         For Each body In bodies
420             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
422                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
425                 entities = body.GetEdges()
            End If
427             If Not IsEmpty(entities) Then
428                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
430                     closeFlag = entity.GetClosestPointOn(x, y, z)
431                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
432                     matches = False
433                     If distance <= 0.0000001 ^ 2 Then
434                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
436                             normal = entity.Normal
437                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
440                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
442                             tangent = curve.Evaluate2(closeFlag(3), 1)
443                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
444                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
447                     If matches Then
448                         count = count + 1
449                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
455     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
461     doc.ClearSelection2 True
462     If Not face Is Nothing Then
463         Pick face, False, 0
    Else
465         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
467         Set feature = doc.FirstFeature()
468         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
470             If feature.GetTypeName2() = "RefPlane" Then
471                 If count = wanted Then Exit Do
472                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
475             Set feature = feature.GetNextFeature()
        Loop
477         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2"
479         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
480         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
482             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
483             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
485             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
487             Set feature = doc.FeatureByPositionReverse(0)
    stepLabel = currentIdentity & ": Select2"
489             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch"
493     doc.SketchManager.InsertSketch True
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
498     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
500     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
501     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
502     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
504     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
506     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
507     Require active, "Assembly activation failed"
508     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
510     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
511     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
513     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
514     Set components(itemName) = component
515     Ground component, grounded
516     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
521     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4"
523     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
524     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
526         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
529         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
535     Set assemblyDoc = doc
536     On Error GoTo Failed
537     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
539     Set doc = component.GetModelDoc2()
540     Require doc, "Component model is not loaded"
541     Set entity = Geom(kind, x, y, z, nx, ny, nz)
542     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
544     Set ComponentGeom = component.GetCorrespondingEntity(entity)
545     Require ComponentGeom, "Component entity mapping failed"
546     Exit Function
Failed:
548     message = "(line " & CStr(Erl) & "): " & Err.Description
549     Set doc = assemblyDoc
550     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
556     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
557     If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
558     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
563     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
565     Set feature = doc.FirstFeature()
566     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
568         If feature.GetTypeName2() = "RefPlane" Then
569             If count = wanted Then Exit Do
570             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
573         Set feature = feature.GetNextFeature()
    Loop
575     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
577     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
579     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
580     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
582         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
583         Require feature, "Reference plane failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
585         Set feature = doc.FeatureByPositionReverse(0)
    End If
587     Require feature, "Reference plane failed"
588     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
594     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
596     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine"
598     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
599     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
601     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch"
603     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
605     doc.ClearSelection2 True
606     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
608     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
610     Set WorldAxis = doc.FeatureByPositionReverse(0)
611     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
617     Set vertex = edge.GetStartVertex()
618     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
620     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
622     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
623     For i = 0 To 1
624         Set vertex = vertices(i)
625         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
627         point = vertex.GetPoint()
628         If PointDistance(point, startPoint) <= 0.0000001 Then
629             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
631             radii(i) = endRadius
        Else
633             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
636     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
637     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
641     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal append As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
647     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
648     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay"
650     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, append, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
655     ReDim result(LBound(values) To UBound(values))
656     For i = LBound(values) To UBound(values)
657         result(i) = CDbl(values(i))
    Next i
659     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double
664     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint"
666     Set point = app.GetMathUtility().CreatePoint(coordinates)
667     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": MultiplyTransform"
669     Set point = point.MultiplyTransform(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
670     Require point, "Math point transform failed"
    stepLabel = currentIdentity & ": ArrayData"
672     LocalPoint = point.ArrayData
End Function

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4"
680     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
682     Set display = doc.AddDimension2(x, y, z)
683     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
685     Set value = display.GetDimension2(0)
686     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
688     value.SystemValue = size
End Sub

Private Function DesignId(ByVal index As Long) As String
692     Select Case index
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
796     Select Case index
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
900     Select Case index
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
1004     Select Case index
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
1108     Select Case index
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
1184             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1185             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
1187             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1188             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
1190             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1191             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
1193             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1194             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
1196             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1197             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
1199             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1200             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
1202             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1203             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
1205             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1206             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
1208             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1209             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
1211             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1212             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
1214             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1215             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
1217             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1218             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
1220             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1221             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
1223             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1224             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
1226             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1227             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
1229             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1230             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
1232             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1233             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
1235             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1236             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
1238             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1239             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
1241             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1242             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
1244             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1245             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
1247             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1248             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
1250             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1251             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1263     doc.ClearSelection2 True
1264     StartSketch "XY", Nothing, 0.0#
1265     p = LocalPoint(0.0#, 0.0#, 0.0#)
1266     q = p
1267     p(0) = p(0) - 0.01#
1268     p(1) = p(1) - 0.015#
1269     q(0) = q(0) + 0.01#
1270     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1273     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1274     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1275     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1277     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1279     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1281     Set feature = doc.FeatureByPositionReverse(0)
1282     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1284     doc.ClearSelection2 True
1285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1290     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1299     doc.ClearSelection2 True
1300     StartSketch "XY", Nothing, 0.0#
1301     p = LocalPoint(0.0#, 0.0#, 0.0#)
1302     q = p
1303     p(0) = p(0) - 0.01#
1304     p(1) = p(1) - 0.015#
1305     q(0) = q(0) + 0.01#
1306     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1308     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1309     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1310     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1311     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1313     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1315     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1317     Set feature = doc.FeatureByPositionReverse(0)
1318     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1320     doc.ClearSelection2 True
1321     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1323     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1325     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1326     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1336     doc.ClearSelection2 True
1337     StartSketch "XZ", Nothing, 0.0#
1338     p = LocalPoint(0.02#, 0.0#, 0.0#)
1339     q = LocalPoint(0.03#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1341     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1342     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1343     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1344     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1346     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1348     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1350     Set feature = doc.FeatureByPositionReverse(0)
1351     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1353     doc.ClearSelection2 True
1354     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1356     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1358     doc.EditSketch
1359     p = LocalPoint(0#, 0#, 0#)
1360     q = LocalPoint(0.0#, 0.0#, 0.01#)
1361     If Abs(q(2)) > 0.0000001 Or Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2) < 0.0000001 Then Err.Raise 5, , "Axis must lie in sketch plane"
    stepLabel = currentIdentity & ": CreateCenterLine"
1363     Set segment = doc.SketchManager.CreateCenterLine(p(0), p(1), p(2), q(0), q(1), q(2))
1364     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": InsertSketch"
1366     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1368     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
1370     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
1371     Pick segment, True, 4
    stepLabel = currentIdentity & ": FeatureRevolve2"
1373     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1374     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1384     doc.ClearSelection2 True
1385     StartSketch "XZ", Nothing, 0.0#
1386     p = LocalPoint(0.02#, 0.0#, 0.0#)
1387     q = LocalPoint(0.03#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1389     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1390     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1391     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1392     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1396     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1398     Set feature = doc.FeatureByPositionReverse(0)
1399     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1401     doc.ClearSelection2 True
1402     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1404     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1406     doc.EditSketch
1407     p = LocalPoint(0#, 0#, 0#)
1408     q = LocalPoint(0.0#, 0.0#, 0.01#)
1409     If Abs(q(2)) > 0.0000001 Or Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2) < 0.0000001 Then Err.Raise 5, , "Axis must lie in sketch plane"
    stepLabel = currentIdentity & ": CreateCenterLine"
1411     Set segment = doc.SketchManager.CreateCenterLine(p(0), p(1), p(2), q(0), q(1), q(2))
1412     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": InsertSketch"
1414     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
1416     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
1418     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
1419     Pick segment, True, 4
    stepLabel = currentIdentity & ": FeatureRevolve2"
1421     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1422     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1432     doc.ClearSelection2 True
1433     StartSketch "XY", Nothing, 0.0#
1434     p = LocalPoint(0.0#, 0.0#, 0.0#)
1435     q = p
1436     p(0) = p(0) - 0.01#
1437     p(1) = p(1) - 0.015#
1438     q(0) = q(0) + 0.01#
1439     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1441     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1442     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1443     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1444     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1446     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1448     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1450     Set feature = doc.FeatureByPositionReverse(0)
1451     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1453     doc.ClearSelection2 True
1454     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1456     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1458     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1459     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1461     doc.ClearSelection2 True
1462     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1463     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1465     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
1466     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1476     doc.ClearSelection2 True
1477     StartSketch "XY", Nothing, 0.0#
1478     p = LocalPoint(0.0#, 0.0#, 0.0#)
1479     q = p
1480     p(0) = p(0) - 0.01#
1481     p(1) = p(1) - 0.015#
1482     q(0) = q(0) + 0.01#
1483     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1485     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1486     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1487     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1488     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1490     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1492     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1494     Set feature = doc.FeatureByPositionReverse(0)
1495     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1497     doc.ClearSelection2 True
1498     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1500     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1502     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1503     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1505     doc.ClearSelection2 True
1506     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1507     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1509     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
1510     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1519     doc.ClearSelection2 True
1520     StartSketch "XY", Nothing, 0.0#
1521     p = LocalPoint(0.0#, 0.0#, 0.0#)
1522     q = p
1523     p(0) = p(0) - 0.01#
1524     p(1) = p(1) - 0.015#
1525     q(0) = q(0) + 0.01#
1526     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1528     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1529     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1530     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1531     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1533     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1535     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1537     Set feature = doc.FeatureByPositionReverse(0)
1538     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1540     doc.ClearSelection2 True
1541     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1543     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1545     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1546     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1548     doc.ClearSelection2 True
1549     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1551     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1552     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1561     doc.ClearSelection2 True
1562     StartSketch "XY", Nothing, 0.0#
1563     p = LocalPoint(0.0#, 0.0#, 0.0#)
1564     q = p
1565     p(0) = p(0) - 0.01#
1566     p(1) = p(1) - 0.015#
1567     q(0) = q(0) + 0.01#
1568     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1570     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1571     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1572     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1573     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1575     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1577     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1579     Set feature = doc.FeatureByPositionReverse(0)
1580     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1582     doc.ClearSelection2 True
1583     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1585     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1587     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1588     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1590     doc.ClearSelection2 True
1591     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1593     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1594     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1603     doc.ClearSelection2 True
1604     StartSketch "XY", Nothing, 0.0#
1605     p = LocalPoint(0.0#, 0.0#, 0.0#)
1606     q = p
1607     p(0) = p(0) - 0.01#
1608     p(1) = p(1) - 0.015#
1609     q(0) = q(0) + 0.01#
1610     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1612     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1613     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1614     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1615     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1617     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1619     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1621     Set feature = doc.FeatureByPositionReverse(0)
1622     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1624     doc.ClearSelection2 True
1625     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1627     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1629     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1630     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1632     doc.ClearSelection2 True
1633     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
1634     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1636     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1637     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1648     doc.ClearSelection2 True
1649     StartSketch "XY", Nothing, 0.0#
1650     p = LocalPoint(0.0#, 0.0#, 0.0#)
1651     q = p
1652     p(0) = p(0) - 0.01#
1653     p(1) = p(1) - 0.015#
1654     q(0) = q(0) + 0.01#
1655     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1657     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1658     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1659     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1660     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1662     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1664     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1666     Set feature = doc.FeatureByPositionReverse(0)
1667     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1669     doc.ClearSelection2 True
1670     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1672     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1674     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1675     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1677     doc.ClearSelection2 True
1678     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1679     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
1680     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1682     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1683     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1694     doc.ClearSelection2 True
1695     StartSketch "XY", Nothing, 0.0#
1696     p = LocalPoint(0.0#, 0.0#, 0.0#)
1697     q = p
1698     p(0) = p(0) - 0.01#
1699     p(1) = p(1) - 0.015#
1700     q(0) = q(0) + 0.01#
1701     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1703     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1704     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1705     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1706     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1708     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1710     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1712     Set feature = doc.FeatureByPositionReverse(0)
1713     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1715     doc.ClearSelection2 True
1716     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1718     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1720     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1721     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1723     doc.ClearSelection2 True
1724     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1725     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
1726     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1728     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1729     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1738     doc.ClearSelection2 True
1739     StartSketch "XY", Nothing, 0.0#
1740     p = LocalPoint(0.0#, 0.0#, 0.0#)
1741     q = p
1742     p(0) = p(0) - 0.01#
1743     p(1) = p(1) - 0.015#
1744     q(0) = q(0) + 0.01#
1745     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1747     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1748     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1749     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1750     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1754     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1756     Set feature = doc.FeatureByPositionReverse(0)
1757     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1759     doc.ClearSelection2 True
1760     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1762     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1764     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1765     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1767     doc.ClearSelection2 True
1768     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1770     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
1771     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1780     doc.ClearSelection2 True
1781     StartSketch "XY", Nothing, 0.0#
1782     p = LocalPoint(0.0#, 0.0#, 0.0#)
1783     q = p
1784     p(0) = p(0) - 0.01#
1785     p(1) = p(1) - 0.015#
1786     q(0) = q(0) + 0.01#
1787     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1789     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1790     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1791     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1792     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1794     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1796     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1798     Set feature = doc.FeatureByPositionReverse(0)
1799     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1801     doc.ClearSelection2 True
1802     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1804     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1806     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1807     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1809     doc.ClearSelection2 True
1810     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1812     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
1813     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1822     doc.ClearSelection2 True
1823     StartSketch "XY", Nothing, 0.0#
1824     p = LocalPoint(0.0#, 0.0#, 0.0#)
1825     q = p
1826     p(0) = p(0) - 0.01#
1827     p(1) = p(1) - 0.015#
1828     q(0) = q(0) + 0.01#
1829     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1831     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1832     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1833     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1834     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1836     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1838     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1840     Set feature = doc.FeatureByPositionReverse(0)
1841     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1843     doc.ClearSelection2 True
1844     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1846     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1848     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1849     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1851     doc.ClearSelection2 True
1852     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1854     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
1855     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1864     doc.ClearSelection2 True
1865     StartSketch "XY", Nothing, 0.0#
1866     p = LocalPoint(0.0#, 0.0#, 0.0#)
1867     q = p
1868     p(0) = p(0) - 0.01#
1869     p(1) = p(1) - 0.015#
1870     q(0) = q(0) + 0.01#
1871     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1873     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1874     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1875     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1876     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1878     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1880     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1882     Set feature = doc.FeatureByPositionReverse(0)
1883     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1885     doc.ClearSelection2 True
1886     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1888     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1890     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1891     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1893     doc.ClearSelection2 True
1894     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1896     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
1897     Remember "2", feature
End Sub

Private Sub Build15()

End Sub

Private Sub Build16()

End Sub

Private Sub Build17()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1914     doc.ClearSelection2 True
1915     StartSketch "XY", Nothing, 0.0#
1916     p = LocalPoint(0.0#, 0.0#, 0.0#)
1917     q = p
1918     p(0) = p(0) - 0.01#
1919     p(1) = p(1) - 0.015#
1920     q(0) = q(0) + 0.01#
1921     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1923     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1924     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1925     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1926     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1928     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1930     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1932     Set feature = doc.FeatureByPositionReverse(0)
1933     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1935     doc.ClearSelection2 True
1936     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1938     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1940     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1941     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1943     doc.ClearSelection2 True
1944     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
1946     doc.InsertFeatureShell 0.0015#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1948     Set feature = doc.FeatureByPositionReverse(0)
1949     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
1951     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
1952     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1961     doc.ClearSelection2 True
1962     StartSketch "XY", Nothing, 0.0#
1963     p = LocalPoint(0.0#, 0.0#, 0.0#)
1964     q = p
1965     p(0) = p(0) - 0.01#
1966     p(1) = p(1) - 0.015#
1967     q(0) = q(0) + 0.01#
1968     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1970     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1971     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1972     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1973     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1975     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1977     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1979     Set feature = doc.FeatureByPositionReverse(0)
1980     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1982     doc.ClearSelection2 True
1983     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1985     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1987     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1988     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1990     doc.ClearSelection2 True
1991     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
1993     doc.InsertFeatureShell 0.002#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1995     Set feature = doc.FeatureByPositionReverse(0)
1996     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
1998     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
1999     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2011     doc.ClearSelection2 True
2012     StartSketch "XY", Nothing, 0.0#
2013     p = LocalPoint(0.0#, 0.0#, 0.0#)
2014     q = LocalPoint(0.06#, 0.04#, 0.0#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2016     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2017     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2018     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2019     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2021     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2023     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2025     Set feature = doc.FeatureByPositionReverse(0)
2026     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2028     doc.ClearSelection2 True
2029     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2031     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2033     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2034     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2036     doc.ClearSelection2 True
2037     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2038     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2040     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2041     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2043     doc.ClearSelection2 True
2044     Set axis1 = WorldAxis(1, 0, 0)
2045     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2047     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2049     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
2051     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2052     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2054     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2056     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2057     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2069     doc.ClearSelection2 True
2070     StartSketch "XY", Nothing, 0.0#
2071     p = LocalPoint(0.0#, 0.0#, 0.0#)
2072     q = LocalPoint(0.06#, 0.04#, 0.0#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2074     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2075     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2076     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2077     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2079     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2081     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2083     Set feature = doc.FeatureByPositionReverse(0)
2084     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2086     doc.ClearSelection2 True
2087     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2089     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2091     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2092     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2094     doc.ClearSelection2 True
2095     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2096     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2098     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2099     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2101     doc.ClearSelection2 True
2102     Set axis1 = WorldAxis(1, 0, 0)
2103     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2105     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2107     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
2109     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2110     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2112     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2114     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2115     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2125     doc.ClearSelection2 True
2126     StartSketch "XY", Nothing, 0.0#
2127     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2129     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2130     Require segment, "Sketch entity creation failed"
2131     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2133     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2135     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2137     Set feature = doc.FeatureByPositionReverse(0)
2138     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2140     doc.ClearSelection2 True
2141     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2143     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2145     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2146     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2148     doc.ClearSelection2 True
2149     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2150     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2152     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2153     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2155     doc.ClearSelection2 True
2156     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2158     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2160     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2161     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2163     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2165     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
2166     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2176     doc.ClearSelection2 True
2177     StartSketch "XY", Nothing, 0.0#
2178     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2180     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2181     Require segment, "Sketch entity creation failed"
2182     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2184     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2186     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2188     Set feature = doc.FeatureByPositionReverse(0)
2189     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2191     doc.ClearSelection2 True
2192     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2194     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2196     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2197     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2199     doc.ClearSelection2 True
2200     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2201     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2203     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2204     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2206     doc.ClearSelection2 True
2207     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2209     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2211     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2212     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2214     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2216     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
2217     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2226     doc.ClearSelection2 True
2227     StartSketch "XY", Nothing, 0.0#
2228     p = LocalPoint(0.0#, 0.0#, 0.0#)
2229     q = p
2230     p(0) = p(0) - 0.01#
2231     p(1) = p(1) - 0.015#
2232     q(0) = q(0) + 0.01#
2233     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2235     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2236     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2237     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2238     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2240     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2242     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2244     Set feature = doc.FeatureByPositionReverse(0)
2245     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2247     doc.ClearSelection2 True
2248     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2250     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2252     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2253     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2255     doc.ClearSelection2 True
2256     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2257     p = LocalPoint(0.0#, 0.015#, 0.005#)
2258     q = p
2259     p(0) = p(0) - 0.0025#
2260     p(1) = p(1) - 0.0025#
2261     q(0) = q(0) + 0.0025#
2262     q(1) = q(1) + 0.0025#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2264     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2265     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2266     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2267     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2271     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2273     Set feature = doc.FeatureByPositionReverse(0)
2274     Remember "boss_profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2276     doc.ClearSelection2 True
2277     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2279     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2281     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2282     Remember "boss", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2284     doc.ClearSelection2 True
2285     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2287     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2289     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2290     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2"
2292     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2294     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2295     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2304     doc.ClearSelection2 True
2305     StartSketch "XY", Nothing, 0.0#
2306     p = LocalPoint(0.0#, 0.0#, 0.0#)
2307     q = p
2308     p(0) = p(0) - 0.01#
2309     p(1) = p(1) - 0.015#
2310     q(0) = q(0) + 0.01#
2311     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2313     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2314     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2315     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2316     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2318     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2320     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2322     Set feature = doc.FeatureByPositionReverse(0)
2323     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2325     doc.ClearSelection2 True
2326     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2328     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2330     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2331     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2333     doc.ClearSelection2 True
2334     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2335     p = LocalPoint(0.0#, 0.015#, 0.005#)
2336     q = p
2337     p(0) = p(0) - 0.003#
2338     p(1) = p(1) - 0.0025#
2339     q(0) = q(0) + 0.003#
2340     q(1) = q(1) + 0.0025#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2342     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2343     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2344     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2345     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2347     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2349     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2351     Set feature = doc.FeatureByPositionReverse(0)
2352     Remember "boss_profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2354     doc.ClearSelection2 True
2355     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2357     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2359     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2360     Remember "boss", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2362     doc.ClearSelection2 True
2363     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2365     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2367     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2368     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2"
2370     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2372     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2373     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2383     doc.ClearSelection2 True
2384     StartSketch "XY", Nothing, 0.0#
2385     p = LocalPoint(0.0#, 0.0#, 0.0#)
2386     q = LocalPoint(0.03#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2388     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2389     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2391     segment.ConstructionGeometry = False
2392     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2393     p = LocalPoint(0.03#, 0.0#, 0.0#)
2394     q = LocalPoint(0.04#, 0.01#, 0.0#)
2395     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    stepLabel = currentIdentity & ": Create3PointArc"
2397     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2398     Require segment, "Sketch entity creation failed"
2399     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2400     p = LocalPoint(0.04#, 0.01#, 0.0#)
2401     q = LocalPoint(0.04#, 0.03#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2403     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2404     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2406     segment.ConstructionGeometry = False
2407     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2409     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2411     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2413     Set feature = doc.FeatureByPositionReverse(0)
2414     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2416     doc.ClearSelection2 True
2417     StartSketch "YZ", Nothing, 0.0#
2418     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2420     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
2421     Require segment, "Sketch entity creation failed"
2422     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2424     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2426     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2428     Set feature = doc.FeatureByPositionReverse(0)
2429     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2431     doc.ClearSelection2 True
2432     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2434     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2435     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2437     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2439     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2440     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2450     doc.ClearSelection2 True
2451     StartSketch "XY", Nothing, 0.0#
2452     p = LocalPoint(0.0#, 0.0#, 0.0#)
2453     q = LocalPoint(0.03#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2455     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2456     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2458     segment.ConstructionGeometry = False
2459     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2460     p = LocalPoint(0.03#, 0.0#, 0.0#)
2461     q = LocalPoint(0.04#, 0.01#, 0.0#)
2462     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    stepLabel = currentIdentity & ": Create3PointArc"
2464     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2465     Require segment, "Sketch entity creation failed"
2466     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2467     p = LocalPoint(0.04#, 0.01#, 0.0#)
2468     q = LocalPoint(0.04#, 0.03#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2470     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2471     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2473     segment.ConstructionGeometry = False
2474     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2476     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2478     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2480     Set feature = doc.FeatureByPositionReverse(0)
2481     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2483     doc.ClearSelection2 True
2484     StartSketch "YZ", Nothing, 0.0#
2485     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2487     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
2488     Require segment, "Sketch entity creation failed"
2489     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2491     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2493     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2495     Set feature = doc.FeatureByPositionReverse(0)
2496     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2498     doc.ClearSelection2 True
2499     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2501     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2502     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2504     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2506     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2507     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2517     doc.ClearSelection2 True
2518     StartSketch "XY", Nothing, 0.0#
2519     p = LocalPoint(0.0#, 0.0#, 0.0#)
2520     q = p
2521     p(0) = p(0) - 0.01#
2522     p(1) = p(1) - 0.01#
2523     q(0) = q(0) + 0.01#
2524     q(1) = q(1) + 0.01#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2526     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2527     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2528     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2529     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2531     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2533     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2535     Set feature = doc.FeatureByPositionReverse(0)
2536     Remember "bottom", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2538     doc.ClearSelection2 True
2539     StartSketch "XY", Nothing, 0.03#
2540     p = LocalPoint(0.0#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2542     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2543     Require segment, "Sketch entity creation failed"
2544     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2546     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2548     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2550     Set feature = doc.FeatureByPositionReverse(0)
2551     Remember "top", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2553     doc.ClearSelection2 True
2554     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2"
2556     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
2557     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2"
2559     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
2561     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
2562     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2572     doc.ClearSelection2 True
2573     StartSketch "XY", Nothing, 0.0#
2574     p = LocalPoint(0.0#, 0.0#, 0.0#)
2575     q = p
2576     p(0) = p(0) - 0.01#
2577     p(1) = p(1) - 0.01#
2578     q(0) = q(0) + 0.01#
2579     q(1) = q(1) + 0.01#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2581     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2582     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2583     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2584     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2586     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2588     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2590     Set feature = doc.FeatureByPositionReverse(0)
2591     Remember "bottom", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2593     doc.ClearSelection2 True
2594     StartSketch "XY", Nothing, 0.04#
2595     p = LocalPoint(0.0#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2597     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2598     Require segment, "Sketch entity creation failed"
2599     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2601     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2603     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2605     Set feature = doc.FeatureByPositionReverse(0)
2606     Remember "top", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2608     doc.ClearSelection2 True
2609     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2"
2611     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
2612     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2"
2614     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
2616     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
2617     Remember "2", feature
End Sub

Private Sub Build29()

End Sub

Private Sub Build30()

End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2633     doc.ClearSelection2 True
2634     StartSketch "XY", Nothing, 0.015#
2635     p = LocalPoint(0.0#, 0.0#, 0.015#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2637     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2638     Require segment, "Sketch entity creation failed"
2639     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2641     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2643     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2645     Set feature = doc.FeatureByPositionReverse(0)
2646     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2648     doc.ClearSelection2 True
2649     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2651     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2653     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2654     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2662     doc.ClearSelection2 True
2663     StartSketch "XY", Nothing, 0.02#
2664     p = LocalPoint(0.0#, 0.0#, 0.02#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2666     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2667     Require segment, "Sketch entity creation failed"
2668     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2670     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2672     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2674     Set feature = doc.FeatureByPositionReverse(0)
2675     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2677     doc.ClearSelection2 True
2678     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2680     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2682     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2683     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2692     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2694     doc.SketchManager.Insert3DSketch True
2695     p = Array(0.0#, 0.0#, 0.0#)
2696     q = Array(0.02#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2698     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2699     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2701     segment.ConstructionGeometry = False
2702     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2703     p = Array(0.02#, 0.0#, 0.0#)
2704     q = Array(0.02#, 0.02#, 0.01#)
    stepLabel = currentIdentity & ": CreateLine"
2706     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2707     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2709     segment.ConstructionGeometry = False
2710     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2712     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2714     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2716     Set feature = doc.FeatureByPositionReverse(0)
2717     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2719     doc.ClearSelection2 True
2720     StartSketch "YZ", Nothing, 0.0#
2721     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2723     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
2724     Require segment, "Sketch entity creation failed"
2725     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2729     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2731     Set feature = doc.FeatureByPositionReverse(0)
2732     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2734     doc.ClearSelection2 True
2735     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2737     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2738     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2740     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2742     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2743     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2752     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2754     doc.SketchManager.Insert3DSketch True
2755     p = Array(0.0#, 0.0#, 0.0#)
2756     q = Array(0.02#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2758     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2759     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2761     segment.ConstructionGeometry = False
2762     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2763     p = Array(0.02#, 0.0#, 0.0#)
2764     q = Array(0.02#, 0.02#, 0.015#)
    stepLabel = currentIdentity & ": CreateLine"
2766     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2767     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2769     segment.ConstructionGeometry = False
2770     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2772     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2774     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2776     Set feature = doc.FeatureByPositionReverse(0)
2777     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2779     doc.ClearSelection2 True
2780     StartSketch "YZ", Nothing, 0.0#
2781     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2783     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
2784     Require segment, "Sketch entity creation failed"
2785     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2787     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2789     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2791     Set feature = doc.FeatureByPositionReverse(0)
2792     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2794     doc.ClearSelection2 True
2795     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2797     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2798     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2800     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2802     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2803     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2813     doc.ClearSelection2 True
2814     StartSketch "XY", Nothing, 0.0#
2815     p = LocalPoint(0.0#, 0.0#, 0.0#)
2816     q = p
2817     p(0) = p(0) - 0.01#
2818     p(1) = p(1) - 0.015#
2819     q(0) = q(0) + 0.01#
2820     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2822     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2823     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2824     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2825     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2829     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2831     Set feature = doc.FeatureByPositionReverse(0)
2832     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2834     doc.ClearSelection2 True
2835     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2837     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2839     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2840     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2842     doc.ClearSelection2 True
2843     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2845     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2847     doc.GraphicsRedraw2
2848     Set feature = lastFeature
2849     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2859     doc.ClearSelection2 True
2860     StartSketch "XY", Nothing, 0.0#
2861     p = LocalPoint(0.0#, 0.0#, 0.0#)
2862     q = p
2863     p(0) = p(0) - 0.01#
2864     p(1) = p(1) - 0.015#
2865     q(0) = q(0) + 0.01#
2866     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2868     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2869     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2870     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2871     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2873     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2875     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2877     Set feature = doc.FeatureByPositionReverse(0)
2878     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2880     doc.ClearSelection2 True
2881     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2883     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2885     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2886     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2888     doc.ClearSelection2 True
2889     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2891     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2893     doc.GraphicsRedraw2
2894     Set feature = lastFeature
2895     Remember "2", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2897     doc.ClearSelection2 True
2898     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2900     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2902     doc.GraphicsRedraw2
2903     Set feature = lastFeature
2904     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2912     doc.ClearSelection2 True
2913     StartSketch "XY", Nothing, 0.0#
2914     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2916     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
2917     Require segment, "Sketch entity creation failed"
2918     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2920     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2922     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2924     Set feature = doc.FeatureByPositionReverse(0)
2925     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2927     doc.ClearSelection2 True
2928     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2930     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2932     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2933     Remember "1", feature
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
    stepLabel = currentIdentity & ": ClearSelection2"
3084     doc.ClearSelection2 True
3085     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3086     Set feature = InsertComponent("P01a", "block", transform, True)
3087     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3089     doc.ClearSelection2 True
3090     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3091     Set feature = InsertComponent("P02a", "ring", transform, False)
3092     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3099     doc.ClearSelection2 True
3100     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3101     Set feature = InsertComponent("P01a", "block", transform, True)
3102     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3104     doc.ClearSelection2 True
3105     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3106     Set feature = InsertComponent("P02a", "ring", transform, False)
3107     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3109     doc.ClearSelection2 True
3110     Set feature = components("block")
3111     Ground feature, False
3112     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3119     doc.ClearSelection2 True
3120     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3121     Set feature = InsertComponent("P01a", "block", transform, True)
3122     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3124     doc.ClearSelection2 True
3125     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3126     Set feature = InsertComponent("P02a", "ring", transform, False)
3127     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3129     doc.ClearSelection2 True
3130     Set feature = components("ring")
3131     Ground feature, True
3132     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3139     doc.ClearSelection2 True
3140     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3141     Set feature = InsertComponent("P01a", "block", transform, True)
3142     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3144     doc.ClearSelection2 True
3145     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3146     Set feature = InsertComponent("P02a", "ring", transform, False)
3147     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3149     doc.ClearSelection2 True
3150     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
3152     feature.Visible = 0
3153     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3160     doc.ClearSelection2 True
3161     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3162     Set feature = InsertComponent("P01a", "block", transform, True)
3163     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3165     doc.ClearSelection2 True
3166     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3167     Set feature = InsertComponent("P02a", "ring", transform, False)
3168     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3170     doc.ClearSelection2 True
3171     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
3173     If feature.SetSuppression2(0) <> 0 Then Err.Raise 5, , "Component suppression failed"
3174     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3181     doc.ClearSelection2 True
3182     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3183     Set feature = InsertComponent("P01a", "block", transform, True)
3184     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3186     doc.ClearSelection2 True
3187     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3188     Set feature = InsertComponent("P02a", "ring", transform, False)
3189     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3191     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3193     doc.ClearSelection2 True
3194     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3195     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3196     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3197     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3204     doc.ClearSelection2 True
3205     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3206     Set feature = InsertComponent("P01a", "block", transform, True)
3207     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3209     doc.ClearSelection2 True
3210     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3211     Set feature = InsertComponent("P02a", "ring", transform, False)
3212     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3214     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3216     doc.ClearSelection2 True
3217     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3218     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3219     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3220     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3227     doc.ClearSelection2 True
3228     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3229     Set feature = InsertComponent("P01a", "block", transform, True)
3230     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3232     doc.ClearSelection2 True
3233     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3234     Set feature = InsertComponent("P02a", "ring", transform, False)
3235     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3237     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3239     doc.ClearSelection2 True
3240     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3241     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3242     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3243     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3250     doc.ClearSelection2 True
3251     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3252     Set feature = InsertComponent("P01a", "block", transform, True)
3253     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3255     doc.ClearSelection2 True
3256     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3257     Set feature = InsertComponent("P02a", "ring", transform, False)
3258     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3260     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3262     doc.ClearSelection2 True
3263     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3264     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3265     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3266     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3273     doc.ClearSelection2 True
3274     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3275     Set feature = InsertComponent("P01a", "block", transform, True)
3276     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3278     doc.ClearSelection2 True
3279     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3280     Set feature = InsertComponent("P02a", "ring", transform, False)
3281     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3283     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3285     doc.ClearSelection2 True
3286     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3287     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3288     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
3289     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3296     doc.ClearSelection2 True
3297     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3298     Set feature = InsertComponent("P01a", "block", transform, True)
3299     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3301     doc.ClearSelection2 True
3302     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3303     Set feature = InsertComponent("P02a", "ring", transform, False)
3304     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3306     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3308     doc.ClearSelection2 True
3309     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3310     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3311     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
3312     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3319     doc.ClearSelection2 True
3320     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3321     Set feature = InsertComponent("P03a", "P03a", transform, True)
3322     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3324     doc.ClearSelection2 True
3325     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3326     Set feature = InsertComponent("P16a", "P16a", transform, False)
3327     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3331     doc.ClearSelection2 True
3332     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3333     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3334     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3336     doc.ClearSelection2 True
3337     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3338     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3339     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3340     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3347     doc.ClearSelection2 True
3348     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3349     Set feature = InsertComponent("P03a", "P03a", transform, True)
3350     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3352     doc.ClearSelection2 True
3353     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3354     Set feature = InsertComponent("P16a", "P16a", transform, False)
3355     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3357     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3359     doc.ClearSelection2 True
3360     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3361     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3362     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3364     doc.ClearSelection2 True
3365     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3366     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3367     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3368     Remember "2", feature
End Sub

Private Sub Build87()

End Sub

Private Sub Build88()

End Sub

Private Sub Build89()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3386     doc.ClearSelection2 True
3387     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3388     Set feature = InsertComponent("P01a", "block", transform, True)
3389     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3391     doc.ClearSelection2 True
3392     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3393     Set feature = InsertComponent("P02a", "ring", transform, False)
3394     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3396     doc.ClearSelection2 True
3397     Set axis1 = WorldAxis(1, 0, 0)
3398     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3400     doc.ClearSelection2 True
3401     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData"
3403     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3405     data.Mark = 1
    stepLabel = currentIdentity & ": Select4"
3407     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2"
3409     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
3411     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3413     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
3414     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3424     doc.ClearSelection2 True
3425     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3426     Set feature = InsertComponent("P01a", "block", transform, True)
3427     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3429     doc.ClearSelection2 True
3430     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3431     Set feature = InsertComponent("P02a", "ring", transform, False)
3432     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3434     doc.ClearSelection2 True
3435     Set axis1 = WorldAxis(1, 0, 0)
3436     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3438     doc.ClearSelection2 True
3439     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData"
3441     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3443     data.Mark = 1
    stepLabel = currentIdentity & ": Select4"
3445     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2"
3447     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
3449     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3451     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
3452     Remember "2", feature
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
    stepLabel = currentIdentity & ": ClearSelection2"
3476     doc.ClearSelection2 True
3477     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3478     Set feature = InsertComponent("P01a", "block", transform, True)
3479     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3481     doc.ClearSelection2 True
3482     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3483     Set feature = InsertComponent("P02a", "ring", transform, False)
3484     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3486     doc.ClearSelection2 True
3487     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3489     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3491     doc.GraphicsRedraw2
3492     Set feature = lastFeature
3493     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3501     doc.ClearSelection2 True
3502     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3503     Set feature = InsertComponent("P01a", "block", transform, True)
3504     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3506     doc.ClearSelection2 True
3507     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3508     Set feature = InsertComponent("P02a", "ring", transform, False)
3509     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3511     doc.ClearSelection2 True
3512     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3514     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3516     doc.GraphicsRedraw2
3517     Set feature = lastFeature
3518     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3528     doc.ClearSelection2 True
3529     StartSketch "XZ", Nothing, 0.0#
3530     p = LocalPoint(0.0#, 0.0#, 0.0#)
3531     q = LocalPoint(0.04#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
3533     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3534     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3536     segment.ConstructionGeometry = False
3537     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3538     p = LocalPoint(0.04#, 0.0#, 0.0#)
3539     q = LocalPoint(0.04#, 0.0#, 0.005#)
    stepLabel = currentIdentity & ": CreateLine"
3541     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3542     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3544     segment.ConstructionGeometry = False
3545     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3546     p = LocalPoint(0.04#, 0.0#, 0.005#)
3547     q = LocalPoint(0.005#, 0.0#, 0.005#)
    stepLabel = currentIdentity & ": CreateLine"
3549     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3550     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3552     segment.ConstructionGeometry = False
3553     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3554     p = LocalPoint(0.005#, 0.0#, 0.005#)
3555     q = LocalPoint(0.005#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateLine"
3557     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3558     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3560     segment.ConstructionGeometry = False
3561     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3562     p = LocalPoint(0.005#, 0.0#, 0.03#)
3563     q = LocalPoint(0.0#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateLine"
3565     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3566     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3568     segment.ConstructionGeometry = False
3569     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3570     p = LocalPoint(0.0#, 0.0#, 0.03#)
3571     q = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
3573     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3574     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3576     segment.ConstructionGeometry = False
3577     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3579     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
3581     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3583     Set feature = doc.FeatureByPositionReverse(0)
3584     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3586     doc.ClearSelection2 True
3587     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
3589     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3591     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3592     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3594     doc.ClearSelection2 True
3595     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
3596     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3598     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3599     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
