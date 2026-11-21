Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Requires Windows PowerShell for zip.
' Full template paths; empty means automatic discovery.
Private Const TEMPLATE_PART As String = ""
Private Const TEMPLATE_ASSEMBLY As String = ""
Private Const TEMPLATE_DRAWING As String = ""
' Output parent folder; empty uses Documents\\FixtureBuilder (created if missing). No prompts during a run.
Private Const OUTPUT_FOLDER As String = ""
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
Private resultRows As String

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
41     On Error GoTo Fatal
42     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
44     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
46     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
47     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
49     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
51     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
52     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
54     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
56     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
57     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
59     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
61     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
62     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
64     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
66     revision = app.RevisionNumber()
67     pieces = Split(revision, ".")
68     version = CStr(CLng(pieces(0)) + 1992)
69     build = "0"
70     If UBound(pieces) > 0 Then
71         build = pieces(1)
72         For i = 2 To UBound(pieces)
73             build = build & "-" & pieces(i)
        Next i
    End If
76     target = OUTPUT_FOLDER
77     Set fs = CreateObject("Scripting.FileSystemObject")
78     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
81         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
83         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
85     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
87     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
90     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder"
92     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
94     oldStep = app.GetUserPreferenceIntegerValue(78)
95     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
97     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
98     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
100     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
101     For i = 0 To 99 - 1
102         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
104     Set shellApp = CreateObject("WScript.Shell")
105     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
109     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
110     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
111     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
114     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
115     On Error Resume Next
116     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
117     Resume Cleanup
Cleanup:
119     On Error Resume Next
120     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
122     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
123     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
124     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
126     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
127     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
128     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
130     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
131     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
132     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
134     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
135     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
136     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
138     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
139     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
140     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
150     On Error GoTo Failed
151     Set doc = Nothing
152     Set loadedDocs = Nothing
153     started = Timer
154     identity = DesignId(index)
155     currentIdentity = identity
156     stepLabel = identity & ": preflight"
157     status = "failed"
158     files = "[]"
159     currentFolder = folder
160     message = Unsupported(index)
161     If Len(message) = 0 Then message = MissingDependency(index, folder)
162     If major < 26 Then message = "needs SolidWorks 2018+"
163     If Len(message) > 0 Then
164         status = "not_scripted"
165         GoTo Finished
    End If
167     Set refs = CreateObject("Scripting.Dictionary")
168     Set components = CreateObject("Scripting.Dictionary")
169     Set loadedDocs = New Collection
170     Set lastFeature = Nothing
171     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
173     Set doc = app.NewDocument(template, 0, 0#, 0#)
174     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
176     oldFeatureErrors = doc.ShowFeatureErrorDialog
177     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
179     doc.ShowFeatureErrorDialog = False
180     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
182     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
183     Set fs = CreateObject("Scripting.FileSystemObject")
184     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
185     stepFile = identity & ".step"
186     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
188     SaveFile fs.BuildPath(folder, native)
189     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
191     SaveFile fs.BuildPath(folder, stepFile)
192     status = "ok"
193     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
194     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
197     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
198     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
199     status = "failed"
200     files = "[]"
201     Resume Finished
Finished:
203     On Error GoTo ReportFailed
204     priorRows = resultRows
205     If Len(priorRows) > 0 Then priorRows = priorRows & ","
206     GoSub PersistRow
207     On Error GoTo CleanupFailed
208     If status <> "ok" Then
209         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
211         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
213         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
215         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
217     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
219         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
221         app.CloseDoc doc.GetTitle()
    End If
223     Set doc = Nothing
224     If Not loadedDocs Is Nothing Then
225         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
227             app.CloseDoc CStr(title)
        Next title
    End If
230     Set loadedDocs = Nothing
231     On Error GoTo ReportFailed
232     GoSub PersistRow
233     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
236     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
237     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
238     status = "failed"
239     files = "[]"
240     GoSub PersistRow
241     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
244     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
246     elapsed = Timer - started
247     If elapsed < 0 Then elapsed = elapsed + 86400#
248     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
252     resultRows = priorRows & resultRow
253     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
254     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
260     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
261     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
266     channel = FreeFile
267     Open folder & "\FixtureBuilder.log" For Append As #channel
268     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
271     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
276     Set fs = CreateObject("Scripting.FileSystemObject")
277     If Len(tried) > 0 Then tried = tried & "; "
278     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
280     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
287     Set fs = CreateObject("Scripting.FileSystemObject")
288     Select Case kind
        Case "part"
290             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
292             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
294             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
296     If Len(override) > 0 Then
297         candidate = TryTemplate(override, tried)
298         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
301     defaultTemplate = app.GetUserPreferenceStringValue(preference)
302     If Len(defaultTemplate) > 0 Then
303         candidate = TryTemplate(defaultTemplate, tried)
304         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
307     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
309     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
311     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
313     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
315     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
317     extension = fs.GetExtensionName(filename)
318     For Each folder In Split(folders, ";")
319         folder = Trim$(CStr(folder))
320         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
322             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
323             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
325             match = fs.BuildPath(folder, "*." & extension)
326             If Len(tried) > 0 Then tried = tried & "; "
327             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
329             If fs.FolderExists(folder) Then
330                 match = Dir$(match)
331                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
333                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
334                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
335                     match = Dir$()
                Loop
            End If
        End If
    Next folder
340     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
344     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
350     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
351     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
357     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
359     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
361     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
363     Set manager = doc.Extension.CustomPropertyManager("")
364     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
366         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
368         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
371     configs = doc.GetConfigurationNames()
372     If Not IsEmpty(configs) Then
373         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
375             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
376             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
378                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
380                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
388     text = Replace(text, "\", "\\")
389     text = Replace(text, Chr$(34), "\" & Chr$(34))
390     text = Replace(text, vbCr, "\r")
391     text = Replace(text, vbLf, "\n")
392     text = Replace(text, vbTab, "\t")
393     For code = 0 To 31
394         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
396     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
401     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
402     Set regex = CreateObject("VBScript.RegExp")
403     regex.Global = True
404     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
405     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
410     Set stream = CreateObject("ADODB.Stream")
411     stream.Type = 2
412     stream.Charset = "utf-8"
413     stream.Open
414     stream.WriteText text
415     stream.Position = 0
416     stream.Type = 1
417     stream.Position = 3
418     Set binaryStream = CreateObject("ADODB.Stream")
419     binaryStream.Type = 1
420     binaryStream.Open
421     stream.CopyTo binaryStream
422     binaryStream.SaveToFile path, 2
423     binaryStream.Close
424     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
428     If itemName = "last" Then
429         Set Ref = lastFeature
    Else
431         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
436     Require feature, "Feature API returned no feature"
437     Set lastFeature = feature
438     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
440     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
444     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
448     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    stepLabel = currentIdentity & ": CreateSelectData"
454     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
456     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
458     If TypeOf entity Is SldWorks.SketchSegment Then
459         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4"
461         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
463         Set topology = entity
    stepLabel = currentIdentity & ": Select4"
465         If Not topology.Select4(appendSelection, data) Then Err.Raise 5, , "Entity selection failed"
    End If
End Sub

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
    stepLabel = currentIdentity & ": GetBodies2"
474     bodies = PartDocument(doc).GetBodies2(0, False)
475     If Not IsEmpty(bodies) Then
476         For Each body In bodies
477             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
479                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
482                 entities = body.GetEdges()
            End If
484             If Not IsEmpty(entities) Then
485                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
487                     closeFlag = entity.GetClosestPointOn(x, y, z)
488                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
489                     matches = False
490                     If distance <= 0.0000001 ^ 2 Then
491                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
493                             normal = entity.Normal
494                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
497                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
499                             tangent = curve.Evaluate2(closeFlag(3), 1)
500                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
501                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
504                     If matches Then
505                         count = count + 1
506                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
512     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
518     doc.ClearSelection2 True
519     If Not face Is Nothing Then
520         Pick face, False, 0
    Else
522         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
524         Set feature = doc.FirstFeature()
525         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
527             If feature.GetTypeName2() = "RefPlane" Then
528                 If count = wanted Then Exit Do
529                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
532             Set feature = feature.GetNextFeature()
        Loop
534         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2"
536         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
537         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
539             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
540             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
542             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
544             Set feature = doc.FeatureByPositionReverse(0)
    stepLabel = currentIdentity & ": Select2"
546             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch"
550     doc.SketchManager.InsertSketch True
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
555     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
557     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
558     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
559     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
561     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
563     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
564     Require active, "Assembly activation failed"
565     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
567     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
568     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
570     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
571     Set components(itemName) = component
572     Ground component, grounded
573     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
578     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4"
580     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
581     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
583         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
586         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
592     Set assemblyDoc = doc
593     On Error GoTo Failed
594     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
596     Set doc = component.GetModelDoc2()
597     Require doc, "Component model is not loaded"
598     Set entity = Geom(kind, x, y, z, nx, ny, nz)
599     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
601     Set ComponentGeom = component.GetCorrespondingEntity(entity)
602     Require ComponentGeom, "Component entity mapping failed"
603     Exit Function
Failed:
605     message = "(line " & CStr(Erl) & "): " & Err.Description
606     Set doc = assemblyDoc
607     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
613     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
614     If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
615     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
620     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
622     Set feature = doc.FirstFeature()
623     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
625         If feature.GetTypeName2() = "RefPlane" Then
626             If count = wanted Then Exit Do
627             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
630         Set feature = feature.GetNextFeature()
    Loop
632     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
634     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
636     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
637     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
639         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
640         Require feature, "Reference plane failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
642         Set feature = doc.FeatureByPositionReverse(0)
    End If
644     Require feature, "Reference plane failed"
645     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
653     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine"
655     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
656     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
658     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch"
660     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
662     doc.ClearSelection2 True
663     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
665     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
667     Set WorldAxis = doc.FeatureByPositionReverse(0)
668     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
674     Set vertex = edge.GetStartVertex()
675     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
677     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
679     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
680     For i = 0 To 1
681         Set vertex = vertices(i)
682         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
684         point = vertex.GetPoint()
685         If PointDistance(point, startPoint) <= 0.0000001 Then
686             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
688             radii(i) = endRadius
        Else
690             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
693     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
694     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
698     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
704     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
705     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay"
707     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
712     ReDim result(LBound(values) To UBound(values))
713     For i = LBound(values) To UBound(values)
714         result(i) = CDbl(values(i))
    Next i
716     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double
721     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint"
723     Set point = app.GetMathUtility().CreatePoint(coordinates)
724     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": MultiplyTransform"
726     Set point = point.MultiplyTransform(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
727     Require point, "Math point transform failed"
    stepLabel = currentIdentity & ": ArrayData"
729     LocalPoint = point.ArrayData
End Function

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4"
737     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
739     Set display = doc.AddDimension2(x, y, z)
740     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
742     Set value = display.GetDimension2(0)
743     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
745     value.SystemValue = size
End Sub

Private Function DesignId(ByVal index As Long) As String
749     Select Case index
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
853     Select Case index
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
957     Select Case index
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
1061     Select Case index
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
1165     Select Case index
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
1241             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1242             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
1244             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1245             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
1247             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1248             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
1250             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1251             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
1253             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1254             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
1256             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1257             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
1259             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1260             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
1262             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1263             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
1265             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1266             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
1268             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1269             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
1271             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1272             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
1274             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1275             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
1277             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1278             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
1280             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1281             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
1283             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1284             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
1286             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1287             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
1289             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1290             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
1292             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1293             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
1295             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1296             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
1298             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1299             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
1301             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1302             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
1304             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1305             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
1307             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1308             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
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
1320     doc.ClearSelection2 True
1321     StartSketch "XY", Nothing, 0.0#
1322     p = LocalPoint(0.0#, 0.0#, 0.0#)
1323     q = p
1324     p(0) = p(0) - 0.01#
1325     p(1) = p(1) - 0.015#
1326     q(0) = q(0) + 0.01#
1327     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1329     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1330     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1331     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1332     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1334     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1336     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1338     Set feature = doc.FeatureByPositionReverse(0)
1339     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1341     doc.ClearSelection2 True
1342     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1344     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1346     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1347     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1356     doc.ClearSelection2 True
1357     StartSketch "XY", Nothing, 0.0#
1358     p = LocalPoint(0.0#, 0.0#, 0.0#)
1359     q = p
1360     p(0) = p(0) - 0.01#
1361     p(1) = p(1) - 0.015#
1362     q(0) = q(0) + 0.01#
1363     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1365     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1366     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1367     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1368     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1370     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1372     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1374     Set feature = doc.FeatureByPositionReverse(0)
1375     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1377     doc.ClearSelection2 True
1378     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1380     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1382     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1383     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1393     doc.ClearSelection2 True
1394     StartSketch "XZ", Nothing, 0.0#
1395     p = LocalPoint(0.02#, 0.0#, 0.0#)
1396     q = LocalPoint(0.03#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1398     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1399     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1400     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1401     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1403     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1405     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1407     Set feature = doc.FeatureByPositionReverse(0)
1408     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1410     doc.ClearSelection2 True
1411     Set feature = Ref("last")
1412     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1414     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
1416     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2"
1418     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1420     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1421     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1431     doc.ClearSelection2 True
1432     StartSketch "XZ", Nothing, 0.0#
1433     p = LocalPoint(0.02#, 0.0#, 0.0#)
1434     q = LocalPoint(0.03#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1436     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1437     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1438     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1439     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1441     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1443     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1445     Set feature = doc.FeatureByPositionReverse(0)
1446     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1448     doc.ClearSelection2 True
1449     Set feature = Ref("last")
1450     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1452     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
1454     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2"
1456     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1458     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1459     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1469     doc.ClearSelection2 True
1470     StartSketch "XY", Nothing, 0.0#
1471     p = LocalPoint(0.0#, 0.0#, 0.0#)
1472     q = p
1473     p(0) = p(0) - 0.01#
1474     p(1) = p(1) - 0.015#
1475     q(0) = q(0) + 0.01#
1476     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1478     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1479     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1480     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1481     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1483     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1485     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1487     Set feature = doc.FeatureByPositionReverse(0)
1488     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1490     doc.ClearSelection2 True
1491     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1493     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1495     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1496     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1498     doc.ClearSelection2 True
1499     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1500     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1502     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
1503     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1513     doc.ClearSelection2 True
1514     StartSketch "XY", Nothing, 0.0#
1515     p = LocalPoint(0.0#, 0.0#, 0.0#)
1516     q = p
1517     p(0) = p(0) - 0.01#
1518     p(1) = p(1) - 0.015#
1519     q(0) = q(0) + 0.01#
1520     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1522     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1523     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1524     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1529     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1531     Set feature = doc.FeatureByPositionReverse(0)
1532     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1534     doc.ClearSelection2 True
1535     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1537     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1539     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1540     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1542     doc.ClearSelection2 True
1543     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1544     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1546     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
1547     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1556     doc.ClearSelection2 True
1557     StartSketch "XY", Nothing, 0.0#
1558     p = LocalPoint(0.0#, 0.0#, 0.0#)
1559     q = p
1560     p(0) = p(0) - 0.01#
1561     p(1) = p(1) - 0.015#
1562     q(0) = q(0) + 0.01#
1563     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1566     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1567     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1568     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1570     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1572     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1574     Set feature = doc.FeatureByPositionReverse(0)
1575     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1577     doc.ClearSelection2 True
1578     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1580     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1582     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1583     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1585     doc.ClearSelection2 True
1586     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1588     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1589     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1598     doc.ClearSelection2 True
1599     StartSketch "XY", Nothing, 0.0#
1600     p = LocalPoint(0.0#, 0.0#, 0.0#)
1601     q = p
1602     p(0) = p(0) - 0.01#
1603     p(1) = p(1) - 0.015#
1604     q(0) = q(0) + 0.01#
1605     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1607     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1608     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1609     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1610     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1612     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1614     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1616     Set feature = doc.FeatureByPositionReverse(0)
1617     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1619     doc.ClearSelection2 True
1620     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1622     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1624     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1625     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1627     doc.ClearSelection2 True
1628     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1630     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1631     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1640     doc.ClearSelection2 True
1641     StartSketch "XY", Nothing, 0.0#
1642     p = LocalPoint(0.0#, 0.0#, 0.0#)
1643     q = p
1644     p(0) = p(0) - 0.01#
1645     p(1) = p(1) - 0.015#
1646     q(0) = q(0) + 0.01#
1647     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1649     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1650     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1651     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1652     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1654     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1656     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1658     Set feature = doc.FeatureByPositionReverse(0)
1659     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1661     doc.ClearSelection2 True
1662     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1664     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1666     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1667     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1669     doc.ClearSelection2 True
1670     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
1671     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1673     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1674     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1685     doc.ClearSelection2 True
1686     StartSketch "XY", Nothing, 0.0#
1687     p = LocalPoint(0.0#, 0.0#, 0.0#)
1688     q = p
1689     p(0) = p(0) - 0.01#
1690     p(1) = p(1) - 0.015#
1691     q(0) = q(0) + 0.01#
1692     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1694     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1695     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1696     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1697     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1699     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1701     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1703     Set feature = doc.FeatureByPositionReverse(0)
1704     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1706     doc.ClearSelection2 True
1707     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1709     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1711     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1712     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1714     doc.ClearSelection2 True
1715     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1716     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
1717     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1719     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1720     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1731     doc.ClearSelection2 True
1732     StartSketch "XY", Nothing, 0.0#
1733     p = LocalPoint(0.0#, 0.0#, 0.0#)
1734     q = p
1735     p(0) = p(0) - 0.01#
1736     p(1) = p(1) - 0.015#
1737     q(0) = q(0) + 0.01#
1738     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1740     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1741     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1742     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1743     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1745     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1747     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1749     Set feature = doc.FeatureByPositionReverse(0)
1750     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1752     doc.ClearSelection2 True
1753     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1755     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1757     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1758     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1760     doc.ClearSelection2 True
1761     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1762     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
1763     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1765     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1766     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1775     doc.ClearSelection2 True
1776     StartSketch "XY", Nothing, 0.0#
1777     p = LocalPoint(0.0#, 0.0#, 0.0#)
1778     q = p
1779     p(0) = p(0) - 0.01#
1780     p(1) = p(1) - 0.015#
1781     q(0) = q(0) + 0.01#
1782     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1784     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1791     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1793     Set feature = doc.FeatureByPositionReverse(0)
1794     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1796     doc.ClearSelection2 True
1797     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1799     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1801     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1802     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1804     doc.ClearSelection2 True
1805     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1807     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
1808     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1817     doc.ClearSelection2 True
1818     StartSketch "XY", Nothing, 0.0#
1819     p = LocalPoint(0.0#, 0.0#, 0.0#)
1820     q = p
1821     p(0) = p(0) - 0.01#
1822     p(1) = p(1) - 0.015#
1823     q(0) = q(0) + 0.01#
1824     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1826     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1827     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1828     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1829     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1831     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1833     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1835     Set feature = doc.FeatureByPositionReverse(0)
1836     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1838     doc.ClearSelection2 True
1839     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1841     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1843     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1844     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1846     doc.ClearSelection2 True
1847     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1849     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
1850     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1859     doc.ClearSelection2 True
1860     StartSketch "XY", Nothing, 0.0#
1861     p = LocalPoint(0.0#, 0.0#, 0.0#)
1862     q = p
1863     p(0) = p(0) - 0.01#
1864     p(1) = p(1) - 0.015#
1865     q(0) = q(0) + 0.01#
1866     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1868     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1869     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1870     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1871     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1873     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1875     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1877     Set feature = doc.FeatureByPositionReverse(0)
1878     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1880     doc.ClearSelection2 True
1881     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1883     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1885     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1886     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1888     doc.ClearSelection2 True
1889     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1891     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
1892     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1901     doc.ClearSelection2 True
1902     StartSketch "XY", Nothing, 0.0#
1903     p = LocalPoint(0.0#, 0.0#, 0.0#)
1904     q = p
1905     p(0) = p(0) - 0.01#
1906     p(1) = p(1) - 0.015#
1907     q(0) = q(0) + 0.01#
1908     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1910     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1911     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1912     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1913     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1915     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1917     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1919     Set feature = doc.FeatureByPositionReverse(0)
1920     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1922     doc.ClearSelection2 True
1923     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1925     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1927     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1928     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1930     doc.ClearSelection2 True
1931     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
1933     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
1934     Remember "2", feature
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
1951     doc.ClearSelection2 True
1952     StartSketch "XY", Nothing, 0.0#
1953     p = LocalPoint(0.0#, 0.0#, 0.0#)
1954     q = p
1955     p(0) = p(0) - 0.01#
1956     p(1) = p(1) - 0.015#
1957     q(0) = q(0) + 0.01#
1958     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
1960     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1961     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1962     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1963     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1965     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
1967     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1969     Set feature = doc.FeatureByPositionReverse(0)
1970     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1972     doc.ClearSelection2 True
1973     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
1975     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1977     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1978     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
1980     doc.ClearSelection2 True
1981     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
1983     doc.InsertFeatureShell 0.0015#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1985     Set feature = doc.FeatureByPositionReverse(0)
1986     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
1988     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
1989     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
1998     doc.ClearSelection2 True
1999     StartSketch "XY", Nothing, 0.0#
2000     p = LocalPoint(0.0#, 0.0#, 0.0#)
2001     q = p
2002     p(0) = p(0) - 0.01#
2003     p(1) = p(1) - 0.015#
2004     q(0) = q(0) + 0.01#
2005     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2007     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2008     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2009     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2010     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2012     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2014     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2016     Set feature = doc.FeatureByPositionReverse(0)
2017     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2019     doc.ClearSelection2 True
2020     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2022     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2024     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2025     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2027     doc.ClearSelection2 True
2028     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
2030     doc.InsertFeatureShell 0.002#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2032     Set feature = doc.FeatureByPositionReverse(0)
2033     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2035     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
2036     Remember "2", feature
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
2048     doc.ClearSelection2 True
2049     StartSketch "XY", Nothing, 0.0#
2050     p = LocalPoint(0.0#, 0.0#, 0.0#)
2051     q = LocalPoint(0.06#, 0.04#, 0.0#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2053     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2054     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2055     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2056     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2058     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2060     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2062     Set feature = doc.FeatureByPositionReverse(0)
2063     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2065     doc.ClearSelection2 True
2066     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2068     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2070     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2071     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2073     doc.ClearSelection2 True
2074     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2075     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2077     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2078     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2080     doc.ClearSelection2 True
2081     Set axis1 = WorldAxis(1, 0, 0)
2082     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2084     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2086     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
2088     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2089     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2091     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2093     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2094     Remember "3", feature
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
2106     doc.ClearSelection2 True
2107     StartSketch "XY", Nothing, 0.0#
2108     p = LocalPoint(0.0#, 0.0#, 0.0#)
2109     q = LocalPoint(0.06#, 0.04#, 0.0#)
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2111     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2112     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2113     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2114     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2116     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2118     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2120     Set feature = doc.FeatureByPositionReverse(0)
2121     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2123     doc.ClearSelection2 True
2124     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2126     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2128     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2129     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2131     doc.ClearSelection2 True
2132     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2133     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2135     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2136     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2138     doc.ClearSelection2 True
2139     Set axis1 = WorldAxis(1, 0, 0)
2140     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2142     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2144     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
2146     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2147     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2149     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2151     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2152     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2162     doc.ClearSelection2 True
2163     StartSketch "XY", Nothing, 0.0#
2164     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2166     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2167     Require segment, "Sketch entity creation failed"
2168     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2170     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2172     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2174     Set feature = doc.FeatureByPositionReverse(0)
2175     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2177     doc.ClearSelection2 True
2178     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2180     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2182     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2183     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2185     doc.ClearSelection2 True
2186     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2187     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2189     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2190     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2192     doc.ClearSelection2 True
2193     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2195     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2197     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2198     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2200     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2202     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
2203     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2213     doc.ClearSelection2 True
2214     StartSketch "XY", Nothing, 0.0#
2215     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2217     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2218     Require segment, "Sketch entity creation failed"
2219     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2221     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2223     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2225     Set feature = doc.FeatureByPositionReverse(0)
2226     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2228     doc.ClearSelection2 True
2229     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2231     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2233     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2234     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2236     doc.ClearSelection2 True
2237     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2238     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2240     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2241     Remember "hole", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2243     doc.ClearSelection2 True
2244     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2246     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2248     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2249     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2"
2251     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2253     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
2254     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2263     doc.ClearSelection2 True
2264     StartSketch "XY", Nothing, 0.0#
2265     p = LocalPoint(0.0#, 0.0#, 0.0#)
2266     q = p
2267     p(0) = p(0) - 0.01#
2268     p(1) = p(1) - 0.015#
2269     q(0) = q(0) + 0.01#
2270     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2272     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2273     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2274     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2275     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2277     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2279     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2281     Set feature = doc.FeatureByPositionReverse(0)
2282     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2284     doc.ClearSelection2 True
2285     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2287     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2289     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2290     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2292     doc.ClearSelection2 True
2293     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2294     p = LocalPoint(0.0#, 0.015#, 0.005#)
2295     q = p
2296     p(0) = p(0) - 0.0025#
2297     p(1) = p(1) - 0.0025#
2298     q(0) = q(0) + 0.0025#
2299     q(1) = q(1) + 0.0025#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2301     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2302     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2303     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2304     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2306     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2308     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2310     Set feature = doc.FeatureByPositionReverse(0)
2311     Remember "boss_profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2313     doc.ClearSelection2 True
2314     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2316     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2318     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2319     Remember "boss", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2321     doc.ClearSelection2 True
2322     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2324     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2326     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2327     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2"
2329     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2331     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2332     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2341     doc.ClearSelection2 True
2342     StartSketch "XY", Nothing, 0.0#
2343     p = LocalPoint(0.0#, 0.0#, 0.0#)
2344     q = p
2345     p(0) = p(0) - 0.01#
2346     p(1) = p(1) - 0.015#
2347     q(0) = q(0) + 0.01#
2348     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2350     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2351     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2352     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2353     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2355     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2357     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2359     Set feature = doc.FeatureByPositionReverse(0)
2360     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2362     doc.ClearSelection2 True
2363     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2365     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2367     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2368     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2370     doc.ClearSelection2 True
2371     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2372     p = LocalPoint(0.0#, 0.015#, 0.005#)
2373     q = p
2374     p(0) = p(0) - 0.003#
2375     p(1) = p(1) - 0.0025#
2376     q(0) = q(0) + 0.003#
2377     q(1) = q(1) + 0.0025#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2379     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2380     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2381     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2382     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2384     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2386     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2388     Set feature = doc.FeatureByPositionReverse(0)
2389     Remember "boss_profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2391     doc.ClearSelection2 True
2392     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2394     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2396     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2397     Remember "boss", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2399     doc.ClearSelection2 True
2400     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2402     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2"
2404     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2405     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2"
2407     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2409     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2410     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2420     doc.ClearSelection2 True
2421     StartSketch "XY", Nothing, 0.0#
2422     p = LocalPoint(0.0#, 0.0#, 0.0#)
2423     q = LocalPoint(0.03#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2425     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2426     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2428     segment.ConstructionGeometry = False
2429     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2430     p = LocalPoint(0.03#, 0.0#, 0.0#)
2431     q = LocalPoint(0.04#, 0.01#, 0.0#)
2432     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    stepLabel = currentIdentity & ": Create3PointArc"
2434     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2435     Require segment, "Sketch entity creation failed"
2436     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2437     p = LocalPoint(0.04#, 0.01#, 0.0#)
2438     q = LocalPoint(0.04#, 0.03#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2440     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2441     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2443     segment.ConstructionGeometry = False
2444     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2446     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2448     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2450     Set feature = doc.FeatureByPositionReverse(0)
2451     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2453     doc.ClearSelection2 True
2454     StartSketch "YZ", Nothing, 0.0#
2455     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2457     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
2458     Require segment, "Sketch entity creation failed"
2459     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2461     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2463     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2465     Set feature = doc.FeatureByPositionReverse(0)
2466     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2468     doc.ClearSelection2 True
2469     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2471     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2472     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2474     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2476     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2477     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2487     doc.ClearSelection2 True
2488     StartSketch "XY", Nothing, 0.0#
2489     p = LocalPoint(0.0#, 0.0#, 0.0#)
2490     q = LocalPoint(0.03#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2492     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2493     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2495     segment.ConstructionGeometry = False
2496     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2497     p = LocalPoint(0.03#, 0.0#, 0.0#)
2498     q = LocalPoint(0.04#, 0.01#, 0.0#)
2499     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
    stepLabel = currentIdentity & ": Create3PointArc"
2501     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2502     Require segment, "Sketch entity creation failed"
2503     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2504     p = LocalPoint(0.04#, 0.01#, 0.0#)
2505     q = LocalPoint(0.04#, 0.03#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2507     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2508     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2510     segment.ConstructionGeometry = False
2511     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2513     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2515     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2517     Set feature = doc.FeatureByPositionReverse(0)
2518     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2520     doc.ClearSelection2 True
2521     StartSketch "YZ", Nothing, 0.0#
2522     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2524     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
2525     Require segment, "Sketch entity creation failed"
2526     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2530     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2532     Set feature = doc.FeatureByPositionReverse(0)
2533     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2535     doc.ClearSelection2 True
2536     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2538     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2539     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2541     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2543     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2544     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2554     doc.ClearSelection2 True
2555     StartSketch "XY", Nothing, 0.0#
2556     p = LocalPoint(0.0#, 0.0#, 0.0#)
2557     q = p
2558     p(0) = p(0) - 0.01#
2559     p(1) = p(1) - 0.01#
2560     q(0) = q(0) + 0.01#
2561     q(1) = q(1) + 0.01#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2563     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2564     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2565     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2566     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2568     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2570     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2572     Set feature = doc.FeatureByPositionReverse(0)
2573     Remember "bottom", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2575     doc.ClearSelection2 True
2576     StartSketch "XY", Nothing, 0.03#
2577     p = LocalPoint(0.0#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2579     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2580     Require segment, "Sketch entity creation failed"
2581     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2583     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2585     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2587     Set feature = doc.FeatureByPositionReverse(0)
2588     Remember "top", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2590     doc.ClearSelection2 True
2591     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2"
2593     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
2594     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2"
2596     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
2598     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
2599     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2609     doc.ClearSelection2 True
2610     StartSketch "XY", Nothing, 0.0#
2611     p = LocalPoint(0.0#, 0.0#, 0.0#)
2612     q = p
2613     p(0) = p(0) - 0.01#
2614     p(1) = p(1) - 0.01#
2615     q(0) = q(0) + 0.01#
2616     q(1) = q(1) + 0.01#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2618     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2619     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2620     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2621     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2623     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2625     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2627     Set feature = doc.FeatureByPositionReverse(0)
2628     Remember "bottom", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2630     doc.ClearSelection2 True
2631     StartSketch "XY", Nothing, 0.04#
2632     p = LocalPoint(0.0#, 0.0#, 0.04#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2634     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2635     Require segment, "Sketch entity creation failed"
2636     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2638     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2640     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2642     Set feature = doc.FeatureByPositionReverse(0)
2643     Remember "top", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2645     doc.ClearSelection2 True
2646     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2"
2648     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
2649     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2"
2651     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
2653     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
2654     Remember "2", feature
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
2670     doc.ClearSelection2 True
2671     StartSketch "XY", Nothing, 0.015#
2672     p = LocalPoint(0.0#, 0.0#, 0.015#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2674     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2675     Require segment, "Sketch entity creation failed"
2676     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2678     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2680     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2682     Set feature = doc.FeatureByPositionReverse(0)
2683     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2685     doc.ClearSelection2 True
2686     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2688     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2690     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2691     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2699     doc.ClearSelection2 True
2700     StartSketch "XY", Nothing, 0.02#
2701     p = LocalPoint(0.0#, 0.0#, 0.02#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2703     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2704     Require segment, "Sketch entity creation failed"
2705     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2707     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2709     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2711     Set feature = doc.FeatureByPositionReverse(0)
2712     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2714     doc.ClearSelection2 True
2715     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2717     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2719     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2720     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2729     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2731     doc.SketchManager.Insert3DSketch True
2732     p = Array(0.0#, 0.0#, 0.0#)
2733     q = Array(0.02#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2735     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2736     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2738     segment.ConstructionGeometry = False
2739     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2740     p = Array(0.02#, 0.0#, 0.0#)
2741     q = Array(0.02#, 0.02#, 0.01#)
    stepLabel = currentIdentity & ": CreateLine"
2743     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2744     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2746     segment.ConstructionGeometry = False
2747     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2749     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2751     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2753     Set feature = doc.FeatureByPositionReverse(0)
2754     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2756     doc.ClearSelection2 True
2757     StartSketch "YZ", Nothing, 0.0#
2758     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2760     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
2761     Require segment, "Sketch entity creation failed"
2762     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2764     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2766     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2768     Set feature = doc.FeatureByPositionReverse(0)
2769     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2771     doc.ClearSelection2 True
2772     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2774     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2775     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2777     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2779     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2780     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2791     doc.SketchManager.Insert3DSketch True
2792     p = Array(0.0#, 0.0#, 0.0#)
2793     q = Array(0.02#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
2795     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2796     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2798     segment.ConstructionGeometry = False
2799     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2800     p = Array(0.02#, 0.0#, 0.0#)
2801     q = Array(0.02#, 0.02#, 0.015#)
    stepLabel = currentIdentity & ": CreateLine"
2803     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2804     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2806     segment.ConstructionGeometry = False
2807     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2809     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch"
2811     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2813     Set feature = doc.FeatureByPositionReverse(0)
2814     Remember "path", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2816     doc.ClearSelection2 True
2817     StartSketch "YZ", Nothing, 0.0#
2818     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2820     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
2821     Require segment, "Sketch entity creation failed"
2822     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2824     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2826     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2828     Set feature = doc.FeatureByPositionReverse(0)
2829     Remember "profile", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2831     doc.ClearSelection2 True
2832     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2"
2834     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2835     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2"
2837     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2839     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2840     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2850     doc.ClearSelection2 True
2851     StartSketch "XY", Nothing, 0.0#
2852     p = LocalPoint(0.0#, 0.0#, 0.0#)
2853     q = p
2854     p(0) = p(0) - 0.01#
2855     p(1) = p(1) - 0.015#
2856     q(0) = q(0) + 0.01#
2857     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2859     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2860     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2861     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2862     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2864     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2866     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2868     Set feature = doc.FeatureByPositionReverse(0)
2869     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2871     doc.ClearSelection2 True
2872     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2874     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2876     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2877     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2879     doc.ClearSelection2 True
2880     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2882     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2884     doc.GraphicsRedraw2
2885     Set feature = lastFeature
2886     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
2896     doc.ClearSelection2 True
2897     StartSketch "XY", Nothing, 0.0#
2898     p = LocalPoint(0.0#, 0.0#, 0.0#)
2899     q = p
2900     p(0) = p(0) - 0.01#
2901     p(1) = p(1) - 0.015#
2902     q(0) = q(0) + 0.01#
2903     q(1) = q(1) + 0.015#
    stepLabel = currentIdentity & ": CreateCornerRectangle"
2905     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2906     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2907     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2908     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2910     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2912     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2914     Set feature = doc.FeatureByPositionReverse(0)
2915     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2917     doc.ClearSelection2 True
2918     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2920     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2922     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2923     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2925     doc.ClearSelection2 True
2926     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2928     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2930     doc.GraphicsRedraw2
2931     Set feature = lastFeature
2932     Remember "2", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2934     doc.ClearSelection2 True
2935     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
2937     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
2939     doc.GraphicsRedraw2
2940     Set feature = lastFeature
2941     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
2949     doc.ClearSelection2 True
2950     StartSketch "XY", Nothing, 0.0#
2951     p = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateCircleByRadius"
2953     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
2954     Require segment, "Sketch entity creation failed"
2955     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2957     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
2959     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2961     Set feature = doc.FeatureByPositionReverse(0)
2962     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
2964     doc.ClearSelection2 True
2965     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
2967     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2969     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2970     Remember "1", feature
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
3121     doc.ClearSelection2 True
3122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3123     Set feature = InsertComponent("P01a", "block", transform, True)
3124     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3126     doc.ClearSelection2 True
3127     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3128     Set feature = InsertComponent("P02a", "ring", transform, False)
3129     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3136     doc.ClearSelection2 True
3137     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3138     Set feature = InsertComponent("P01a", "block", transform, True)
3139     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3141     doc.ClearSelection2 True
3142     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3143     Set feature = InsertComponent("P02a", "ring", transform, False)
3144     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3146     doc.ClearSelection2 True
3147     Set feature = components("block")
3148     Ground feature, False
3149     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3156     doc.ClearSelection2 True
3157     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3158     Set feature = InsertComponent("P01a", "block", transform, True)
3159     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3161     doc.ClearSelection2 True
3162     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3163     Set feature = InsertComponent("P02a", "ring", transform, False)
3164     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3166     doc.ClearSelection2 True
3167     Set feature = components("ring")
3168     Ground feature, True
3169     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3176     doc.ClearSelection2 True
3177     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3178     Set feature = InsertComponent("P01a", "block", transform, True)
3179     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3181     doc.ClearSelection2 True
3182     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3183     Set feature = InsertComponent("P02a", "ring", transform, False)
3184     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3186     doc.ClearSelection2 True
3187     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
3189     feature.Visible = 0
3190     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3197     doc.ClearSelection2 True
3198     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3199     Set feature = InsertComponent("P01a", "block", transform, True)
3200     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3202     doc.ClearSelection2 True
3203     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3204     Set feature = InsertComponent("P02a", "ring", transform, False)
3205     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3207     doc.ClearSelection2 True
3208     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
3210     If feature.SetSuppression2(0) <> 0 Then Err.Raise 5, , "Component suppression failed"
3211     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3218     doc.ClearSelection2 True
3219     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3220     Set feature = InsertComponent("P01a", "block", transform, True)
3221     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3223     doc.ClearSelection2 True
3224     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3225     Set feature = InsertComponent("P02a", "ring", transform, False)
3226     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3228     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3230     doc.ClearSelection2 True
3231     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3232     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3233     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3234     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3241     doc.ClearSelection2 True
3242     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3243     Set feature = InsertComponent("P01a", "block", transform, True)
3244     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3246     doc.ClearSelection2 True
3247     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3248     Set feature = InsertComponent("P02a", "ring", transform, False)
3249     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3253     doc.ClearSelection2 True
3254     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3255     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3256     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3257     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3264     doc.ClearSelection2 True
3265     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3266     Set feature = InsertComponent("P01a", "block", transform, True)
3267     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3269     doc.ClearSelection2 True
3270     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3271     Set feature = InsertComponent("P02a", "ring", transform, False)
3272     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3274     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3276     doc.ClearSelection2 True
3277     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3278     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3279     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3280     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3287     doc.ClearSelection2 True
3288     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3289     Set feature = InsertComponent("P01a", "block", transform, True)
3290     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3292     doc.ClearSelection2 True
3293     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3294     Set feature = InsertComponent("P02a", "ring", transform, False)
3295     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3297     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3299     doc.ClearSelection2 True
3300     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3301     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3302     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3303     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3310     doc.ClearSelection2 True
3311     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3312     Set feature = InsertComponent("P01a", "block", transform, True)
3313     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3315     doc.ClearSelection2 True
3316     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3317     Set feature = InsertComponent("P02a", "ring", transform, False)
3318     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3320     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3322     doc.ClearSelection2 True
3323     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3324     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3325     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
3326     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3333     doc.ClearSelection2 True
3334     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3335     Set feature = InsertComponent("P01a", "block", transform, True)
3336     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3338     doc.ClearSelection2 True
3339     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3340     Set feature = InsertComponent("P02a", "ring", transform, False)
3341     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3343     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3345     doc.ClearSelection2 True
3346     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3347     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3348     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
3349     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3356     doc.ClearSelection2 True
3357     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3358     Set feature = InsertComponent("P03a", "P03a", transform, True)
3359     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3361     doc.ClearSelection2 True
3362     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3363     Set feature = InsertComponent("P16a", "P16a", transform, False)
3364     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3366     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3368     doc.ClearSelection2 True
3369     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3370     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3371     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3373     doc.ClearSelection2 True
3374     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3375     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3376     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3377     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3384     doc.ClearSelection2 True
3385     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3386     Set feature = InsertComponent("P03a", "P03a", transform, True)
3387     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3389     doc.ClearSelection2 True
3390     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3391     Set feature = InsertComponent("P16a", "P16a", transform, False)
3392     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3394     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3396     doc.ClearSelection2 True
3397     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3398     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3399     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3401     doc.ClearSelection2 True
3402     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3403     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3404     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3405     Remember "2", feature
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
3423     doc.ClearSelection2 True
3424     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3425     Set feature = InsertComponent("P01a", "block", transform, True)
3426     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3428     doc.ClearSelection2 True
3429     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3430     Set feature = InsertComponent("P02a", "ring", transform, False)
3431     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3433     doc.ClearSelection2 True
3434     Set axis1 = WorldAxis(1, 0, 0)
3435     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3437     doc.ClearSelection2 True
3438     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData"
3440     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3442     data.Mark = 1
    stepLabel = currentIdentity & ": Select4"
3444     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2"
3446     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
3448     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3450     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
3451     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3461     doc.ClearSelection2 True
3462     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3463     Set feature = InsertComponent("P01a", "block", transform, True)
3464     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3466     doc.ClearSelection2 True
3467     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3468     Set feature = InsertComponent("P02a", "ring", transform, False)
3469     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3471     doc.ClearSelection2 True
3472     Set axis1 = WorldAxis(1, 0, 0)
3473     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3475     doc.ClearSelection2 True
3476     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData"
3478     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3480     data.Mark = 1
    stepLabel = currentIdentity & ": Select4"
3482     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2"
3484     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2"
3486     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3488     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
3489     Remember "2", feature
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
3513     doc.ClearSelection2 True
3514     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3515     Set feature = InsertComponent("P01a", "block", transform, True)
3516     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3518     doc.ClearSelection2 True
3519     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3520     Set feature = InsertComponent("P02a", "ring", transform, False)
3521     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3523     doc.ClearSelection2 True
3524     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3526     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3528     doc.GraphicsRedraw2
3529     Set feature = lastFeature
3530     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
    stepLabel = currentIdentity & ": ClearSelection2"
3538     doc.ClearSelection2 True
3539     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3540     Set feature = InsertComponent("P01a", "block", transform, True)
3541     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3543     doc.ClearSelection2 True
3544     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3545     Set feature = InsertComponent("P02a", "ring", transform, False)
3546     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3548     doc.ClearSelection2 True
3549     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3551     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3553     doc.GraphicsRedraw2
3554     Set feature = lastFeature
3555     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    stepLabel = currentIdentity & ": ClearSelection2"
3565     doc.ClearSelection2 True
3566     StartSketch "XZ", Nothing, 0.0#
3567     p = LocalPoint(0.0#, 0.0#, 0.0#)
3568     q = LocalPoint(0.04#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
3570     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3571     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3573     segment.ConstructionGeometry = False
3574     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3575     p = LocalPoint(0.04#, 0.0#, 0.0#)
3576     q = LocalPoint(0.04#, 0.0#, 0.005#)
    stepLabel = currentIdentity & ": CreateLine"
3578     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3579     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3581     segment.ConstructionGeometry = False
3582     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3583     p = LocalPoint(0.04#, 0.0#, 0.005#)
3584     q = LocalPoint(0.005#, 0.0#, 0.005#)
    stepLabel = currentIdentity & ": CreateLine"
3586     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3587     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3589     segment.ConstructionGeometry = False
3590     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3591     p = LocalPoint(0.005#, 0.0#, 0.005#)
3592     q = LocalPoint(0.005#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateLine"
3594     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3595     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3597     segment.ConstructionGeometry = False
3598     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3599     p = LocalPoint(0.005#, 0.0#, 0.03#)
3600     q = LocalPoint(0.0#, 0.0#, 0.03#)
    stepLabel = currentIdentity & ": CreateLine"
3602     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3603     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3605     segment.ConstructionGeometry = False
3606     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3607     p = LocalPoint(0.0#, 0.0#, 0.03#)
3608     q = LocalPoint(0.0#, 0.0#, 0.0#)
    stepLabel = currentIdentity & ": CreateLine"
3610     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3611     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3613     segment.ConstructionGeometry = False
3614     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3616     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch"
3618     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3620     Set feature = doc.FeatureByPositionReverse(0)
3621     Remember "0", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3623     doc.ClearSelection2 True
3624     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2"
3626     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3628     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3629     Remember "1", feature
    stepLabel = currentIdentity & ": ClearSelection2"
3631     doc.ClearSelection2 True
3632     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
3633     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3635     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3636     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
