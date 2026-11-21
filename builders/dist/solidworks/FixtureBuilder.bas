Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.21.3 (SW 2026 compatibility).
Private Const BUILDER_VERSION As String = "2026.11.21.3"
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
Private swMajor As Long
Private apiInputs As String
Private callInputs As String
Private entityModeSaved As Boolean
Private oldAddToDB As Boolean
Private mitigations As Object
Private primaryFailures As Object
Private fallbackSuccesses As Object
Private sketchPlane As String
Private matrixLogged As Boolean

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
53     On Error GoTo Fatal
54     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
56     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
58     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
59     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
61     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
63     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
64     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
66     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
68     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
69     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
71     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
73     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
74     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
76     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
78     revision = app.RevisionNumber()
79     pieces = Split(revision, ".")
80     swMajor = CLng(pieces(0))
81     version = CStr(CLng(pieces(0)) + 1992)
82     build = "0"
83     If UBound(pieces) > 0 Then
84         build = pieces(1)
85         For i = 2 To UBound(pieces)
86             build = build & "-" & pieces(i)
        Next i
    End If
89     target = OUTPUT_FOLDER
90     Set fs = CreateObject("Scripting.FileSystemObject")
91     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
94         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
96         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
98     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
100     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
103     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
105     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
107     oldStep = app.GetUserPreferenceIntegerValue(78)
108     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
110     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
111     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
113     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
114     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
115     For i = 0 To 99 - 1
116         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
118     Set shellApp = CreateObject("WScript.Shell")
119     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
123     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
124     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
125     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
128     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
129     On Error Resume Next
130     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
131     Resume Cleanup
Cleanup:
133     On Error Resume Next
134     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
136     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
137     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
138     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
140     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
141     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
142     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
144     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
145     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
146     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
148     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
149     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
150     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
152     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
153     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
154     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
164     On Error GoTo Failed
165     Set doc = Nothing
166     Set loadedDocs = Nothing
167     started = Timer
168     identity = DesignId(index)
169     currentIdentity = identity
170     Set mitigations = CreateObject("Scripting.Dictionary")
171     Set primaryFailures = CreateObject("Scripting.Dictionary")
172     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
173     matrixLogged = False
174     apiInputs = "": callInputs = ""
175     stepLabel = identity & ": preflight"
176     status = "failed"
177     files = "[]"
178     currentFolder = folder
179     message = Unsupported(index)
180     If Len(message) = 0 Then message = MissingDependency(index, folder)
181     If major < 26 Then message = "needs SolidWorks 2018+"
182     If Len(message) > 0 Then
183         status = "not_scripted"
184         GoTo Finished
    End If
186     Set refs = CreateObject("Scripting.Dictionary")
187     Set components = CreateObject("Scripting.Dictionary")
188     Set loadedDocs = New Collection
189     Set lastFeature = Nothing
190     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
192     Set doc = app.NewDocument(template, 0, 0#, 0#)
193     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
195     oldFeatureErrors = doc.ShowFeatureErrorDialog
196     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
198     doc.ShowFeatureErrorDialog = False
199     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
201     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
202     Set fs = CreateObject("Scripting.FileSystemObject")
203     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
204     stepFile = identity & ".step"
205     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
207     SaveFile fs.BuildPath(folder, native)
208     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
210     SaveFile fs.BuildPath(folder, stepFile)
211     status = "ok"
212     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
213     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
216     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
217     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
218     status = "failed"
219     files = "[]"
220     Resume Finished
Finished:
222     On Error GoTo ReportFailed
223     priorRows = resultRows
224     If Len(priorRows) > 0 Then priorRows = priorRows & ","
225     GoSub PersistRow
226     On Error GoTo CleanupFailed
227     EndEntity
228     If status <> "ok" Then
229         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
231         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
233         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
235         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
237     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
239         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
241         app.CloseDoc doc.GetTitle()
    End If
243     Set doc = Nothing
244     If Not loadedDocs Is Nothing Then
245         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
247             app.CloseDoc CStr(title)
        Next title
    End If
250     Set loadedDocs = Nothing
251     On Error GoTo ReportFailed
252     GoSub PersistRow
253     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
254     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
257     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
258     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
259     status = "failed"
260     files = "[]"
261     GoSub PersistRow
262     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
265     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
267     elapsed = Timer - started
268     If elapsed < 0 Then elapsed = elapsed + 86400#
269     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
273     resultRows = priorRows & resultRow
274     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
275     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
281     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
282     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
287     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
289     TryTopologySelect = topology.Select4(appendSelection, data)
290     Exit Function
Failed:
292     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False)
296     If swMajor < 34 Then Exit Sub
297     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
298     mitigations(itemName) = mitigations(itemName) + 1
299     If primaryFailed Then
300         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
301         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
302         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
308     For Each itemName In mitigations.Keys
309         If Len(entries) > 0 Then entries = entries & " "
310         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
311         If primaryFailures.Exists(itemName) Then
312             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
315     If Len(entries) = 0 Then entries = "none"
316     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
321     For Each itemName In mitigations.Keys
322         If Len(entries) > 0 Then entries = entries & ","
323         counts = "{""count"":" & CStr(mitigations(itemName))
324         If primaryFailures.Exists(itemName) Then
325             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
327         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
329     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
334     channel = FreeFile
335     Open folder & "\FixtureBuilder.log" For Append As #channel
336     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
339     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
344     Set fs = CreateObject("Scripting.FileSystemObject")
345     If Len(tried) > 0 Then tried = tried & "; "
346     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
348     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
355     Set fs = CreateObject("Scripting.FileSystemObject")
356     Select Case kind
        Case "part"
358             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
360             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
362             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
364     If Len(override) > 0 Then
365         candidate = TryTemplate(override, tried)
366         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
369     defaultTemplate = app.GetUserPreferenceStringValue(preference)
370     If Len(defaultTemplate) > 0 Then
371         candidate = TryTemplate(defaultTemplate, tried)
372         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
375     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
377     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
379     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
381     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
383     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
385     extension = fs.GetExtensionName(filename)
386     For Each folder In Split(folders, ";")
387         folder = Trim$(CStr(folder))
388         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
390             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
391             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
393             match = fs.BuildPath(folder, "*." & extension)
394             If Len(tried) > 0 Then tried = tried & "; "
395             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
397             If fs.FolderExists(folder) Then
398                 match = Dir$(match)
399                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
401                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
402                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
403                     match = Dir$()
                Loop
            End If
        End If
    Next folder
408     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
412     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
418     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
419     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
425     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
427     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
429     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
431     Set manager = doc.Extension.CustomPropertyManager("")
432     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
434         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
436         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
439     configs = doc.GetConfigurationNames()
440     If Not IsEmpty(configs) Then
441         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
443             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
444             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
446                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
448                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
456     text = Replace(text, "\", "\\")
457     text = Replace(text, Chr$(34), "\" & Chr$(34))
458     text = Replace(text, vbCr, "\r")
459     text = Replace(text, vbLf, "\n")
460     text = Replace(text, vbTab, "\t")
461     For code = 0 To 31
462         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
464     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
469     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
470     Set regex = CreateObject("VBScript.RegExp")
471     regex.Global = True
472     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
473     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
478     Set stream = CreateObject("ADODB.Stream")
479     stream.Type = 2
480     stream.Charset = "utf-8"
481     stream.Open
482     stream.WriteText text
483     stream.Position = 0
484     stream.Type = 1
485     stream.Position = 3
486     Set binaryStream = CreateObject("ADODB.Stream")
487     binaryStream.Type = 1
488     binaryStream.Open
489     stream.CopyTo binaryStream
490     binaryStream.SaveToFile path, 2
491     binaryStream.Close
492     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
496     If itemName = "last" Then
497         Set Ref = lastFeature
    Else
499         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
504     Require feature, "Feature API returned no feature"
505     Set lastFeature = feature
506     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
508     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
512     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
516     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long
522     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
524     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
526     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
528     If TypeOf entity Is SldWorks.SketchSegment Then
529         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
531         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
533         Set topology = entity
534         If swMajor >= 34 Then
535             selected = TryTopologySelect(topology, appendSelection, data)
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
538             selected = topology.Select4(appendSelection, data)
        End If
540         If Not selected Then
541             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
542             RecordMitigation "select4->multiselect2", True
543             before = 0
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
545             If appendSelection Then before = doc.SelectionManager.GetSelectedObjectCount2(-1)
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
547             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
548                 If Not AppendCountConfirms(appendSelection, before) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
550             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one.
    Dim after As Long
559     If Not appendSelection Then Exit Function
560     RecordMitigation "multiselect2-append-count", True
561     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
562     callInputs = callInputs & " selected-before=" & CStr(before) & " after=" & CStr(after)
563     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after=" & CStr(after)
564     If after <> before + 1 Then Exit Function
565     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
566     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
572     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
573     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
574     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
575     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
582     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
584     bodies = PartDocument(doc).GetBodies2(0, False)
585     If Not IsEmpty(bodies) Then
586         For Each body In bodies
587             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
589                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
592                 entities = body.GetEdges()
            End If
594             If Not IsEmpty(entities) Then
595                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
597                     closeFlag = entity.GetClosestPointOn(x, y, z)
598                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
599                     matches = False
600                     If distance <= 0.0000001 ^ 2 Then
601                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
603                             normal = entity.Normal
604                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
607                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
609                             tangent = curve.Evaluate2(closeFlag(3), 1)
610                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
611                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
614                     If matches Then
615                         count = count + 1
616                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
622     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
628     doc.ClearSelection2 True
629     If Not face Is Nothing Then
630         sketchPlane = "face"
631         Pick face, False, 0
    Else
633         sketchPlane = plane
634         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
636         Set feature = doc.FirstFeature()
637         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
639             If feature.GetTypeName2() = "RefPlane" Then
640                 If count = wanted Then Exit Do
641                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
644             Set feature = feature.GetNextFeature()
        Loop
646         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
648         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
649         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
651             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
652             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
654             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
656             Set feature = doc.FeatureByPositionReverse(0)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
658             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
662     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
664     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
669     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
671     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
672     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
673     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
675     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
677     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
678     Require active, "Assembly activation failed"
679     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
681     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
682     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
684     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
685     Set components(itemName) = component
686     Ground component, grounded
687     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
692     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
694     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
695     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
697         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
700         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
706     Set assemblyDoc = doc
707     On Error GoTo Failed
708     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
710     Set doc = component.GetModelDoc2()
711     Require doc, "Component model is not loaded"
712     Set entity = Geom(kind, x, y, z, nx, ny, nz)
713     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
715     Set ComponentGeom = component.GetCorrespondingEntity(entity)
716     Require ComponentGeom, "Component entity mapping failed"
717     Exit Function
Failed:
719     message = "(line " & CStr(Erl) & "): " & Err.Description
720     Set doc = assemblyDoc
721     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
727     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
728     If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
729     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
734     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
736     Set feature = doc.FirstFeature()
737     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
739         If feature.GetTypeName2() = "RefPlane" Then
740             If count = wanted Then Exit Do
741             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
744         Set feature = feature.GetNextFeature()
    Loop
746     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
748     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
750     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
751     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
753         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
754         Require feature, "Reference plane failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
756         Set feature = doc.FeatureByPositionReverse(0)
    End If
758     Require feature, "Reference plane failed"
759     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
765     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
767     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
769     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
770     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
772     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
774     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
776     doc.ClearSelection2 True
777     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
779     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
781     Set WorldAxis = doc.FeatureByPositionReverse(0)
782     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
788     Set vertex = edge.GetStartVertex()
789     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
791     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
793     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
794     For i = 0 To 1
795         Set vertex = vertices(i)
796         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
798         point = vertex.GetPoint()
799         If PointDistance(point, startPoint) <= 0.0000001 Then
800             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
802             radii(i) = endRadius
        Else
804             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
807     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
808     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
812     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
818     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
819     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
821     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
826     ReDim result(LBound(values) To UBound(values))
827     For i = LBound(values) To UBound(values)
828         result(i) = CDbl(values(i))
    Next i
830     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
835     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
837     Set point = app.GetMathUtility().CreatePoint(coordinates)
838     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
840     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
842     Set point = point.MultiplyTransform(sketchTransform)
843     Require point, "Math point transform failed"
844     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
847         values = point.ArrayData
848         RecordMitigation "arraydata-copy-always"
849         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
850             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
852             LocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
856         LocalPoint = point.ArrayData
    End If
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
866     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
867     If planar Then
868         mapped = PlaneMap(x, y, z)
869         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
870             RecoverLocalPoint = mapped
871             Exit Function
        End If
    End If
874     RecordMitigation "localpoint-zero-detected"
875     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
876     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
877     If Not matrixLogged Then
878         If IsArray(matrix) Then
879             note = note & " matrix=" & NumberList(matrix)
        Else
881             note = note & " matrix=unavailable"
        End If
883         matrixLogged = True
    End If
885     If MatrixUsable(matrix) Then
886         localValues = MatrixPoint(matrix, x, y, z)
887         If planar Then
888             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
889                 RecordMitigation "localpoint-matrix-mismatch"
890                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
891                 localValues = Empty
            End If
        End If
894         If IsArray(localValues) Then
895             RecordMitigation "localpoint-matrix"
896             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
897             RecoverLocalPoint = localValues
898             Exit Function
        End If
    End If
901     If planar Then
902         RecordMitigation "localpoint-planemap"
903         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
904         RecoverLocalPoint = mapped
905         Exit Function
    End If
907     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
908     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
914     On Error GoTo Failed
915     TransformValues = sketchTransform.ArrayData
916     Exit Function
Failed:
918     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
924     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
934     If Not IsArray(matrix) Then Exit Function
935     first = LBound(matrix)
936     If UBound(matrix) - first < 12 Then Exit Function
937     For i = 0 To 12
938         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
940     For i = 0 To 2
941         For j = 0 To 2
942             dot = 0#
943             For k = 0 To 2
944                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
946             expected = 0#
947             If i = j Then expected = 1#
948             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
951     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
957     first = LBound(matrix)
958     scaleFactor = CDbl(matrix(first + 12))
959     For j = 0 To 2
960         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
962     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
967     For i = LBound(values) To UBound(values)
968         If i > LBound(values) Then text = text & ","
969         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
971     NumberList = text
End Function

Private Sub BeginEntity()
975     If swMajor < 34 Then Exit Sub
976     oldAddToDB = doc.SketchManager.AddToDB
977     entityModeSaved = True
978     doc.SketchManager.AddToDB = True
979     RecordMitigation "addtodb-always"
980     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
984     If Not entityModeSaved Then Exit Sub
985     doc.SketchManager.AddToDB = oldAddToDB
986     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
992     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
994     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
996     Set display = doc.AddDimension2(x, y, z)
997     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
999     Set value = display.GetDimension2(0)
1000     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1002     value.SystemValue = size
End Sub

Private Function DesignId(ByVal index As Long) As String
1006     Select Case index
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
1110     Select Case index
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
1214     Select Case index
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
1318     Select Case index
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
1422     Select Case index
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
1498             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1499             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
1501             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1502             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
1504             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1505             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
1507             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1508             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
1510             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1511             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
1513             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1514             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
1516             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1517             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
1519             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1520             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
1522             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1523             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
1525             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1526             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
1528             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1529             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
1531             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1532             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
1534             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1535             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
1537             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1538             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
1540             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1541             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
1543             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1544             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
1546             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1547             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
1549             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1550             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
1552             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1553             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
1555             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1556             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
1558             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1559             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
1561             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1562             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
1564             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1565             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1576     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1579     doc.ClearSelection2 True
1580     StartSketch "XY", Nothing, 0.0#
1581     p = LocalPoint(0.0#, 0.0#, 0.0#)
1582     q = p
1583     p(0) = p(0) - 0.01#
1584     p(1) = p(1) - 0.015#
1585     q(0) = q(0) + 0.01#
1586     q(1) = q(1) + 0.015#
1587     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1588     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1590     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1591     EndEntity
1592     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1593     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1594     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1596     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1598     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1600     Set feature = doc.FeatureByPositionReverse(0)
1601     Remember "0", feature
1602     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1605     doc.ClearSelection2 True
1606     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1608     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1610     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1611     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1619     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1620     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1622     doc.ClearSelection2 True
1623     StartSketch "XY", Nothing, 0.0#
1624     p = LocalPoint(0.0#, 0.0#, 0.0#)
1625     q = p
1626     p(0) = p(0) - 0.01#
1627     p(1) = p(1) - 0.015#
1628     q(0) = q(0) + 0.01#
1629     q(1) = q(1) + 0.015#
1630     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1631     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1633     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1634     EndEntity
1635     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1636     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1637     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1639     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1641     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1643     Set feature = doc.FeatureByPositionReverse(0)
1644     Remember "0", feature
1645     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1648     doc.ClearSelection2 True
1649     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1651     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1653     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1654     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
1663     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
1664     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1666     doc.ClearSelection2 True
1667     StartSketch "XZ", Nothing, 0.0#
1668     p = LocalPoint(0.02#, 0.0#, 0.0#)
1669     q = LocalPoint(0.03#, 0.0#, 0.04#)
1670     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1671     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1673     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1674     EndEntity
1675     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1676     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1677     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1679     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1681     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1683     Set feature = doc.FeatureByPositionReverse(0)
1684     Remember "0", feature
1685     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
1686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1688     doc.ClearSelection2 True
1689     Set feature = Ref("last")
1690     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1692     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1694     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1696     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1698     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1699     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
1708     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
1709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1711     doc.ClearSelection2 True
1712     StartSketch "XZ", Nothing, 0.0#
1713     p = LocalPoint(0.02#, 0.0#, 0.0#)
1714     q = LocalPoint(0.03#, 0.0#, 0.04#)
1715     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1716     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1718     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1719     EndEntity
1720     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1721     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1722     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1724     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1726     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1728     Set feature = doc.FeatureByPositionReverse(0)
1729     Remember "0", feature
1730     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
1731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1733     doc.ClearSelection2 True
1734     Set feature = Ref("last")
1735     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1737     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1739     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1741     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1743     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1744     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
1753     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1756     doc.ClearSelection2 True
1757     StartSketch "XY", Nothing, 0.0#
1758     p = LocalPoint(0.0#, 0.0#, 0.0#)
1759     q = p
1760     p(0) = p(0) - 0.01#
1761     p(1) = p(1) - 0.015#
1762     q(0) = q(0) + 0.01#
1763     q(1) = q(1) + 0.015#
1764     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1765     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1767     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1768     EndEntity
1769     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1770     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1771     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1773     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1775     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1777     Set feature = doc.FeatureByPositionReverse(0)
1778     Remember "0", feature
1779     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1782     doc.ClearSelection2 True
1783     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1785     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1787     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1788     Remember "1", feature
1789     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
1790     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1792     doc.ClearSelection2 True
1793     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1794     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1796     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
1797     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
1806     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1807     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1809     doc.ClearSelection2 True
1810     StartSketch "XY", Nothing, 0.0#
1811     p = LocalPoint(0.0#, 0.0#, 0.0#)
1812     q = p
1813     p(0) = p(0) - 0.01#
1814     p(1) = p(1) - 0.015#
1815     q(0) = q(0) + 0.01#
1816     q(1) = q(1) + 0.015#
1817     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1818     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1820     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1821     EndEntity
1822     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1823     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1824     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1826     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1828     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1830     Set feature = doc.FeatureByPositionReverse(0)
1831     Remember "0", feature
1832     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1833     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1835     doc.ClearSelection2 True
1836     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1838     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1840     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1841     Remember "1", feature
1842     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
1843     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1845     doc.ClearSelection2 True
1846     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1847     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1849     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
1850     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1858     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1861     doc.ClearSelection2 True
1862     StartSketch "XY", Nothing, 0.0#
1863     p = LocalPoint(0.0#, 0.0#, 0.0#)
1864     q = p
1865     p(0) = p(0) - 0.01#
1866     p(1) = p(1) - 0.015#
1867     q(0) = q(0) + 0.01#
1868     q(1) = q(1) + 0.015#
1869     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1870     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1872     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1873     EndEntity
1874     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1875     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1876     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1878     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1880     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1882     Set feature = doc.FeatureByPositionReverse(0)
1883     Remember "0", feature
1884     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1885     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1887     doc.ClearSelection2 True
1888     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1890     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1892     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1893     Remember "1", feature
1894     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
1895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1897     doc.ClearSelection2 True
1898     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1900     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1901     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
1902     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1910     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1911     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1913     doc.ClearSelection2 True
1914     StartSketch "XY", Nothing, 0.0#
1915     p = LocalPoint(0.0#, 0.0#, 0.0#)
1916     q = p
1917     p(0) = p(0) - 0.01#
1918     p(1) = p(1) - 0.015#
1919     q(0) = q(0) + 0.01#
1920     q(1) = q(1) + 0.015#
1921     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1922     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1924     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1925     EndEntity
1926     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1927     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1928     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1930     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1932     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1934     Set feature = doc.FeatureByPositionReverse(0)
1935     Remember "0", feature
1936     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1937     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1939     doc.ClearSelection2 True
1940     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1942     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1944     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1945     Remember "1", feature
1946     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
1947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1949     doc.ClearSelection2 True
1950     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1952     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1953     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
1954     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1962     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1965     doc.ClearSelection2 True
1966     StartSketch "XY", Nothing, 0.0#
1967     p = LocalPoint(0.0#, 0.0#, 0.0#)
1968     q = p
1969     p(0) = p(0) - 0.01#
1970     p(1) = p(1) - 0.015#
1971     q(0) = q(0) + 0.01#
1972     q(1) = q(1) + 0.015#
1973     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1974     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1976     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1977     EndEntity
1978     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1979     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1980     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1982     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1984     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1986     Set feature = doc.FeatureByPositionReverse(0)
1987     Remember "0", feature
1988     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1991     doc.ClearSelection2 True
1992     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1994     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1996     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1997     Remember "1", feature
1998     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
1999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2001     doc.ClearSelection2 True
2002     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
2003     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2005     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
2006     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2007     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
2017     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2020     doc.ClearSelection2 True
2021     StartSketch "XY", Nothing, 0.0#
2022     p = LocalPoint(0.0#, 0.0#, 0.0#)
2023     q = p
2024     p(0) = p(0) - 0.01#
2025     p(1) = p(1) - 0.015#
2026     q(0) = q(0) + 0.01#
2027     q(1) = q(1) + 0.015#
2028     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2029     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2031     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2032     EndEntity
2033     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2034     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2035     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2037     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2039     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2041     Set feature = doc.FeatureByPositionReverse(0)
2042     Remember "0", feature
2043     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2044     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2046     doc.ClearSelection2 True
2047     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2049     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2051     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2052     Remember "1", feature
2053     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
2054     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2056     doc.ClearSelection2 True
2057     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
2058     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
2059     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2061     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
2062     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2063     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
2073     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2076     doc.ClearSelection2 True
2077     StartSketch "XY", Nothing, 0.0#
2078     p = LocalPoint(0.0#, 0.0#, 0.0#)
2079     q = p
2080     p(0) = p(0) - 0.01#
2081     p(1) = p(1) - 0.015#
2082     q(0) = q(0) + 0.01#
2083     q(1) = q(1) + 0.015#
2084     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2085     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2087     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2088     EndEntity
2089     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2090     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2091     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2093     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2095     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2097     Set feature = doc.FeatureByPositionReverse(0)
2098     Remember "0", feature
2099     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2100     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2102     doc.ClearSelection2 True
2103     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2105     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2107     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2108     Remember "1", feature
2109     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
2110     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2112     doc.ClearSelection2 True
2113     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
2114     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
2115     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2117     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
2118     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2119     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2130     doc.ClearSelection2 True
2131     StartSketch "XY", Nothing, 0.0#
2132     p = LocalPoint(0.0#, 0.0#, 0.0#)
2133     q = p
2134     p(0) = p(0) - 0.01#
2135     p(1) = p(1) - 0.015#
2136     q(0) = q(0) + 0.01#
2137     q(1) = q(1) + 0.015#
2138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2139     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2141     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2142     EndEntity
2143     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2144     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2145     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2147     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2149     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2151     Set feature = doc.FeatureByPositionReverse(0)
2152     Remember "0", feature
2153     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2154     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2156     doc.ClearSelection2 True
2157     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2159     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2161     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2162     Remember "1", feature
2163     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
2164     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2166     doc.ClearSelection2 True
2167     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2169     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
2170     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2171     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2179     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2182     doc.ClearSelection2 True
2183     StartSketch "XY", Nothing, 0.0#
2184     p = LocalPoint(0.0#, 0.0#, 0.0#)
2185     q = p
2186     p(0) = p(0) - 0.01#
2187     p(1) = p(1) - 0.015#
2188     q(0) = q(0) + 0.01#
2189     q(1) = q(1) + 0.015#
2190     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2191     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2193     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2194     EndEntity
2195     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2196     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2197     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2199     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2201     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2203     Set feature = doc.FeatureByPositionReverse(0)
2204     Remember "0", feature
2205     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2206     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2208     doc.ClearSelection2 True
2209     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2211     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2213     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2214     Remember "1", feature
2215     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
2216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2218     doc.ClearSelection2 True
2219     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2221     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
2222     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2223     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2231     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2232     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2234     doc.ClearSelection2 True
2235     StartSketch "XY", Nothing, 0.0#
2236     p = LocalPoint(0.0#, 0.0#, 0.0#)
2237     q = p
2238     p(0) = p(0) - 0.01#
2239     p(1) = p(1) - 0.015#
2240     q(0) = q(0) + 0.01#
2241     q(1) = q(1) + 0.015#
2242     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2243     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2245     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2246     EndEntity
2247     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2248     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2249     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2253     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2255     Set feature = doc.FeatureByPositionReverse(0)
2256     Remember "0", feature
2257     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2260     doc.ClearSelection2 True
2261     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2263     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2265     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2266     Remember "1", feature
2267     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
2268     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2270     doc.ClearSelection2 True
2271     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
2272     If swMajor >= 34 Then
2273         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2275         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2278         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
2280     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2281     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2289     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2290     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2292     doc.ClearSelection2 True
2293     StartSketch "XY", Nothing, 0.0#
2294     p = LocalPoint(0.0#, 0.0#, 0.0#)
2295     q = p
2296     p(0) = p(0) - 0.01#
2297     p(1) = p(1) - 0.015#
2298     q(0) = q(0) + 0.01#
2299     q(1) = q(1) + 0.015#
2300     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2301     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2303     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2304     EndEntity
2305     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2306     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2307     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2309     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2311     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2313     Set feature = doc.FeatureByPositionReverse(0)
2314     Remember "0", feature
2315     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2316     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2318     doc.ClearSelection2 True
2319     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2321     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2323     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2324     Remember "1", feature
2325     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
2326     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2328     doc.ClearSelection2 True
2329     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
2330     If swMajor >= 34 Then
2331         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2333         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2336         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
2338     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2339     Remember "2", feature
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
2355     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2356     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2358     doc.ClearSelection2 True
2359     StartSketch "XY", Nothing, 0.0#
2360     p = LocalPoint(0.0#, 0.0#, 0.0#)
2361     q = p
2362     p(0) = p(0) - 0.01#
2363     p(1) = p(1) - 0.015#
2364     q(0) = q(0) + 0.01#
2365     q(1) = q(1) + 0.015#
2366     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2367     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2369     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2370     EndEntity
2371     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2372     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2373     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2375     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2377     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2379     Set feature = doc.FeatureByPositionReverse(0)
2380     Remember "0", feature
2381     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2382     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2384     doc.ClearSelection2 True
2385     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2387     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2389     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2390     Remember "1", feature
2391     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
2392     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2394     doc.ClearSelection2 True
2395     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
2397     doc.InsertFeatureShell 0.0015#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2399     Set feature = doc.FeatureByPositionReverse(0)
2400     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2402     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
2403     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2411     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2414     doc.ClearSelection2 True
2415     StartSketch "XY", Nothing, 0.0#
2416     p = LocalPoint(0.0#, 0.0#, 0.0#)
2417     q = p
2418     p(0) = p(0) - 0.01#
2419     p(1) = p(1) - 0.015#
2420     q(0) = q(0) + 0.01#
2421     q(1) = q(1) + 0.015#
2422     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2423     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2425     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2426     EndEntity
2427     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2428     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2429     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2431     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2433     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2435     Set feature = doc.FeatureByPositionReverse(0)
2436     Remember "0", feature
2437     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2438     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2440     doc.ClearSelection2 True
2441     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2443     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2445     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2446     Remember "1", feature
2447     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
2448     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2450     doc.ClearSelection2 True
2451     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
2453     doc.InsertFeatureShell 0.002#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2455     Set feature = doc.FeatureByPositionReverse(0)
2456     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2458     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
2459     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
2470     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2471     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2473     doc.ClearSelection2 True
2474     StartSketch "XY", Nothing, 0.0#
2475     p = LocalPoint(0.0#, 0.0#, 0.0#)
2476     q = LocalPoint(0.06#, 0.04#, 0.0#)
2477     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2478     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2480     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2481     EndEntity
2482     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2483     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2484     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2486     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2488     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2490     Set feature = doc.FeatureByPositionReverse(0)
2491     Remember "0", feature
2492     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2495     doc.ClearSelection2 True
2496     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2498     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2500     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2501     Remember "1", feature
2502     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2503     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2505     doc.ClearSelection2 True
2506     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2507     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2509     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2510     Remember "hole", feature
2511     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
2512     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2514     doc.ClearSelection2 True
2515     Set axis1 = WorldAxis(1, 0, 0)
2516     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2518     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2520     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2522     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2523     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2525     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2527     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2528     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
2539     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2540     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2542     doc.ClearSelection2 True
2543     StartSketch "XY", Nothing, 0.0#
2544     p = LocalPoint(0.0#, 0.0#, 0.0#)
2545     q = LocalPoint(0.06#, 0.04#, 0.0#)
2546     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2547     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2549     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2550     EndEntity
2551     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2552     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2553     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2555     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2557     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2559     Set feature = doc.FeatureByPositionReverse(0)
2560     Remember "0", feature
2561     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2562     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2564     doc.ClearSelection2 True
2565     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2567     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2569     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2570     Remember "1", feature
2571     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2574     doc.ClearSelection2 True
2575     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2576     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2578     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2579     Remember "hole", feature
2580     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
2581     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2583     doc.ClearSelection2 True
2584     Set axis1 = WorldAxis(1, 0, 0)
2585     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2587     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2589     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2591     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2592     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2594     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2596     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2597     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
2606     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2607     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2609     doc.ClearSelection2 True
2610     StartSketch "XY", Nothing, 0.0#
2611     p = LocalPoint(0.0#, 0.0#, 0.0#)
2612     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
2613     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2615     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2616     EndEntity
2617     Require segment, "Sketch entity creation failed"
2618     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2622     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2624     Set feature = doc.FeatureByPositionReverse(0)
2625     Remember "0", feature
2626     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2629     doc.ClearSelection2 True
2630     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2632     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2634     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2635     Remember "1", feature
2636     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2639     doc.ClearSelection2 True
2640     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2641     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2643     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2644     Remember "hole", feature
2645     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
2646     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2648     doc.ClearSelection2 True
2649     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2651     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2653     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2654     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2656     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2658     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
2659     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
2668     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2669     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2671     doc.ClearSelection2 True
2672     StartSketch "XY", Nothing, 0.0#
2673     p = LocalPoint(0.0#, 0.0#, 0.0#)
2674     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
2675     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2677     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2678     EndEntity
2679     Require segment, "Sketch entity creation failed"
2680     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2682     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2684     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2686     Set feature = doc.FeatureByPositionReverse(0)
2687     Remember "0", feature
2688     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2691     doc.ClearSelection2 True
2692     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2694     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2696     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2697     Remember "1", feature
2698     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2701     doc.ClearSelection2 True
2702     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2703     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2705     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2706     Remember "hole", feature
2707     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
2708     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2710     doc.ClearSelection2 True
2711     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2713     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2715     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2716     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2718     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2720     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
2721     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2729     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2730     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2732     doc.ClearSelection2 True
2733     StartSketch "XY", Nothing, 0.0#
2734     p = LocalPoint(0.0#, 0.0#, 0.0#)
2735     q = p
2736     p(0) = p(0) - 0.01#
2737     p(1) = p(1) - 0.015#
2738     q(0) = q(0) + 0.01#
2739     q(1) = q(1) + 0.015#
2740     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2741     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2743     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2744     EndEntity
2745     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2746     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2747     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2749     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2751     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2753     Set feature = doc.FeatureByPositionReverse(0)
2754     Remember "0", feature
2755     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2756     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2758     doc.ClearSelection2 True
2759     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2761     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2763     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2764     Remember "1", feature
2765     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
2766     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2768     doc.ClearSelection2 True
2769     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2770     p = LocalPoint(0.0#, 0.015#, 0.005#)
2771     q = p
2772     p(0) = p(0) - 0.0025#
2773     p(1) = p(1) - 0.0025#
2774     q(0) = q(0) + 0.0025#
2775     q(1) = q(1) + 0.0025#
2776     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2777     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2779     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2780     EndEntity
2781     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2782     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2783     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2785     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2787     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2789     Set feature = doc.FeatureByPositionReverse(0)
2790     Remember "boss_profile", feature
2791     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
2792     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2794     doc.ClearSelection2 True
2795     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2797     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2799     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2800     Remember "boss", feature
2801     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
2802     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2804     doc.ClearSelection2 True
2805     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2809     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2810     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2812     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2814     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2815     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2823     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2824     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2826     doc.ClearSelection2 True
2827     StartSketch "XY", Nothing, 0.0#
2828     p = LocalPoint(0.0#, 0.0#, 0.0#)
2829     q = p
2830     p(0) = p(0) - 0.01#
2831     p(1) = p(1) - 0.015#
2832     q(0) = q(0) + 0.01#
2833     q(1) = q(1) + 0.015#
2834     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2835     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2837     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2838     EndEntity
2839     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2840     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2841     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2843     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2845     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2847     Set feature = doc.FeatureByPositionReverse(0)
2848     Remember "0", feature
2849     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2850     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2852     doc.ClearSelection2 True
2853     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2855     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2857     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2858     Remember "1", feature
2859     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
2860     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2862     doc.ClearSelection2 True
2863     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2864     p = LocalPoint(0.0#, 0.015#, 0.005#)
2865     q = p
2866     p(0) = p(0) - 0.003#
2867     p(1) = p(1) - 0.0025#
2868     q(0) = q(0) + 0.003#
2869     q(1) = q(1) + 0.0025#
2870     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2871     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2873     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2874     EndEntity
2875     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2876     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2877     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2879     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2881     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2883     Set feature = doc.FeatureByPositionReverse(0)
2884     Remember "boss_profile", feature
2885     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
2886     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2888     doc.ClearSelection2 True
2889     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2891     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2893     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2894     Remember "boss", feature
2895     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
2896     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2898     doc.ClearSelection2 True
2899     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2903     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2904     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2906     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2908     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2909     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
2918     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
2919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2921     doc.ClearSelection2 True
2922     StartSketch "XY", Nothing, 0.0#
2923     p = LocalPoint(0.0#, 0.0#, 0.0#)
2924     q = LocalPoint(0.03#, 0.0#, 0.0#)
2925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2926     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2928     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2929     EndEntity
2930     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2932     segment.ConstructionGeometry = False
2933     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2934     p = LocalPoint(0.03#, 0.0#, 0.0#)
2935     q = LocalPoint(0.04#, 0.01#, 0.0#)
2936     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
2937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
2938     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
2940     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2941     EndEntity
2942     Require segment, "Sketch entity creation failed"
2943     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2944     p = LocalPoint(0.04#, 0.01#, 0.0#)
2945     q = LocalPoint(0.04#, 0.03#, 0.0#)
2946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2947     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2949     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2950     EndEntity
2951     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2953     segment.ConstructionGeometry = False
2954     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2956     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2958     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2960     Set feature = doc.FeatureByPositionReverse(0)
2961     Remember "path", feature
2962     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
2963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2965     doc.ClearSelection2 True
2966     StartSketch "YZ", Nothing, 0.0#
2967     p = LocalPoint(0.0#, 0.0#, 0.0#)
2968     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
2969     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2971     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
2972     EndEntity
2973     Require segment, "Sketch entity creation failed"
2974     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2976     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2978     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2980     Set feature = doc.FeatureByPositionReverse(0)
2981     Remember "profile", feature
2982     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
2983     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2985     doc.ClearSelection2 True
2986     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2988     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2989     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2991     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2993     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2994     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
3003     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
3004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3006     doc.ClearSelection2 True
3007     StartSketch "XY", Nothing, 0.0#
3008     p = LocalPoint(0.0#, 0.0#, 0.0#)
3009     q = LocalPoint(0.03#, 0.0#, 0.0#)
3010     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3011     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3013     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3014     EndEntity
3015     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3017     segment.ConstructionGeometry = False
3018     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3019     p = LocalPoint(0.03#, 0.0#, 0.0#)
3020     q = LocalPoint(0.04#, 0.01#, 0.0#)
3021     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
3022     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
3023     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
3025     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
3026     EndEntity
3027     Require segment, "Sketch entity creation failed"
3028     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
3029     p = LocalPoint(0.04#, 0.01#, 0.0#)
3030     q = LocalPoint(0.04#, 0.03#, 0.0#)
3031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3032     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3034     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3035     EndEntity
3036     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3038     segment.ConstructionGeometry = False
3039     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3041     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3043     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3045     Set feature = doc.FeatureByPositionReverse(0)
3046     Remember "path", feature
3047     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3048     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3050     doc.ClearSelection2 True
3051     StartSketch "YZ", Nothing, 0.0#
3052     p = LocalPoint(0.0#, 0.0#, 0.0#)
3053     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
3054     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3056     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
3057     EndEntity
3058     Require segment, "Sketch entity creation failed"
3059     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3061     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3063     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3065     Set feature = doc.FeatureByPositionReverse(0)
3066     Remember "profile", feature
3067     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3068     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3070     doc.ClearSelection2 True
3071     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3073     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3074     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3076     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3078     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3079     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3088     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
3089     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3091     doc.ClearSelection2 True
3092     StartSketch "XY", Nothing, 0.0#
3093     p = LocalPoint(0.0#, 0.0#, 0.0#)
3094     q = p
3095     p(0) = p(0) - 0.01#
3096     p(1) = p(1) - 0.01#
3097     q(0) = q(0) + 0.01#
3098     q(1) = q(1) + 0.01#
3099     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3100     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3102     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3103     EndEntity
3104     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3105     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3106     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3110     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3112     Set feature = doc.FeatureByPositionReverse(0)
3113     Remember "bottom", feature
3114     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
3115     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3117     doc.ClearSelection2 True
3118     StartSketch "XY", Nothing, 0.03#
3119     p = LocalPoint(0.0#, 0.0#, 0.03#)
3120     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3121     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3123     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3124     EndEntity
3125     Require segment, "Sketch entity creation failed"
3126     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3128     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3130     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3132     Set feature = doc.FeatureByPositionReverse(0)
3133     Remember "top", feature
3134     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
3135     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3137     doc.ClearSelection2 True
3138     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3140     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
3141     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3143     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
3145     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
3146     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3155     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
3156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3158     doc.ClearSelection2 True
3159     StartSketch "XY", Nothing, 0.0#
3160     p = LocalPoint(0.0#, 0.0#, 0.0#)
3161     q = p
3162     p(0) = p(0) - 0.01#
3163     p(1) = p(1) - 0.01#
3164     q(0) = q(0) + 0.01#
3165     q(1) = q(1) + 0.01#
3166     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3167     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3169     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3170     EndEntity
3171     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3172     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3173     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3175     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3177     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3179     Set feature = doc.FeatureByPositionReverse(0)
3180     Remember "bottom", feature
3181     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
3182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3184     doc.ClearSelection2 True
3185     StartSketch "XY", Nothing, 0.04#
3186     p = LocalPoint(0.0#, 0.0#, 0.04#)
3187     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3188     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3190     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3191     EndEntity
3192     Require segment, "Sketch entity creation failed"
3193     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3195     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3197     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3199     Set feature = doc.FeatureByPositionReverse(0)
3200     Remember "top", feature
3201     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
3202     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3204     doc.ClearSelection2 True
3205     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3207     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
3208     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3210     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
3212     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
3213     Remember "2", feature
End Sub

Private Sub Build29()

End Sub

Private Sub Build30()

End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3228     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
3229     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3231     doc.ClearSelection2 True
3232     StartSketch "XY", Nothing, 0.015#
3233     p = LocalPoint(0.0#, 0.0#, 0.015#)
3234     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3235     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3237     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3238     EndEntity
3239     Require segment, "Sketch entity creation failed"
3240     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3242     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3244     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3246     Set feature = doc.FeatureByPositionReverse(0)
3247     Remember "0", feature
3248     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3249     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3251     doc.ClearSelection2 True
3252     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3254     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3256     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3257     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3264     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
3265     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3267     doc.ClearSelection2 True
3268     StartSketch "XY", Nothing, 0.02#
3269     p = LocalPoint(0.0#, 0.0#, 0.02#)
3270     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3271     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3273     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3274     EndEntity
3275     Require segment, "Sketch entity creation failed"
3276     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3278     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3280     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3282     Set feature = doc.FeatureByPositionReverse(0)
3283     Remember "0", feature
3284     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3285     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3287     doc.ClearSelection2 True
3288     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3290     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3292     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3293     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
3301     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
3302     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3304     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3306     doc.SketchManager.Insert3DSketch True
3307     p = Array(0.0#, 0.0#, 0.0#)
3308     q = Array(0.02#, 0.0#, 0.0#)
3309     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3310     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3312     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3313     EndEntity
3314     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3316     segment.ConstructionGeometry = False
3317     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3318     p = Array(0.02#, 0.0#, 0.0#)
3319     q = Array(0.02#, 0.02#, 0.01#)
3320     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3321     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3323     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3324     EndEntity
3325     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3327     segment.ConstructionGeometry = False
3328     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3330     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3332     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3334     Set feature = doc.FeatureByPositionReverse(0)
3335     Remember "path", feature
3336     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3337     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3339     doc.ClearSelection2 True
3340     StartSketch "YZ", Nothing, 0.0#
3341     p = LocalPoint(0.0#, 0.0#, 0.0#)
3342     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
3343     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3345     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
3346     EndEntity
3347     Require segment, "Sketch entity creation failed"
3348     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3350     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3352     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3354     Set feature = doc.FeatureByPositionReverse(0)
3355     Remember "profile", feature
3356     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3359     doc.ClearSelection2 True
3360     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3362     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3363     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3365     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3367     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3368     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
3376     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
3377     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3379     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3381     doc.SketchManager.Insert3DSketch True
3382     p = Array(0.0#, 0.0#, 0.0#)
3383     q = Array(0.02#, 0.0#, 0.0#)
3384     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3385     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3387     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3388     EndEntity
3389     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3391     segment.ConstructionGeometry = False
3392     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3393     p = Array(0.02#, 0.0#, 0.0#)
3394     q = Array(0.02#, 0.02#, 0.015#)
3395     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3396     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3398     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3399     EndEntity
3400     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3402     segment.ConstructionGeometry = False
3403     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3405     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3407     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3409     Set feature = doc.FeatureByPositionReverse(0)
3410     Remember "path", feature
3411     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3414     doc.ClearSelection2 True
3415     StartSketch "YZ", Nothing, 0.0#
3416     p = LocalPoint(0.0#, 0.0#, 0.0#)
3417     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
3418     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3420     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
3421     EndEntity
3422     Require segment, "Sketch entity creation failed"
3423     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3425     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3427     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3429     Set feature = doc.FeatureByPositionReverse(0)
3430     Remember "profile", feature
3431     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3432     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3434     doc.ClearSelection2 True
3435     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3437     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3438     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3440     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3442     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3443     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3452     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3455     doc.ClearSelection2 True
3456     StartSketch "XY", Nothing, 0.0#
3457     p = LocalPoint(0.0#, 0.0#, 0.0#)
3458     q = p
3459     p(0) = p(0) - 0.01#
3460     p(1) = p(1) - 0.015#
3461     q(0) = q(0) + 0.01#
3462     q(1) = q(1) + 0.015#
3463     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3464     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3466     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3467     EndEntity
3468     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3469     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3470     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3472     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3474     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3476     Set feature = doc.FeatureByPositionReverse(0)
3477     Remember "0", feature
3478     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3479     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3481     doc.ClearSelection2 True
3482     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3484     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3486     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3487     Remember "1", feature
3488     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
3489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3491     doc.ClearSelection2 True
3492     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3494     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3496     doc.GraphicsRedraw2
3497     Set feature = lastFeature
3498     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3507     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3508     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3510     doc.ClearSelection2 True
3511     StartSketch "XY", Nothing, 0.0#
3512     p = LocalPoint(0.0#, 0.0#, 0.0#)
3513     q = p
3514     p(0) = p(0) - 0.01#
3515     p(1) = p(1) - 0.015#
3516     q(0) = q(0) + 0.01#
3517     q(1) = q(1) + 0.015#
3518     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3519     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3521     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3522     EndEntity
3523     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3524     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3525     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3527     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3529     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3531     Set feature = doc.FeatureByPositionReverse(0)
3532     Remember "0", feature
3533     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3536     doc.ClearSelection2 True
3537     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3539     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3541     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3542     Remember "1", feature
3543     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
3544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3546     doc.ClearSelection2 True
3547     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3549     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3551     doc.GraphicsRedraw2
3552     Set feature = lastFeature
3553     Remember "2", feature
3554     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
3555     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3557     doc.ClearSelection2 True
3558     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3560     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3562     doc.GraphicsRedraw2
3563     Set feature = lastFeature
3564     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3571     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3572     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3574     doc.ClearSelection2 True
3575     StartSketch "XY", Nothing, 0.0#
3576     p = LocalPoint(0.0#, 0.0#, 0.0#)
3577     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
3578     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3580     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
3581     EndEntity
3582     Require segment, "Sketch entity creation failed"
3583     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3585     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3587     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3589     Set feature = doc.FeatureByPositionReverse(0)
3590     Remember "0", feature
3591     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3594     doc.ClearSelection2 True
3595     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3597     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3599     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3600     Remember "1", feature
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
3750     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3751     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3753     doc.ClearSelection2 True
3754     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3755     Set feature = InsertComponent("P01a", "block", transform, True)
3756     Remember "0", feature
3757     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3760     doc.ClearSelection2 True
3761     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3762     Set feature = InsertComponent("P02a", "ring", transform, False)
3763     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
3769     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3770     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3772     doc.ClearSelection2 True
3773     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3774     Set feature = InsertComponent("P01a", "block", transform, True)
3775     Remember "0", feature
3776     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3777     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3779     doc.ClearSelection2 True
3780     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3781     Set feature = InsertComponent("P02a", "ring", transform, False)
3782     Remember "1", feature
3783     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
3784     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3786     doc.ClearSelection2 True
3787     Set feature = components("block")
3788     Ground feature, False
3789     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
3795     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3798     doc.ClearSelection2 True
3799     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3800     Set feature = InsertComponent("P01a", "block", transform, True)
3801     Remember "0", feature
3802     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3805     doc.ClearSelection2 True
3806     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3807     Set feature = InsertComponent("P02a", "ring", transform, False)
3808     Remember "1", feature
3809     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
3810     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3812     doc.ClearSelection2 True
3813     Set feature = components("ring")
3814     Ground feature, True
3815     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
3821     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3822     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3824     doc.ClearSelection2 True
3825     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3826     Set feature = InsertComponent("P01a", "block", transform, True)
3827     Remember "0", feature
3828     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3829     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3831     doc.ClearSelection2 True
3832     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3833     Set feature = InsertComponent("P02a", "ring", transform, False)
3834     Remember "1", feature
3835     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
3836     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3838     doc.ClearSelection2 True
3839     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
3841     feature.Visible = 0
3842     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
3848     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3849     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3851     doc.ClearSelection2 True
3852     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3853     Set feature = InsertComponent("P01a", "block", transform, True)
3854     Remember "0", feature
3855     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3858     doc.ClearSelection2 True
3859     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3860     Set feature = InsertComponent("P02a", "ring", transform, False)
3861     Remember "1", feature
3862     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
3863     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3865     doc.ClearSelection2 True
3866     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
3868     If feature.SetSuppression2(0) <> 0 Then Err.Raise 5, , "Component suppression failed"
3869     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
3875     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3878     doc.ClearSelection2 True
3879     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3880     Set feature = InsertComponent("P01a", "block", transform, True)
3881     Remember "0", feature
3882     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3885     doc.ClearSelection2 True
3886     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3887     Set feature = InsertComponent("P02a", "ring", transform, False)
3888     Remember "1", feature
3889     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3892     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3894     doc.ClearSelection2 True
3895     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3896     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3897     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3898     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
3904     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3905     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3907     doc.ClearSelection2 True
3908     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3909     Set feature = InsertComponent("P01a", "block", transform, True)
3910     Remember "0", feature
3911     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3912     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3914     doc.ClearSelection2 True
3915     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3916     Set feature = InsertComponent("P02a", "ring", transform, False)
3917     Remember "1", feature
3918     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3919     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3921     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3923     doc.ClearSelection2 True
3924     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3925     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3926     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3927     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
3933     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3934     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3936     doc.ClearSelection2 True
3937     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3938     Set feature = InsertComponent("P01a", "block", transform, True)
3939     Remember "0", feature
3940     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3943     doc.ClearSelection2 True
3944     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3945     Set feature = InsertComponent("P02a", "ring", transform, False)
3946     Remember "1", feature
3947     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3948     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3950     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3952     doc.ClearSelection2 True
3953     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3954     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3955     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3956     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
3962     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3963     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3965     doc.ClearSelection2 True
3966     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3967     Set feature = InsertComponent("P01a", "block", transform, True)
3968     Remember "0", feature
3969     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3972     doc.ClearSelection2 True
3973     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3974     Set feature = InsertComponent("P02a", "ring", transform, False)
3975     Remember "1", feature
3976     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3977     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3979     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3981     doc.ClearSelection2 True
3982     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3983     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3984     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3985     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
3991     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3994     doc.ClearSelection2 True
3995     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3996     Set feature = InsertComponent("P01a", "block", transform, True)
3997     Remember "0", feature
3998     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4001     doc.ClearSelection2 True
4002     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4003     Set feature = InsertComponent("P02a", "ring", transform, False)
4004     Remember "1", feature
4005     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4008     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
4010     doc.ClearSelection2 True
4011     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
4012     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
4013     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
4014     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
4020     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4023     doc.ClearSelection2 True
4024     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4025     Set feature = InsertComponent("P01a", "block", transform, True)
4026     Remember "0", feature
4027     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4030     doc.ClearSelection2 True
4031     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4032     Set feature = InsertComponent("P02a", "ring", transform, False)
4033     Remember "1", feature
4034     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4035     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4037     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
4039     doc.ClearSelection2 True
4040     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
4041     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
4042     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
4043     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
4049     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4050     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4052     doc.ClearSelection2 True
4053     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4054     Set feature = InsertComponent("P03a", "P03a", transform, True)
4055     Remember "0", feature
4056     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4059     doc.ClearSelection2 True
4060     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4061     Set feature = InsertComponent("P16a", "P16a", transform, False)
4062     Remember "1", feature
4063     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4066     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
4068     doc.ClearSelection2 True
4069     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
4070     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
4071     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4073     doc.ClearSelection2 True
4074     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
4075     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
4076     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
4077     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
4083     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4084     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4086     doc.ClearSelection2 True
4087     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4088     Set feature = InsertComponent("P03a", "P03a", transform, True)
4089     Remember "0", feature
4090     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4093     doc.ClearSelection2 True
4094     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4095     Set feature = InsertComponent("P16a", "P16a", transform, False)
4096     Remember "1", feature
4097     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4100     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
4102     doc.ClearSelection2 True
4103     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
4104     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
4105     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4107     doc.ClearSelection2 True
4108     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
4109     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
4110     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
4111     Remember "2", feature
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
4128     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4129     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4131     doc.ClearSelection2 True
4132     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4133     Set feature = InsertComponent("P01a", "block", transform, True)
4134     Remember "0", feature
4135     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4136     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4138     doc.ClearSelection2 True
4139     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4140     Set feature = InsertComponent("P02a", "ring", transform, False)
4141     Remember "1", feature
4142     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
4143     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4145     doc.ClearSelection2 True
4146     Set axis1 = WorldAxis(1, 0, 0)
4147     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4149     doc.ClearSelection2 True
4150     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4152     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4154     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4156     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4158     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4160     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4162     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
4163     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
4172     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4175     doc.ClearSelection2 True
4176     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4177     Set feature = InsertComponent("P01a", "block", transform, True)
4178     Remember "0", feature
4179     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4180     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4182     doc.ClearSelection2 True
4183     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4184     Set feature = InsertComponent("P02a", "ring", transform, False)
4185     Remember "1", feature
4186     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
4187     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4189     doc.ClearSelection2 True
4190     Set axis1 = WorldAxis(1, 0, 0)
4191     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4193     doc.ClearSelection2 True
4194     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4196     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4198     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4200     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4202     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4204     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4206     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
4207     Remember "2", feature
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
4230     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4233     doc.ClearSelection2 True
4234     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4235     Set feature = InsertComponent("P01a", "block", transform, True)
4236     Remember "0", feature
4237     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4240     doc.ClearSelection2 True
4241     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4242     Set feature = InsertComponent("P02a", "ring", transform, False)
4243     Remember "1", feature
4244     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
4245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4247     doc.ClearSelection2 True
4248     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4250     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4252     doc.GraphicsRedraw2
4253     Set feature = lastFeature
4254     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
4261     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4262     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4264     doc.ClearSelection2 True
4265     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4266     Set feature = InsertComponent("P01a", "block", transform, True)
4267     Remember "0", feature
4268     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4269     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4271     doc.ClearSelection2 True
4272     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4273     Set feature = InsertComponent("P02a", "ring", transform, False)
4274     Remember "1", feature
4275     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
4276     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4278     doc.ClearSelection2 True
4279     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4281     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4283     doc.GraphicsRedraw2
4284     Set feature = lastFeature
4285     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4294     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4297     doc.ClearSelection2 True
4298     StartSketch "XZ", Nothing, 0.0#
4299     p = LocalPoint(0.0#, 0.0#, 0.0#)
4300     q = LocalPoint(0.04#, 0.0#, 0.0#)
4301     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4302     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4304     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4305     EndEntity
4306     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4308     segment.ConstructionGeometry = False
4309     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4310     p = LocalPoint(0.04#, 0.0#, 0.0#)
4311     q = LocalPoint(0.04#, 0.0#, 0.005#)
4312     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4313     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4315     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4316     EndEntity
4317     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4319     segment.ConstructionGeometry = False
4320     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4321     p = LocalPoint(0.04#, 0.0#, 0.005#)
4322     q = LocalPoint(0.005#, 0.0#, 0.005#)
4323     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4324     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4326     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4327     EndEntity
4328     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4330     segment.ConstructionGeometry = False
4331     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4332     p = LocalPoint(0.005#, 0.0#, 0.005#)
4333     q = LocalPoint(0.005#, 0.0#, 0.03#)
4334     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4335     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4337     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4338     EndEntity
4339     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4341     segment.ConstructionGeometry = False
4342     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4343     p = LocalPoint(0.005#, 0.0#, 0.03#)
4344     q = LocalPoint(0.0#, 0.0#, 0.03#)
4345     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4346     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4348     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4349     EndEntity
4350     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4352     segment.ConstructionGeometry = False
4353     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4354     p = LocalPoint(0.0#, 0.0#, 0.03#)
4355     q = LocalPoint(0.0#, 0.0#, 0.0#)
4356     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4357     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4359     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4360     EndEntity
4361     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4363     segment.ConstructionGeometry = False
4364     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4366     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4368     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
4370     Set feature = doc.FeatureByPositionReverse(0)
4371     Remember "0", feature
4372     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4373     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4375     doc.ClearSelection2 True
4376     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4378     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4380     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4381     Remember "1", feature
4382     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4383     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4385     doc.ClearSelection2 True
4386     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
4387     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4389     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4390     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
