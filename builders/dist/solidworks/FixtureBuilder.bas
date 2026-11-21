Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.21.2 (SW 2026 compatibility).
Private Const BUILDER_VERSION As String = "2026.11.21.2"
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

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
51     On Error GoTo Fatal
52     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
54     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
56     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
57     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
59     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
61     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
62     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
64     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
66     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
67     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
69     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
71     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
72     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
74     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
76     revision = app.RevisionNumber()
77     pieces = Split(revision, ".")
78     swMajor = CLng(pieces(0))
79     version = CStr(CLng(pieces(0)) + 1992)
80     build = "0"
81     If UBound(pieces) > 0 Then
82         build = pieces(1)
83         For i = 2 To UBound(pieces)
84             build = build & "-" & pieces(i)
        Next i
    End If
87     target = OUTPUT_FOLDER
88     Set fs = CreateObject("Scripting.FileSystemObject")
89     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
92         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
94         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
96     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
98     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
101     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
103     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
105     oldStep = app.GetUserPreferenceIntegerValue(78)
106     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
108     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
109     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
111     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
112     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
113     For i = 0 To 99 - 1
114         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
116     Set shellApp = CreateObject("WScript.Shell")
117     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
121     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
122     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
123     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
126     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
127     On Error Resume Next
128     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
129     Resume Cleanup
Cleanup:
131     On Error Resume Next
132     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
134     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
135     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
136     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
138     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
139     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
140     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
142     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
143     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
144     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
146     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
147     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
148     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
150     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
151     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
152     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
162     On Error GoTo Failed
163     Set doc = Nothing
164     Set loadedDocs = Nothing
165     started = Timer
166     identity = DesignId(index)
167     currentIdentity = identity
168     Set mitigations = CreateObject("Scripting.Dictionary")
169     Set primaryFailures = CreateObject("Scripting.Dictionary")
170     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
171     apiInputs = "": callInputs = ""
172     stepLabel = identity & ": preflight"
173     status = "failed"
174     files = "[]"
175     currentFolder = folder
176     message = Unsupported(index)
177     If Len(message) = 0 Then message = MissingDependency(index, folder)
178     If major < 26 Then message = "needs SolidWorks 2018+"
179     If Len(message) > 0 Then
180         status = "not_scripted"
181         GoTo Finished
    End If
183     Set refs = CreateObject("Scripting.Dictionary")
184     Set components = CreateObject("Scripting.Dictionary")
185     Set loadedDocs = New Collection
186     Set lastFeature = Nothing
187     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
189     Set doc = app.NewDocument(template, 0, 0#, 0#)
190     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
192     oldFeatureErrors = doc.ShowFeatureErrorDialog
193     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
195     doc.ShowFeatureErrorDialog = False
196     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
198     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
199     Set fs = CreateObject("Scripting.FileSystemObject")
200     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
201     stepFile = identity & ".step"
202     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
204     SaveFile fs.BuildPath(folder, native)
205     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
207     SaveFile fs.BuildPath(folder, stepFile)
208     status = "ok"
209     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
210     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
213     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
214     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
215     status = "failed"
216     files = "[]"
217     Resume Finished
Finished:
219     On Error GoTo ReportFailed
220     priorRows = resultRows
221     If Len(priorRows) > 0 Then priorRows = priorRows & ","
222     GoSub PersistRow
223     On Error GoTo CleanupFailed
224     EndEntity
225     If status <> "ok" Then
226         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
228         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
230         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
232         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
234     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
236         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
238         app.CloseDoc doc.GetTitle()
    End If
240     Set doc = Nothing
241     If Not loadedDocs Is Nothing Then
242         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
244             app.CloseDoc CStr(title)
        Next title
    End If
247     Set loadedDocs = Nothing
248     On Error GoTo ReportFailed
249     GoSub PersistRow
250     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
251     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
254     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
255     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
256     status = "failed"
257     files = "[]"
258     GoSub PersistRow
259     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
262     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
264     elapsed = Timer - started
265     If elapsed < 0 Then elapsed = elapsed + 86400#
266     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
270     resultRows = priorRows & resultRow
271     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
272     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
278     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
279     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
284     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
286     TryTopologySelect = topology.Select4(appendSelection, data)
287     Exit Function
Failed:
289     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False)
293     If swMajor < 34 Then Exit Sub
294     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
295     mitigations(itemName) = mitigations(itemName) + 1
296     If primaryFailed Then
297         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
298         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
299         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
305     For Each itemName In mitigations.Keys
306         If Len(entries) > 0 Then entries = entries & " "
307         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
308         If primaryFailures.Exists(itemName) Then
309             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
312     If Len(entries) = 0 Then entries = "none"
313     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
318     For Each itemName In mitigations.Keys
319         If Len(entries) > 0 Then entries = entries & ","
320         counts = "{""count"":" & CStr(mitigations(itemName))
321         If primaryFailures.Exists(itemName) Then
322             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
324         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
326     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
331     channel = FreeFile
332     Open folder & "\FixtureBuilder.log" For Append As #channel
333     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
336     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
341     Set fs = CreateObject("Scripting.FileSystemObject")
342     If Len(tried) > 0 Then tried = tried & "; "
343     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
345     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
352     Set fs = CreateObject("Scripting.FileSystemObject")
353     Select Case kind
        Case "part"
355             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
357             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
359             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
361     If Len(override) > 0 Then
362         candidate = TryTemplate(override, tried)
363         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
366     defaultTemplate = app.GetUserPreferenceStringValue(preference)
367     If Len(defaultTemplate) > 0 Then
368         candidate = TryTemplate(defaultTemplate, tried)
369         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
372     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
374     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
376     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
378     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
380     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
382     extension = fs.GetExtensionName(filename)
383     For Each folder In Split(folders, ";")
384         folder = Trim$(CStr(folder))
385         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
387             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
388             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
390             match = fs.BuildPath(folder, "*." & extension)
391             If Len(tried) > 0 Then tried = tried & "; "
392             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
394             If fs.FolderExists(folder) Then
395                 match = Dir$(match)
396                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
398                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
399                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
400                     match = Dir$()
                Loop
            End If
        End If
    Next folder
405     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
409     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
415     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
416     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
422     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
424     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
426     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
428     Set manager = doc.Extension.CustomPropertyManager("")
429     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
431         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
433         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
436     configs = doc.GetConfigurationNames()
437     If Not IsEmpty(configs) Then
438         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
440             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
441             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
443                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
445                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
453     text = Replace(text, "\", "\\")
454     text = Replace(text, Chr$(34), "\" & Chr$(34))
455     text = Replace(text, vbCr, "\r")
456     text = Replace(text, vbLf, "\n")
457     text = Replace(text, vbTab, "\t")
458     For code = 0 To 31
459         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
461     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
466     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
467     Set regex = CreateObject("VBScript.RegExp")
468     regex.Global = True
469     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
470     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
475     Set stream = CreateObject("ADODB.Stream")
476     stream.Type = 2
477     stream.Charset = "utf-8"
478     stream.Open
479     stream.WriteText text
480     stream.Position = 0
481     stream.Type = 1
482     stream.Position = 3
483     Set binaryStream = CreateObject("ADODB.Stream")
484     binaryStream.Type = 1
485     binaryStream.Open
486     stream.CopyTo binaryStream
487     binaryStream.SaveToFile path, 2
488     binaryStream.Close
489     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
493     If itemName = "last" Then
494         Set Ref = lastFeature
    Else
496         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
501     Require feature, "Feature API returned no feature"
502     Set lastFeature = feature
503     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
505     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
509     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
513     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean
519     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
521     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
523     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
525     If TypeOf entity Is SldWorks.SketchSegment Then
526         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
528         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
530         Set topology = entity
531         If swMajor >= 34 Then
532             selected = TryTopologySelect(topology, appendSelection, data)
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
535             selected = topology.Select4(appendSelection, data)
        End If
537         If Not selected Then
538             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
539             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
541             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
542             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
551     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
553     bodies = PartDocument(doc).GetBodies2(0, False)
554     If Not IsEmpty(bodies) Then
555         For Each body In bodies
556             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
558                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
561                 entities = body.GetEdges()
            End If
563             If Not IsEmpty(entities) Then
564                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
566                     closeFlag = entity.GetClosestPointOn(x, y, z)
567                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
568                     matches = False
569                     If distance <= 0.0000001 ^ 2 Then
570                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
572                             normal = entity.Normal
573                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
576                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
578                             tangent = curve.Evaluate2(closeFlag(3), 1)
579                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
580                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
583                     If matches Then
584                         count = count + 1
585                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
591     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
597     doc.ClearSelection2 True
598     If Not face Is Nothing Then
599         Pick face, False, 0
    Else
601         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
603         Set feature = doc.FirstFeature()
604         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
606             If feature.GetTypeName2() = "RefPlane" Then
607                 If count = wanted Then Exit Do
608                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
611             Set feature = feature.GetNextFeature()
        Loop
613         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
615         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
616         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
618             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
619             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
621             doc.ClearSelection2 True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
623             Set feature = doc.FeatureByPositionReverse(0)
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
625             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
629     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
631     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
636     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
638     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
639     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
640     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
642     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
644     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
645     Require active, "Assembly activation failed"
646     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
648     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
649     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
651     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
652     Set components(itemName) = component
653     Ground component, grounded
654     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
659     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
661     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
662     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
664         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
667         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
673     Set assemblyDoc = doc
674     On Error GoTo Failed
675     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
677     Set doc = component.GetModelDoc2()
678     Require doc, "Component model is not loaded"
679     Set entity = Geom(kind, x, y, z, nx, ny, nz)
680     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
682     Set ComponentGeom = component.GetCorrespondingEntity(entity)
683     Require ComponentGeom, "Component entity mapping failed"
684     Exit Function
Failed:
686     message = "(line " & CStr(Erl) & "): " & Err.Description
687     Set doc = assemblyDoc
688     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
694     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
695     If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
696     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
701     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
703     Set feature = doc.FirstFeature()
704     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
706         If feature.GetTypeName2() = "RefPlane" Then
707             If count = wanted Then Exit Do
708             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
711         Set feature = feature.GetNextFeature()
    Loop
713     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
715     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
717     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
718     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
720         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
721         Require feature, "Reference plane failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
723         Set feature = doc.FeatureByPositionReverse(0)
    End If
725     Require feature, "Reference plane failed"
726     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
732     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
734     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
736     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
737     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
739     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
741     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
743     doc.ClearSelection2 True
744     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
746     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
748     Set WorldAxis = doc.FeatureByPositionReverse(0)
749     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
755     Set vertex = edge.GetStartVertex()
756     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
758     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
760     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
761     For i = 0 To 1
762         Set vertex = vertices(i)
763         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
765         point = vertex.GetPoint()
766         If PointDistance(point, startPoint) <= 0.0000001 Then
767             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
769             radii(i) = endRadius
        Else
771             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
774     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
775     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
779     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
785     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
786     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
788     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
793     ReDim result(LBound(values) To UBound(values))
794     For i = LBound(values) To UBound(values)
795         result(i) = CDbl(values(i))
    Next i
797     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant
802     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
804     Set point = app.GetMathUtility().CreatePoint(coordinates)
805     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
807     Set point = point.MultiplyTransform(doc.SketchManager.ActiveSketch.ModelToSketchTransform)
808     Require point, "Math point transform failed"
809     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
812         values = point.ArrayData
813         RecordMitigation "arraydata-copy-always"
814         LocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
    Else
    stepLabel = currentIdentity & ": ArrayData"
817         LocalPoint = point.ArrayData
    End If
End Function

Private Sub BeginEntity()
822     If swMajor < 34 Then Exit Sub
823     oldAddToDB = doc.SketchManager.AddToDB
824     entityModeSaved = True
825     doc.SketchManager.AddToDB = True
826     RecordMitigation "addtodb-always"
827     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
831     If Not entityModeSaved Then Exit Sub
832     doc.SketchManager.AddToDB = oldAddToDB
833     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
839     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
841     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
843     Set display = doc.AddDimension2(x, y, z)
844     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
846     Set value = display.GetDimension2(0)
847     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
849     value.SystemValue = size
End Sub

Private Function DesignId(ByVal index As Long) As String
853     Select Case index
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
957     Select Case index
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
1061     Select Case index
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
1165     Select Case index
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
1269     Select Case index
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
1345             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1346             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
1348             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1349             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
1351             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1352             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
1354             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1355             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
1357             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1358             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
1360             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1361             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
1363             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1364             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
1366             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1367             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
1369             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1370             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
1372             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1373             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
1375             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1376             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
1378             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1379             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
1381             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
1382             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
1384             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1385             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
1387             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1388             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
1390             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1391             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
1393             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1394             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
1396             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1397             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
1399             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1400             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
1402             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1403             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
1405             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1406             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
1408             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1409             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
1411             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
1412             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1423     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1424     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1426     doc.ClearSelection2 True
1427     StartSketch "XY", Nothing, 0.0#
1428     p = LocalPoint(0.0#, 0.0#, 0.0#)
1429     q = p
1430     p(0) = p(0) - 0.01#
1431     p(1) = p(1) - 0.015#
1432     q(0) = q(0) + 0.01#
1433     q(1) = q(1) + 0.015#
1434     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1435     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1437     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1438     EndEntity
1439     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1440     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1441     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1443     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1445     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1447     Set feature = doc.FeatureByPositionReverse(0)
1448     Remember "0", feature
1449     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1450     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1452     doc.ClearSelection2 True
1453     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1455     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1457     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1458     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1466     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1467     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1469     doc.ClearSelection2 True
1470     StartSketch "XY", Nothing, 0.0#
1471     p = LocalPoint(0.0#, 0.0#, 0.0#)
1472     q = p
1473     p(0) = p(0) - 0.01#
1474     p(1) = p(1) - 0.015#
1475     q(0) = q(0) + 0.01#
1476     q(1) = q(1) + 0.015#
1477     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1478     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1480     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1481     EndEntity
1482     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1483     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1484     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1486     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1488     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1490     Set feature = doc.FeatureByPositionReverse(0)
1491     Remember "0", feature
1492     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1495     doc.ClearSelection2 True
1496     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1498     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1500     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1501     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
1510     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
1511     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1513     doc.ClearSelection2 True
1514     StartSketch "XZ", Nothing, 0.0#
1515     p = LocalPoint(0.02#, 0.0#, 0.0#)
1516     q = LocalPoint(0.03#, 0.0#, 0.04#)
1517     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1518     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1520     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1521     EndEntity
1522     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1523     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1524     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1526     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1528     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1530     Set feature = doc.FeatureByPositionReverse(0)
1531     Remember "0", feature
1532     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
1533     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1535     doc.ClearSelection2 True
1536     Set feature = Ref("last")
1537     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1539     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1541     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1543     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1545     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1546     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
1555     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
1556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1558     doc.ClearSelection2 True
1559     StartSketch "XZ", Nothing, 0.0#
1560     p = LocalPoint(0.02#, 0.0#, 0.0#)
1561     q = LocalPoint(0.03#, 0.0#, 0.04#)
1562     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1563     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1565     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1566     EndEntity
1567     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1568     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1569     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1571     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1573     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1575     Set feature = doc.FeatureByPositionReverse(0)
1576     Remember "0", feature
1577     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
1578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1580     doc.ClearSelection2 True
1581     Set feature = Ref("last")
1582     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
1584     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1586     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1588     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
1590     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
1591     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
1600     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1601     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1603     doc.ClearSelection2 True
1604     StartSketch "XY", Nothing, 0.0#
1605     p = LocalPoint(0.0#, 0.0#, 0.0#)
1606     q = p
1607     p(0) = p(0) - 0.01#
1608     p(1) = p(1) - 0.015#
1609     q(0) = q(0) + 0.01#
1610     q(1) = q(1) + 0.015#
1611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1612     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1614     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1615     EndEntity
1616     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1617     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1618     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1622     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1624     Set feature = doc.FeatureByPositionReverse(0)
1625     Remember "0", feature
1626     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1627     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1629     doc.ClearSelection2 True
1630     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1632     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1634     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1635     Remember "1", feature
1636     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
1637     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1639     doc.ClearSelection2 True
1640     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1641     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1643     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
1644     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
1653     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1656     doc.ClearSelection2 True
1657     StartSketch "XY", Nothing, 0.0#
1658     p = LocalPoint(0.0#, 0.0#, 0.0#)
1659     q = p
1660     p(0) = p(0) - 0.01#
1661     p(1) = p(1) - 0.015#
1662     q(0) = q(0) + 0.01#
1663     q(1) = q(1) + 0.015#
1664     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1665     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1667     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1668     EndEntity
1669     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1670     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1671     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1673     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1675     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1677     Set feature = doc.FeatureByPositionReverse(0)
1678     Remember "0", feature
1679     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1680     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1682     doc.ClearSelection2 True
1683     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1685     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1687     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1688     Remember "1", feature
1689     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
1690     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1692     doc.ClearSelection2 True
1693     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
1694     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
1696     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
1697     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1705     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1708     doc.ClearSelection2 True
1709     StartSketch "XY", Nothing, 0.0#
1710     p = LocalPoint(0.0#, 0.0#, 0.0#)
1711     q = p
1712     p(0) = p(0) - 0.01#
1713     p(1) = p(1) - 0.015#
1714     q(0) = q(0) + 0.01#
1715     q(1) = q(1) + 0.015#
1716     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1717     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1719     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1720     EndEntity
1721     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1722     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1723     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1725     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1727     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1729     Set feature = doc.FeatureByPositionReverse(0)
1730     Remember "0", feature
1731     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1732     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1734     doc.ClearSelection2 True
1735     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1737     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1739     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1740     Remember "1", feature
1741     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
1742     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1744     doc.ClearSelection2 True
1745     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1747     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1748     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1756     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1757     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1759     doc.ClearSelection2 True
1760     StartSketch "XY", Nothing, 0.0#
1761     p = LocalPoint(0.0#, 0.0#, 0.0#)
1762     q = p
1763     p(0) = p(0) - 0.01#
1764     p(1) = p(1) - 0.015#
1765     q(0) = q(0) + 0.01#
1766     q(1) = q(1) + 0.015#
1767     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1768     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1770     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1771     EndEntity
1772     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1773     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1774     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1778     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1780     Set feature = doc.FeatureByPositionReverse(0)
1781     Remember "0", feature
1782     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1783     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1785     doc.ClearSelection2 True
1786     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1788     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1790     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1791     Remember "1", feature
1792     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
1793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1795     doc.ClearSelection2 True
1796     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1798     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1799     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1807     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1808     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1810     doc.ClearSelection2 True
1811     StartSketch "XY", Nothing, 0.0#
1812     p = LocalPoint(0.0#, 0.0#, 0.0#)
1813     q = p
1814     p(0) = p(0) - 0.01#
1815     p(1) = p(1) - 0.015#
1816     q(0) = q(0) + 0.01#
1817     q(1) = q(1) + 0.015#
1818     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1819     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1821     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1822     EndEntity
1823     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1824     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1825     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1827     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1829     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1831     Set feature = doc.FeatureByPositionReverse(0)
1832     Remember "0", feature
1833     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1834     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1836     doc.ClearSelection2 True
1837     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1839     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1841     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1842     Remember "1", feature
1843     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
1844     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1846     doc.ClearSelection2 True
1847     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
1848     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1850     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
1851     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
1861     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1862     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1864     doc.ClearSelection2 True
1865     StartSketch "XY", Nothing, 0.0#
1866     p = LocalPoint(0.0#, 0.0#, 0.0#)
1867     q = p
1868     p(0) = p(0) - 0.01#
1869     p(1) = p(1) - 0.015#
1870     q(0) = q(0) + 0.01#
1871     q(1) = q(1) + 0.015#
1872     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1873     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1875     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1876     EndEntity
1877     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1878     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1879     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1881     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1883     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1885     Set feature = doc.FeatureByPositionReverse(0)
1886     Remember "0", feature
1887     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1890     doc.ClearSelection2 True
1891     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1893     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1895     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1896     Remember "1", feature
1897     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
1898     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1900     doc.ClearSelection2 True
1901     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1902     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
1903     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1905     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1906     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
1916     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1919     doc.ClearSelection2 True
1920     StartSketch "XY", Nothing, 0.0#
1921     p = LocalPoint(0.0#, 0.0#, 0.0#)
1922     q = p
1923     p(0) = p(0) - 0.01#
1924     p(1) = p(1) - 0.015#
1925     q(0) = q(0) + 0.01#
1926     q(1) = q(1) + 0.015#
1927     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1928     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1930     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1931     EndEntity
1932     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1933     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1934     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1936     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1938     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1940     Set feature = doc.FeatureByPositionReverse(0)
1941     Remember "0", feature
1942     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1943     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1945     doc.ClearSelection2 True
1946     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1948     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
1950     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
1951     Remember "1", feature
1952     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
1953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1955     doc.ClearSelection2 True
1956     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
1957     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
1958     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
1960     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
1961     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
1969     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
1970     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1972     doc.ClearSelection2 True
1973     StartSketch "XY", Nothing, 0.0#
1974     p = LocalPoint(0.0#, 0.0#, 0.0#)
1975     q = p
1976     p(0) = p(0) - 0.01#
1977     p(1) = p(1) - 0.015#
1978     q(0) = q(0) + 0.01#
1979     q(1) = q(1) + 0.015#
1980     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
1981     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
1983     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
1984     EndEntity
1985     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
1986     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
1987     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
1989     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1991     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1993     Set feature = doc.FeatureByPositionReverse(0)
1994     Remember "0", feature
1995     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
1996     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
1998     doc.ClearSelection2 True
1999     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2001     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2003     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2004     Remember "1", feature
2005     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
2006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2008     doc.ClearSelection2 True
2009     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2011     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
2012     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2020     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2021     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2023     doc.ClearSelection2 True
2024     StartSketch "XY", Nothing, 0.0#
2025     p = LocalPoint(0.0#, 0.0#, 0.0#)
2026     q = p
2027     p(0) = p(0) - 0.01#
2028     p(1) = p(1) - 0.015#
2029     q(0) = q(0) + 0.01#
2030     q(1) = q(1) + 0.015#
2031     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2032     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2034     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2035     EndEntity
2036     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2037     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2038     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2040     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2042     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2044     Set feature = doc.FeatureByPositionReverse(0)
2045     Remember "0", feature
2046     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2049     doc.ClearSelection2 True
2050     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2052     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2054     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2055     Remember "1", feature
2056     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
2057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2059     doc.ClearSelection2 True
2060     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2062     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
2063     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2071     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2072     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2074     doc.ClearSelection2 True
2075     StartSketch "XY", Nothing, 0.0#
2076     p = LocalPoint(0.0#, 0.0#, 0.0#)
2077     q = p
2078     p(0) = p(0) - 0.01#
2079     p(1) = p(1) - 0.015#
2080     q(0) = q(0) + 0.01#
2081     q(1) = q(1) + 0.015#
2082     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2083     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2085     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2086     EndEntity
2087     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2088     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2089     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2091     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2093     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2095     Set feature = doc.FeatureByPositionReverse(0)
2096     Remember "0", feature
2097     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2098     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2100     doc.ClearSelection2 True
2101     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2103     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2105     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2106     Remember "1", feature
2107     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
2108     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2110     doc.ClearSelection2 True
2111     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2113     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
2114     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2122     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2125     doc.ClearSelection2 True
2126     StartSketch "XY", Nothing, 0.0#
2127     p = LocalPoint(0.0#, 0.0#, 0.0#)
2128     q = p
2129     p(0) = p(0) - 0.01#
2130     p(1) = p(1) - 0.015#
2131     q(0) = q(0) + 0.01#
2132     q(1) = q(1) + 0.015#
2133     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2134     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2136     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2137     EndEntity
2138     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2139     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2140     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2142     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2144     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2146     Set feature = doc.FeatureByPositionReverse(0)
2147     Remember "0", feature
2148     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2149     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2151     doc.ClearSelection2 True
2152     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2154     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2156     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2157     Remember "1", feature
2158     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
2159     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2161     doc.ClearSelection2 True
2162     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
2164     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
2165     Remember "2", feature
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
2181     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2182     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2184     doc.ClearSelection2 True
2185     StartSketch "XY", Nothing, 0.0#
2186     p = LocalPoint(0.0#, 0.0#, 0.0#)
2187     q = p
2188     p(0) = p(0) - 0.01#
2189     p(1) = p(1) - 0.015#
2190     q(0) = q(0) + 0.01#
2191     q(1) = q(1) + 0.015#
2192     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2193     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2195     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2196     EndEntity
2197     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2198     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2199     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2201     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2203     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2205     Set feature = doc.FeatureByPositionReverse(0)
2206     Remember "0", feature
2207     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2208     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2210     doc.ClearSelection2 True
2211     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2213     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2215     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2216     Remember "1", feature
2217     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
2218     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2220     doc.ClearSelection2 True
2221     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
2223     doc.InsertFeatureShell 0.0015#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2225     Set feature = doc.FeatureByPositionReverse(0)
2226     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2228     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
2229     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2237     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2240     doc.ClearSelection2 True
2241     StartSketch "XY", Nothing, 0.0#
2242     p = LocalPoint(0.0#, 0.0#, 0.0#)
2243     q = p
2244     p(0) = p(0) - 0.01#
2245     p(1) = p(1) - 0.015#
2246     q(0) = q(0) + 0.01#
2247     q(1) = q(1) + 0.015#
2248     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2249     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2251     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2252     EndEntity
2253     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2254     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2255     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2257     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2259     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2261     Set feature = doc.FeatureByPositionReverse(0)
2262     Remember "0", feature
2263     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2264     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2266     doc.ClearSelection2 True
2267     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2269     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2271     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2272     Remember "1", feature
2273     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
2274     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2276     doc.ClearSelection2 True
2277     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
2279     doc.InsertFeatureShell 0.002#, False
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2281     Set feature = doc.FeatureByPositionReverse(0)
2282     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
2284     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
2285     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
2296     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2297     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2299     doc.ClearSelection2 True
2300     StartSketch "XY", Nothing, 0.0#
2301     p = LocalPoint(0.0#, 0.0#, 0.0#)
2302     q = LocalPoint(0.06#, 0.04#, 0.0#)
2303     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2304     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2306     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2307     EndEntity
2308     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2309     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2310     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2312     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2314     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2316     Set feature = doc.FeatureByPositionReverse(0)
2317     Remember "0", feature
2318     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2319     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2321     doc.ClearSelection2 True
2322     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2324     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2326     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2327     Remember "1", feature
2328     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2329     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2331     doc.ClearSelection2 True
2332     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2333     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2335     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2336     Remember "hole", feature
2337     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
2338     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2340     doc.ClearSelection2 True
2341     Set axis1 = WorldAxis(1, 0, 0)
2342     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2344     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2346     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2348     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2349     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2351     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2353     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2354     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
2365     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2368     doc.ClearSelection2 True
2369     StartSketch "XY", Nothing, 0.0#
2370     p = LocalPoint(0.0#, 0.0#, 0.0#)
2371     q = LocalPoint(0.06#, 0.04#, 0.0#)
2372     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2373     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2375     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2376     EndEntity
2377     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2378     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2379     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2381     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2383     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2385     Set feature = doc.FeatureByPositionReverse(0)
2386     Remember "0", feature
2387     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2388     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2390     doc.ClearSelection2 True
2391     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2393     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2395     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2396     Remember "1", feature
2397     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2400     doc.ClearSelection2 True
2401     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
2402     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2404     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2405     Remember "hole", feature
2406     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
2407     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2409     doc.ClearSelection2 True
2410     Set axis1 = WorldAxis(1, 0, 0)
2411     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
2413     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2415     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2417     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
2418     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2420     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
2422     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
2423     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
2432     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2433     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2435     doc.ClearSelection2 True
2436     StartSketch "XY", Nothing, 0.0#
2437     p = LocalPoint(0.0#, 0.0#, 0.0#)
2438     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
2439     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2441     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2442     EndEntity
2443     Require segment, "Sketch entity creation failed"
2444     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2446     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2448     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2450     Set feature = doc.FeatureByPositionReverse(0)
2451     Remember "0", feature
2452     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2453     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2455     doc.ClearSelection2 True
2456     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2458     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2460     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2461     Remember "1", feature
2462     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2463     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2465     doc.ClearSelection2 True
2466     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2467     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2469     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2470     Remember "hole", feature
2471     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
2472     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2474     doc.ClearSelection2 True
2475     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2477     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2479     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2480     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2482     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2484     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
2485     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
2494     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2495     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2497     doc.ClearSelection2 True
2498     StartSketch "XY", Nothing, 0.0#
2499     p = LocalPoint(0.0#, 0.0#, 0.0#)
2500     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
2501     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2503     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
2504     EndEntity
2505     Require segment, "Sketch entity creation failed"
2506     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2508     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2510     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2512     Set feature = doc.FeatureByPositionReverse(0)
2513     Remember "0", feature
2514     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2517     doc.ClearSelection2 True
2518     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2520     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2522     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2523     Remember "1", feature
2524     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2525     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2527     doc.ClearSelection2 True
2528     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
2529     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2531     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2532     Remember "hole", feature
2533     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
2534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2536     doc.ClearSelection2 True
2537     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2539     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2541     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
2542     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2544     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
2546     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
2547     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2555     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2556     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2558     doc.ClearSelection2 True
2559     StartSketch "XY", Nothing, 0.0#
2560     p = LocalPoint(0.0#, 0.0#, 0.0#)
2561     q = p
2562     p(0) = p(0) - 0.01#
2563     p(1) = p(1) - 0.015#
2564     q(0) = q(0) + 0.01#
2565     q(1) = q(1) + 0.015#
2566     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2567     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2569     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2570     EndEntity
2571     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2572     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2573     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2575     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2577     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2579     Set feature = doc.FeatureByPositionReverse(0)
2580     Remember "0", feature
2581     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2582     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2584     doc.ClearSelection2 True
2585     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2587     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2589     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2590     Remember "1", feature
2591     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
2592     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2594     doc.ClearSelection2 True
2595     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2596     p = LocalPoint(0.0#, 0.015#, 0.005#)
2597     q = p
2598     p(0) = p(0) - 0.0025#
2599     p(1) = p(1) - 0.0025#
2600     q(0) = q(0) + 0.0025#
2601     q(1) = q(1) + 0.0025#
2602     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2603     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2605     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2606     EndEntity
2607     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2608     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2609     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2611     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2613     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2615     Set feature = doc.FeatureByPositionReverse(0)
2616     Remember "boss_profile", feature
2617     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
2618     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2620     doc.ClearSelection2 True
2621     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2623     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2625     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2626     Remember "boss", feature
2627     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
2628     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2630     doc.ClearSelection2 True
2631     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2633     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2635     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2636     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2638     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2640     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2641     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2649     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2650     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2652     doc.ClearSelection2 True
2653     StartSketch "XY", Nothing, 0.0#
2654     p = LocalPoint(0.0#, 0.0#, 0.0#)
2655     q = p
2656     p(0) = p(0) - 0.01#
2657     p(1) = p(1) - 0.015#
2658     q(0) = q(0) + 0.01#
2659     q(1) = q(1) + 0.015#
2660     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2661     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2663     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2664     EndEntity
2665     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2666     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2667     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2669     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2671     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2673     Set feature = doc.FeatureByPositionReverse(0)
2674     Remember "0", feature
2675     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2676     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2678     doc.ClearSelection2 True
2679     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2681     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2683     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2684     Remember "1", feature
2685     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
2686     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2688     doc.ClearSelection2 True
2689     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
2690     p = LocalPoint(0.0#, 0.015#, 0.005#)
2691     q = p
2692     p(0) = p(0) - 0.003#
2693     p(1) = p(1) - 0.0025#
2694     q(0) = q(0) + 0.003#
2695     q(1) = q(1) + 0.0025#
2696     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2697     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2699     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2700     EndEntity
2701     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2702     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2703     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2705     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2707     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2709     Set feature = doc.FeatureByPositionReverse(0)
2710     Remember "boss_profile", feature
2711     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
2712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2714     doc.ClearSelection2 True
2715     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2717     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2719     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
2720     Remember "boss", feature
2721     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
2722     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2724     doc.ClearSelection2 True
2725     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
2727     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2729     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
2730     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2732     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
2734     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
2735     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
2744     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
2745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2747     doc.ClearSelection2 True
2748     StartSketch "XY", Nothing, 0.0#
2749     p = LocalPoint(0.0#, 0.0#, 0.0#)
2750     q = LocalPoint(0.03#, 0.0#, 0.0#)
2751     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2752     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2754     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2755     EndEntity
2756     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2758     segment.ConstructionGeometry = False
2759     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2760     p = LocalPoint(0.03#, 0.0#, 0.0#)
2761     q = LocalPoint(0.04#, 0.01#, 0.0#)
2762     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
2763     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
2764     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
2766     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2767     EndEntity
2768     Require segment, "Sketch entity creation failed"
2769     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2770     p = LocalPoint(0.04#, 0.01#, 0.0#)
2771     q = LocalPoint(0.04#, 0.03#, 0.0#)
2772     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2773     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2775     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2776     EndEntity
2777     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2779     segment.ConstructionGeometry = False
2780     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2784     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2786     Set feature = doc.FeatureByPositionReverse(0)
2787     Remember "path", feature
2788     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
2789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2791     doc.ClearSelection2 True
2792     StartSketch "YZ", Nothing, 0.0#
2793     p = LocalPoint(0.0#, 0.0#, 0.0#)
2794     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
2795     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2797     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
2798     EndEntity
2799     Require segment, "Sketch entity creation failed"
2800     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2802     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2804     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2806     Set feature = doc.FeatureByPositionReverse(0)
2807     Remember "profile", feature
2808     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
2809     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2811     doc.ClearSelection2 True
2812     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2814     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2815     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2817     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2819     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2820     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
2829     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
2830     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2832     doc.ClearSelection2 True
2833     StartSketch "XY", Nothing, 0.0#
2834     p = LocalPoint(0.0#, 0.0#, 0.0#)
2835     q = LocalPoint(0.03#, 0.0#, 0.0#)
2836     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2837     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2839     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2840     EndEntity
2841     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2843     segment.ConstructionGeometry = False
2844     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
2845     p = LocalPoint(0.03#, 0.0#, 0.0#)
2846     q = LocalPoint(0.04#, 0.01#, 0.0#)
2847     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
2848     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
2849     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
2851     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
2852     EndEntity
2853     Require segment, "Sketch entity creation failed"
2854     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
2855     p = LocalPoint(0.04#, 0.01#, 0.0#)
2856     q = LocalPoint(0.04#, 0.03#, 0.0#)
2857     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2858     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
2860     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
2861     EndEntity
2862     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
2864     segment.ConstructionGeometry = False
2865     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2867     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2869     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2871     Set feature = doc.FeatureByPositionReverse(0)
2872     Remember "path", feature
2873     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
2874     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2876     doc.ClearSelection2 True
2877     StartSketch "YZ", Nothing, 0.0#
2878     p = LocalPoint(0.0#, 0.0#, 0.0#)
2879     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
2880     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2882     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
2883     EndEntity
2884     Require segment, "Sketch entity creation failed"
2885     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2887     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2889     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2891     Set feature = doc.FeatureByPositionReverse(0)
2892     Remember "profile", feature
2893     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
2894     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2896     doc.ClearSelection2 True
2897     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2899     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
2900     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2902     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
2904     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
2905     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2914     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
2915     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2917     doc.ClearSelection2 True
2918     StartSketch "XY", Nothing, 0.0#
2919     p = LocalPoint(0.0#, 0.0#, 0.0#)
2920     q = p
2921     p(0) = p(0) - 0.01#
2922     p(1) = p(1) - 0.01#
2923     q(0) = q(0) + 0.01#
2924     q(1) = q(1) + 0.01#
2925     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2926     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2928     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2929     EndEntity
2930     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2931     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2932     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2934     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2936     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2938     Set feature = doc.FeatureByPositionReverse(0)
2939     Remember "bottom", feature
2940     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
2941     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2943     doc.ClearSelection2 True
2944     StartSketch "XY", Nothing, 0.03#
2945     p = LocalPoint(0.0#, 0.0#, 0.03#)
2946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
2947     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
2949     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
2950     EndEntity
2951     Require segment, "Sketch entity creation failed"
2952     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
2954     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2956     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
2958     Set feature = doc.FeatureByPositionReverse(0)
2959     Remember "top", feature
2960     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
2961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2963     doc.ClearSelection2 True
2964     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2966     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
2967     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2969     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
2971     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
2972     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2981     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
2982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2984     doc.ClearSelection2 True
2985     StartSketch "XY", Nothing, 0.0#
2986     p = LocalPoint(0.0#, 0.0#, 0.0#)
2987     q = p
2988     p(0) = p(0) - 0.01#
2989     p(1) = p(1) - 0.01#
2990     q(0) = q(0) + 0.01#
2991     q(1) = q(1) + 0.01#
2992     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2993     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2995     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2996     EndEntity
2997     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2998     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2999     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3001     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3003     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3005     Set feature = doc.FeatureByPositionReverse(0)
3006     Remember "bottom", feature
3007     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
3008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3010     doc.ClearSelection2 True
3011     StartSketch "XY", Nothing, 0.04#
3012     p = LocalPoint(0.0#, 0.0#, 0.04#)
3013     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3014     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3016     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3017     EndEntity
3018     Require segment, "Sketch entity creation failed"
3019     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3021     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3023     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3025     Set feature = doc.FeatureByPositionReverse(0)
3026     Remember "top", feature
3027     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
3028     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3030     doc.ClearSelection2 True
3031     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3033     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
3034     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3036     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
3038     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
3039     Remember "2", feature
End Sub

Private Sub Build29()

End Sub

Private Sub Build30()

End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3054     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
3055     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3057     doc.ClearSelection2 True
3058     StartSketch "XY", Nothing, 0.015#
3059     p = LocalPoint(0.0#, 0.0#, 0.015#)
3060     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3061     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3063     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3064     EndEntity
3065     Require segment, "Sketch entity creation failed"
3066     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3068     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3070     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3072     Set feature = doc.FeatureByPositionReverse(0)
3073     Remember "0", feature
3074     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3075     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3077     doc.ClearSelection2 True
3078     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3080     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3082     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3083     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3090     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
3091     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3093     doc.ClearSelection2 True
3094     StartSketch "XY", Nothing, 0.02#
3095     p = LocalPoint(0.0#, 0.0#, 0.02#)
3096     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
3097     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3099     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
3100     EndEntity
3101     Require segment, "Sketch entity creation failed"
3102     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3104     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3106     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3108     Set feature = doc.FeatureByPositionReverse(0)
3109     Remember "0", feature
3110     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3111     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3113     doc.ClearSelection2 True
3114     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3116     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3118     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3119     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
3127     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
3128     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3130     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3132     doc.SketchManager.Insert3DSketch True
3133     p = Array(0.0#, 0.0#, 0.0#)
3134     q = Array(0.02#, 0.0#, 0.0#)
3135     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3136     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3138     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3139     EndEntity
3140     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3142     segment.ConstructionGeometry = False
3143     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3144     p = Array(0.02#, 0.0#, 0.0#)
3145     q = Array(0.02#, 0.02#, 0.01#)
3146     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3147     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3149     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3150     EndEntity
3151     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3153     segment.ConstructionGeometry = False
3154     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3156     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3158     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3160     Set feature = doc.FeatureByPositionReverse(0)
3161     Remember "path", feature
3162     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3165     doc.ClearSelection2 True
3166     StartSketch "YZ", Nothing, 0.0#
3167     p = LocalPoint(0.0#, 0.0#, 0.0#)
3168     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
3169     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3171     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
3172     EndEntity
3173     Require segment, "Sketch entity creation failed"
3174     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3176     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3178     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3180     Set feature = doc.FeatureByPositionReverse(0)
3181     Remember "profile", feature
3182     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3185     doc.ClearSelection2 True
3186     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3188     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3189     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3191     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3193     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3194     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
3202     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
3203     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3205     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3207     doc.SketchManager.Insert3DSketch True
3208     p = Array(0.0#, 0.0#, 0.0#)
3209     q = Array(0.02#, 0.0#, 0.0#)
3210     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3211     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3213     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3214     EndEntity
3215     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3217     segment.ConstructionGeometry = False
3218     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3219     p = Array(0.02#, 0.0#, 0.0#)
3220     q = Array(0.02#, 0.02#, 0.015#)
3221     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3222     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3224     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3225     EndEntity
3226     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3228     segment.ConstructionGeometry = False
3229     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3231     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
3233     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3235     Set feature = doc.FeatureByPositionReverse(0)
3236     Remember "path", feature
3237     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3238     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3240     doc.ClearSelection2 True
3241     StartSketch "YZ", Nothing, 0.0#
3242     p = LocalPoint(0.0#, 0.0#, 0.0#)
3243     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
3244     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3246     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
3247     EndEntity
3248     Require segment, "Sketch entity creation failed"
3249     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3251     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3253     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3255     Set feature = doc.FeatureByPositionReverse(0)
3256     Remember "profile", feature
3257     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3260     doc.ClearSelection2 True
3261     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3263     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3264     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3266     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3268     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3269     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3278     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3279     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3281     doc.ClearSelection2 True
3282     StartSketch "XY", Nothing, 0.0#
3283     p = LocalPoint(0.0#, 0.0#, 0.0#)
3284     q = p
3285     p(0) = p(0) - 0.01#
3286     p(1) = p(1) - 0.015#
3287     q(0) = q(0) + 0.01#
3288     q(1) = q(1) + 0.015#
3289     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3290     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3292     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3293     EndEntity
3294     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3295     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3296     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3298     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3300     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3302     Set feature = doc.FeatureByPositionReverse(0)
3303     Remember "0", feature
3304     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3307     doc.ClearSelection2 True
3308     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3310     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3312     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3313     Remember "1", feature
3314     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
3315     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3317     doc.ClearSelection2 True
3318     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3320     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3322     doc.GraphicsRedraw2
3323     Set feature = lastFeature
3324     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
3333     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3334     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3336     doc.ClearSelection2 True
3337     StartSketch "XY", Nothing, 0.0#
3338     p = LocalPoint(0.0#, 0.0#, 0.0#)
3339     q = p
3340     p(0) = p(0) - 0.01#
3341     p(1) = p(1) - 0.015#
3342     q(0) = q(0) + 0.01#
3343     q(1) = q(1) + 0.015#
3344     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3345     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3347     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3348     EndEntity
3349     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3350     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3351     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3353     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3355     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3357     Set feature = doc.FeatureByPositionReverse(0)
3358     Remember "0", feature
3359     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3360     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3362     doc.ClearSelection2 True
3363     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3365     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3367     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3368     Remember "1", feature
3369     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
3370     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3372     doc.ClearSelection2 True
3373     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3375     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3377     doc.GraphicsRedraw2
3378     Set feature = lastFeature
3379     Remember "2", feature
3380     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
3381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3383     doc.ClearSelection2 True
3384     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
3386     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
3388     doc.GraphicsRedraw2
3389     Set feature = lastFeature
3390     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
3397     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3398     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3400     doc.ClearSelection2 True
3401     StartSketch "XY", Nothing, 0.0#
3402     p = LocalPoint(0.0#, 0.0#, 0.0#)
3403     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
3404     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3406     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
3407     EndEntity
3408     Require segment, "Sketch entity creation failed"
3409     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3411     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3413     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
3415     Set feature = doc.FeatureByPositionReverse(0)
3416     Remember "0", feature
3417     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3418     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3420     doc.ClearSelection2 True
3421     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3423     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3425     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3426     Remember "1", feature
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
3576     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3577     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3579     doc.ClearSelection2 True
3580     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3581     Set feature = InsertComponent("P01a", "block", transform, True)
3582     Remember "0", feature
3583     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3586     doc.ClearSelection2 True
3587     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3588     Set feature = InsertComponent("P02a", "ring", transform, False)
3589     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
3595     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3596     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3598     doc.ClearSelection2 True
3599     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3600     Set feature = InsertComponent("P01a", "block", transform, True)
3601     Remember "0", feature
3602     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3603     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3605     doc.ClearSelection2 True
3606     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3607     Set feature = InsertComponent("P02a", "ring", transform, False)
3608     Remember "1", feature
3609     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
3610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3612     doc.ClearSelection2 True
3613     Set feature = components("block")
3614     Ground feature, False
3615     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
3621     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3622     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3624     doc.ClearSelection2 True
3625     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3626     Set feature = InsertComponent("P01a", "block", transform, True)
3627     Remember "0", feature
3628     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3629     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3631     doc.ClearSelection2 True
3632     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3633     Set feature = InsertComponent("P02a", "ring", transform, False)
3634     Remember "1", feature
3635     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
3636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3638     doc.ClearSelection2 True
3639     Set feature = components("ring")
3640     Ground feature, True
3641     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
3647     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3648     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3650     doc.ClearSelection2 True
3651     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3652     Set feature = InsertComponent("P01a", "block", transform, True)
3653     Remember "0", feature
3654     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3655     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3657     doc.ClearSelection2 True
3658     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3659     Set feature = InsertComponent("P02a", "ring", transform, False)
3660     Remember "1", feature
3661     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
3662     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3664     doc.ClearSelection2 True
3665     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
3667     feature.Visible = 0
3668     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
3674     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3675     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3677     doc.ClearSelection2 True
3678     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3679     Set feature = InsertComponent("P01a", "block", transform, True)
3680     Remember "0", feature
3681     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3682     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3684     doc.ClearSelection2 True
3685     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3686     Set feature = InsertComponent("P02a", "ring", transform, False)
3687     Remember "1", feature
3688     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
3689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3691     doc.ClearSelection2 True
3692     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
3694     If feature.SetSuppression2(0) <> 0 Then Err.Raise 5, , "Component suppression failed"
3695     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
3701     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3704     doc.ClearSelection2 True
3705     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3706     Set feature = InsertComponent("P01a", "block", transform, True)
3707     Remember "0", feature
3708     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3709     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3711     doc.ClearSelection2 True
3712     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3713     Set feature = InsertComponent("P02a", "ring", transform, False)
3714     Remember "1", feature
3715     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3718     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3720     doc.ClearSelection2 True
3721     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3722     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3723     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3724     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
3730     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3733     doc.ClearSelection2 True
3734     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3735     Set feature = InsertComponent("P01a", "block", transform, True)
3736     Remember "0", feature
3737     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3738     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3740     doc.ClearSelection2 True
3741     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3742     Set feature = InsertComponent("P02a", "ring", transform, False)
3743     Remember "1", feature
3744     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3745     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3749     doc.ClearSelection2 True
3750     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3751     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
3752     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3753     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
3759     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3762     doc.ClearSelection2 True
3763     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3764     Set feature = InsertComponent("P01a", "block", transform, True)
3765     Remember "0", feature
3766     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3769     doc.ClearSelection2 True
3770     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3771     Set feature = InsertComponent("P02a", "ring", transform, False)
3772     Remember "1", feature
3773     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3776     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3778     doc.ClearSelection2 True
3779     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3780     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3781     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3782     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
3788     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3789     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3791     doc.ClearSelection2 True
3792     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3793     Set feature = InsertComponent("P01a", "block", transform, True)
3794     Remember "0", feature
3795     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3796     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3798     doc.ClearSelection2 True
3799     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3800     Set feature = InsertComponent("P02a", "ring", transform, False)
3801     Remember "1", feature
3802     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3803     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3805     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3807     doc.ClearSelection2 True
3808     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
3809     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
3810     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3811     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
3817     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3820     doc.ClearSelection2 True
3821     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3822     Set feature = InsertComponent("P01a", "block", transform, True)
3823     Remember "0", feature
3824     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3825     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3827     doc.ClearSelection2 True
3828     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3829     Set feature = InsertComponent("P02a", "ring", transform, False)
3830     Remember "1", feature
3831     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3834     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3836     doc.ClearSelection2 True
3837     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3838     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3839     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
3840     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
3846     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3847     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3849     doc.ClearSelection2 True
3850     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3851     Set feature = InsertComponent("P01a", "block", transform, True)
3852     Remember "0", feature
3853     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3854     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3856     doc.ClearSelection2 True
3857     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3858     Set feature = InsertComponent("P02a", "ring", transform, False)
3859     Remember "1", feature
3860     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3863     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3865     doc.ClearSelection2 True
3866     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
3867     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
3868     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
3869     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
3875     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3876     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3878     doc.ClearSelection2 True
3879     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3880     Set feature = InsertComponent("P03a", "P03a", transform, True)
3881     Remember "0", feature
3882     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3885     doc.ClearSelection2 True
3886     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3887     Set feature = InsertComponent("P16a", "P16a", transform, False)
3888     Remember "1", feature
3889     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3890     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3892     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3894     doc.ClearSelection2 True
3895     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3896     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3897     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3899     doc.ClearSelection2 True
3900     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3901     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3902     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3903     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
3909     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3910     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3912     doc.ClearSelection2 True
3913     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3914     Set feature = InsertComponent("P03a", "P03a", transform, True)
3915     Remember "0", feature
3916     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3919     doc.ClearSelection2 True
3920     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3921     Set feature = InsertComponent("P16a", "P16a", transform, False)
3922     Remember "1", feature
3923     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3926     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
3928     doc.ClearSelection2 True
3929     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3930     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3931     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3933     doc.ClearSelection2 True
3934     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
3935     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
3936     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
3937     Remember "2", feature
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
3954     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3955     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3957     doc.ClearSelection2 True
3958     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
3959     Set feature = InsertComponent("P01a", "block", transform, True)
3960     Remember "0", feature
3961     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3962     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3964     doc.ClearSelection2 True
3965     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
3966     Set feature = InsertComponent("P02a", "ring", transform, False)
3967     Remember "1", feature
3968     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
3969     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3971     doc.ClearSelection2 True
3972     Set axis1 = WorldAxis(1, 0, 0)
3973     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3975     doc.ClearSelection2 True
3976     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
3978     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
3980     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
3982     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3984     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3986     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3988     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
3989     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
3998     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
3999     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4001     doc.ClearSelection2 True
4002     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4003     Set feature = InsertComponent("P01a", "block", transform, True)
4004     Remember "0", feature
4005     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4006     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4008     doc.ClearSelection2 True
4009     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4010     Set feature = InsertComponent("P02a", "ring", transform, False)
4011     Remember "1", feature
4012     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
4013     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4015     doc.ClearSelection2 True
4016     Set axis1 = WorldAxis(1, 0, 0)
4017     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
4019     doc.ClearSelection2 True
4020     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
4022     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
4024     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
4026     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4028     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4030     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
4032     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
4033     Remember "2", feature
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
4056     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4057     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4059     doc.ClearSelection2 True
4060     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4061     Set feature = InsertComponent("P01a", "block", transform, True)
4062     Remember "0", feature
4063     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4066     doc.ClearSelection2 True
4067     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4068     Set feature = InsertComponent("P02a", "ring", transform, False)
4069     Remember "1", feature
4070     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
4071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4073     doc.ClearSelection2 True
4074     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4076     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4078     doc.GraphicsRedraw2
4079     Set feature = lastFeature
4080     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
4087     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4088     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4090     doc.ClearSelection2 True
4091     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
4092     Set feature = InsertComponent("P01a", "block", transform, True)
4093     Remember "0", feature
4094     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
4095     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4097     doc.ClearSelection2 True
4098     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
4099     Set feature = InsertComponent("P02a", "ring", transform, False)
4100     Remember "1", feature
4101     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
4102     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4104     doc.ClearSelection2 True
4105     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4107     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4109     doc.GraphicsRedraw2
4110     Set feature = lastFeature
4111     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4120     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
4121     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4123     doc.ClearSelection2 True
4124     StartSketch "XZ", Nothing, 0.0#
4125     p = LocalPoint(0.0#, 0.0#, 0.0#)
4126     q = LocalPoint(0.04#, 0.0#, 0.0#)
4127     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4128     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4130     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4131     EndEntity
4132     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4134     segment.ConstructionGeometry = False
4135     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4136     p = LocalPoint(0.04#, 0.0#, 0.0#)
4137     q = LocalPoint(0.04#, 0.0#, 0.005#)
4138     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4139     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4141     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4142     EndEntity
4143     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4145     segment.ConstructionGeometry = False
4146     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4147     p = LocalPoint(0.04#, 0.0#, 0.005#)
4148     q = LocalPoint(0.005#, 0.0#, 0.005#)
4149     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4150     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4152     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4153     EndEntity
4154     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4156     segment.ConstructionGeometry = False
4157     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4158     p = LocalPoint(0.005#, 0.0#, 0.005#)
4159     q = LocalPoint(0.005#, 0.0#, 0.03#)
4160     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4161     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4163     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4164     EndEntity
4165     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4167     segment.ConstructionGeometry = False
4168     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4169     p = LocalPoint(0.005#, 0.0#, 0.03#)
4170     q = LocalPoint(0.0#, 0.0#, 0.03#)
4171     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4172     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4174     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4175     EndEntity
4176     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4178     segment.ConstructionGeometry = False
4179     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4180     p = LocalPoint(0.0#, 0.0#, 0.03#)
4181     q = LocalPoint(0.0#, 0.0#, 0.0#)
4182     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4183     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4185     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4186     EndEntity
4187     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4189     segment.ConstructionGeometry = False
4190     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4192     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4194     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
4196     Set feature = doc.FeatureByPositionReverse(0)
4197     Remember "0", feature
4198     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4199     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4201     doc.ClearSelection2 True
4202     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4204     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4206     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4207     Remember "1", feature
4208     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
4209     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4211     doc.ClearSelection2 True
4212     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
4213     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
4215     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
4216     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
