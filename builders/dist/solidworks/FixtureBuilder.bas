Attribute VB_Name = "FixtureBuilder"
Option Explicit
' SolidWorks 2018+. Tools > Macro > New, import this .bas, run main.
' Fixture Builder version 2026.11.22.1 (sheet metal, expect.json checks).
Private Const BUILDER_VERSION As String = "2026.11.22.1"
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
Private Const swSolidBody As Long = 0
Private Const swFmEdgeFlange As Long = 37
Private Const swBendAllowanceKFactor As Long = 2
Private Const swSheetMetalReliefRectangular As Long = 1
Private Const swSheetMetalReliefObround As Long = 3
Private Const swReliefTearTypeRip As Long = 1
Private Const swFlangePositionTypeMaterialInside As Long = 1
Private Const swFlangePositionTypeMaterialOutside As Long = 2
Private Const swFlangeDimTypeOuterVirtualSharp As Long = 1
Private Const swFlangeDimTypeInnerVirtualSharp As Long = 2
Private Const swFlangeOffsetBlind As Long = 1
Private Const swHemTypeOpen As Long = 0
Private Const swHemTypeClosed As Long = 1
Private Const swHemPositionTypeInside As Long = 1
Private Const swBreakCornerTypeFillet As Long = 1
Private Const swSuppressionChangeOk As Long = 2
Private Const swThisConfiguration As Long = 1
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
Private checkFailures As String
Private checkReport As String

Public Sub main()
    Dim revision As String, pieces As Variant, version As String, build As String
    Dim target As String, folder As String, i As Long
    Dim oldStep As Long, fs As Object, shellApp As Object, command As String, preferenceSet As Boolean
    Dim oldInput As Boolean, inputSaved As Boolean, oldRebuild As Boolean, rebuildSaved As Boolean
    Dim oldWarn As Boolean, warnSaved As Boolean, oldAction As Long, actionSaved As Boolean
    Dim finalMessage As String, fatalDescription As String, fatalStep As String
    Dim fatalNumber As Long, fatalLine As Long
72     On Error GoTo Fatal
73     currentIdentity = "setup"
    stepLabel = currentIdentity & ": SldWorks"
75     Set app = Application.SldWorks
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
77     oldInput = app.GetUserPreferenceToggle(swInputDimValOnCreate)
78     inputSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
80     app.SetUserPreferenceToggle swInputDimValOnCreate, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
82     oldRebuild = app.GetUserPreferenceToggle(swShowErrorsEveryRebuild)
83     rebuildSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
85     app.SetUserPreferenceToggle swShowErrorsEveryRebuild, False
    stepLabel = currentIdentity & ": GetUserPreferenceToggle"
87     oldWarn = app.GetUserPreferenceToggle(swWarnSaveUpdateErrors)
88     warnSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
90     app.SetUserPreferenceToggle swWarnSaveUpdateErrors, False
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
92     oldAction = app.GetUserPreferenceIntegerValue(swRebuildErrorAction)
93     actionSaved = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
95     If Not app.SetUserPreferenceIntegerValue(swRebuildErrorAction, swContinueResponse_Stop) Then Err.Raise 5, , "Cannot disable rebuild prompt"
    stepLabel = currentIdentity & ": RevisionNumber"
97     revision = app.RevisionNumber()
98     pieces = Split(revision, ".")
99     swMajor = CLng(pieces(0))
100     version = CStr(CLng(pieces(0)) + 1992)
101     build = "0"
102     If UBound(pieces) > 0 Then
103         build = pieces(1)
104         For i = 2 To UBound(pieces)
105             build = build & "-" & pieces(i)
        Next i
    End If
108     target = OUTPUT_FOLDER
109     Set fs = CreateObject("Scripting.FileSystemObject")
110     If Len(target) = 0 Then
        ' SolidWorks' working directory is often its install folder, which is not writable.
    stepLabel = currentIdentity & ": BuildPath"
113         target = fs.BuildPath(CreateObject("WScript.Shell").SpecialFolders("MyDocuments"), "FixtureBuilder")
    stepLabel = currentIdentity & ": FolderExists"
115         If Not fs.FolderExists(target) Then fs.CreateFolder target
    End If
117     root = "SolidWorks-" & version & "-" & build
    stepLabel = currentIdentity & ": BuildPath"
119     folder = fs.BuildPath(target, root)
    ' Refuse reuse so failed partials or previous-run files cannot enter the zip.
    stepLabel = currentIdentity & ": FolderExists"
122     If fs.FolderExists(folder) Then Err.Raise 5, , "Output folder already exists"
    stepLabel = currentIdentity & ": CreateFolder" & " " & apiInputs & " " & callInputs
124     fs.CreateFolder folder
    stepLabel = currentIdentity & ": GetUserPreferenceIntegerValue"
126     oldStep = app.GetUserPreferenceIntegerValue(78)
127     preferenceSet = True
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
129     If Not app.SetUserPreferenceIntegerValue(78, 214) Then Err.Raise 5, , "Cannot set AP214"
130     resultRows = ""
    stepLabel = currentIdentity & ": BuildPath"
132     WriteUtf8 fs.BuildPath(folder, "results.json"), "[]"
133     AppendLog folder, "setup", "Fixture Builder " & BUILDER_VERSION, 0, 0, "SolidWorks revision " & revision
134     For i = 0 To 99 - 1
135         RunDesign i, folder, version, build, CLng(pieces(0))
    Next i
137     Set shellApp = CreateObject("WScript.Shell")
138     command = "powershell.exe -NoProfile -NonInteractive -Command " & Chr$(34) & _
        "Compress-Archive -LiteralPath '" & Replace(folder, "'", "''") & _
        "' -DestinationPath '" & Replace(folder & ".zip", "'", "''") & "' -Force" & Chr$(34)
    stepLabel = currentIdentity & ": Run"
142     If shellApp.Run(command, 0, True) <> 0 Then Err.Raise 5, , "Zip creation failed"
143     finalMessage = "Created " & root & ".zip. See results.json and FixtureBuilder.log in " & folder
144     GoTo Cleanup
Fatal:
    fatalLine = Erl: fatalNumber = Err.Number: fatalDescription = Err.Description: fatalStep = stepLabel
147     finalMessage = fatalStep & " (line " & CStr(fatalLine) & "): " & fatalDescription
148     On Error Resume Next
149     If Len(folder) > 0 Then AppendLog folder, currentIdentity, fatalStep, fatalLine, fatalNumber, fatalDescription
150     Resume Cleanup
Cleanup:
152     On Error Resume Next
153     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
155     If preferenceSet Then app.SetUserPreferenceIntegerValue 78, oldStep
156     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
157     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceIntegerValue"
159     If actionSaved Then app.SetUserPreferenceIntegerValue swRebuildErrorAction, oldAction
160     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
161     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
163     If warnSaved Then app.SetUserPreferenceToggle swWarnSaveUpdateErrors, oldWarn
164     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
165     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
167     If rebuildSaved Then app.SetUserPreferenceToggle swShowErrorsEveryRebuild, oldRebuild
168     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
169     Err.Clear
    stepLabel = currentIdentity & ": SetUserPreferenceToggle"
171     If inputSaved Then app.SetUserPreferenceToggle swInputDimValOnCreate, oldInput
172     If Err.Number <> 0 Then ReportCleanupError folder, finalMessage
173     If Len(finalMessage) > 0 Then MsgBox finalMessage
End Sub

Private Sub RunDesign(ByVal index As Long, ByVal folder As String, ByVal version As String, ByVal build As String, ByVal major As Long)
    Dim identity As String, status As String, message As String, files As String
    Dim started As Double, elapsed As Double, native As String, stepFile As String
    Dim fs As Object, title As Variant, template As String
    Dim oldFeatureErrors As Boolean, featureErrorsSaved As Boolean
    Dim resultRow As String, priorRows As String
    Dim failureLine As Long, failureNumber As Long, failureDescription As String, failureStep As String
183     On Error GoTo Failed
184     Set doc = Nothing
185     Set loadedDocs = Nothing
186     started = Timer
187     identity = DesignId(index)
188     currentIdentity = identity
189     Set mitigations = CreateObject("Scripting.Dictionary")
190     Set primaryFailures = CreateObject("Scripting.Dictionary")
191     Set fallbackSuccesses = CreateObject("Scripting.Dictionary")
192     matrixLogged = False
193     apiInputs = "": callInputs = ""
194     stepLabel = identity & ": preflight"
195     status = "failed"
196     files = "[]"
197     currentFolder = folder
198     message = Unsupported(index)
199     If Len(message) = 0 Then message = MissingDependency(index, folder)
200     If major < 26 Then message = "needs SolidWorks 2018+"
201     If Len(message) > 0 Then
202         status = "not_scripted"
203         GoTo Finished
    End If
205     Set refs = CreateObject("Scripting.Dictionary")
206     Set components = CreateObject("Scripting.Dictionary")
207     Set loadedDocs = New Collection
208     Set lastFeature = Nothing
209     template = ResolveTemplate(IIf(IsAssembly(index), "assembly", "part"))
    stepLabel = currentIdentity & ": NewDocument"
211     Set doc = app.NewDocument(template, 0, 0#, 0#)
212     If doc Is Nothing Then Err.Raise 5, , "Template could not be opened. Paths tried: " & template
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
214     oldFeatureErrors = doc.ShowFeatureErrorDialog
215     featureErrorsSaved = True
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
217     doc.ShowFeatureErrorDialog = False
218     BuildDesign index
    stepLabel = currentIdentity & ": EditRebuild3"
220     If Not doc.EditRebuild3() Then Err.Raise 5, , "Rebuild failed"
221     If Not IsAssembly(index) Then VerifyDesign index
222     Set fs = CreateObject("Scripting.FileSystemObject")
223     native = identity & IIf(IsAssembly(index), ".sldasm", ".sldprt")
224     stepFile = identity & ".step"
225     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
227     SaveFile fs.BuildPath(folder, native)
228     BlankProperties
    stepLabel = currentIdentity & ": BuildPath"
230     SaveFile fs.BuildPath(folder, stepFile)
231     status = "ok"
232     files = "[" & Quote(native) & "," & Quote(stepFile) & "]"
233     GoTo Finished
Failed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
236     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
237     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
238     status = "failed"
239     files = "[]"
240     Resume Finished
Finished:
242     On Error GoTo ReportFailed
243     priorRows = resultRows
244     If Len(priorRows) > 0 Then priorRows = priorRows & ","
245     GoSub PersistRow
246     On Error GoTo CleanupFailed
247     EndEntity
248     If status <> "ok" Then
249         Set fs = CreateObject("Scripting.FileSystemObject")
    stepLabel = currentIdentity & ": FileExists"
251         If fs.FileExists(fs.BuildPath(folder, identity & ".sldprt")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldprt")
    stepLabel = currentIdentity & ": FileExists"
253         If fs.FileExists(fs.BuildPath(folder, identity & ".sldasm")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".sldasm")
    stepLabel = currentIdentity & ": FileExists"
255         If fs.FileExists(fs.BuildPath(folder, identity & ".step")) Then fs.DeleteFile fs.BuildPath(folder, identity & ".step")
    End If
257     If Not doc Is Nothing Then
    stepLabel = currentIdentity & ": ShowFeatureErrorDialog"
259         If featureErrorsSaved Then doc.ShowFeatureErrorDialog = oldFeatureErrors
    stepLabel = currentIdentity & ": CloseDoc"
261         app.CloseDoc doc.GetTitle()
    End If
263     Set doc = Nothing
264     If Not loadedDocs Is Nothing Then
265         For Each title In loadedDocs
    stepLabel = currentIdentity & ": CloseDoc"
267             app.CloseDoc CStr(title)
        Next title
    End If
270     Set loadedDocs = Nothing
271     On Error GoTo ReportFailed
272     GoSub PersistRow
273     AppendLog folder, currentIdentity, "recipe complete: " & status, 0, 0, MitigationText()
274     Exit Sub
CleanupFailed:
    failureLine = Erl: failureNumber = Err.Number: failureDescription = Err.Description: failureStep = stepLabel
277     AppendLog folder, currentIdentity, failureStep, failureLine, failureNumber, failureDescription
278     message = failureStep & " (line " & CStr(failureLine) & "): " & failureDescription
279     status = "failed"
280     files = "[]"
281     GoSub PersistRow
282     Resume Next
ReportFailed:
    ' Propagate reporting failures to main's final visible error, never swallow them.
285     Err.Raise Err.Number, "RunDesign reporting", Err.Description
PersistRow:
287     elapsed = Timer - started
288     If elapsed < 0 Then elapsed = elapsed + 86400#
289     resultRow = "{""id"":" & Quote(identity) & ",""status"":" & Quote(status) & _
        ",""error"":" & Quote(CleanError(message)) & ",""files"":" & files & _
        ",""app"":""SolidWorks"",""version"":" & Quote(version) & _
        ",""build"":" & Quote(build) & ",""mitigations"":" & MitigationJson() & ",""seconds"":" & Replace(Format$(elapsed, "0.0000"), ",", ".") & "}"
293     resultRows = priorRows & resultRow
294     WriteUtf8 folder & "\results.json", "[" & resultRows & "]"
295     Return
End Sub

Private Sub ReportCleanupError(ByVal folder As String, ByRef finalMessage As String)
    Dim number As Long, lineNumber As Long, description As String, failedStep As String
    lineNumber = Erl: number = Err.Number: description = Err.Description: failedStep = stepLabel
301     finalMessage = failedStep & " (line " & CStr(lineNumber) & "): " & description
302     If Len(folder) > 0 Then AppendLog folder, currentIdentity, failedStep, lineNumber, number, description
End Sub

Private Function TryTopologySelect(ByVal topology As SldWorks.Entity, ByVal appendSelection As Boolean, ByVal data As Object) As Boolean
    ' Only the original call is trapped; fallback errors retain their own diagnostics.
307     On Error GoTo Failed
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
309     TryTopologySelect = topology.Select4(appendSelection, data)
310     Exit Function
Failed:
312     TryTopologySelect = False
End Function

Private Sub RecordMitigation(ByVal itemName As String, Optional ByVal primaryFailed As Boolean = False, Optional ByVal always As Boolean = False)
    ' 2026 compatibility mitigations log on revision 34+; sheet-metal retries always.
317     If swMajor < 34 And Not always Then Exit Sub
318     If Not mitigations.Exists(itemName) Then mitigations.Add itemName, 0
319     mitigations(itemName) = mitigations(itemName) + 1
320     If primaryFailed Then
321         If Not primaryFailures.Exists(itemName) Then primaryFailures.Add itemName, 0
322         If Not fallbackSuccesses.Exists(itemName) Then fallbackSuccesses.Add itemName, 0
323         primaryFailures(itemName) = primaryFailures(itemName) + 1
    End If
End Sub

Private Function MitigationText() As String
    Dim itemName As Variant, entries As String
329     For Each itemName In mitigations.Keys
330         If Len(entries) > 0 Then entries = entries & " "
331         entries = entries & CStr(itemName) & "=" & CStr(mitigations(itemName))
332         If primaryFailures.Exists(itemName) Then
333             entries = entries & ",primary-failed=" & CStr(primaryFailures(itemName)) & ",fallback-ok=" & CStr(fallbackSuccesses(itemName))
        End If
    Next itemName
336     If Len(entries) = 0 Then entries = "none"
337     MitigationText = "mitigations: " & entries
End Function

Private Function MitigationJson() As String
    Dim itemName As Variant, entries As String, counts As String
342     For Each itemName In mitigations.Keys
343         If Len(entries) > 0 Then entries = entries & ","
344         counts = "{""count"":" & CStr(mitigations(itemName))
345         If primaryFailures.Exists(itemName) Then
346             counts = counts & ",""primary_failed"":" & CStr(primaryFailures(itemName)) & ",""fallback_ok"":" & CStr(fallbackSuccesses(itemName))
        End If
348         entries = entries & Quote(CStr(itemName)) & ":" & counts & "}"
    Next itemName
350     MitigationJson = "{" & entries & "}"
End Function

Private Sub AppendLog(ByVal folder As String, ByVal identity As String, ByVal failedStep As String, ByVal lineNumber As Long, ByVal errorNumber As Long, ByVal description As String)
    Dim channel As Integer
355     channel = FreeFile
356     Open folder & "\FixtureBuilder.log" For Append As #channel
357     Print #channel, Format$(Now, "yyyy-mm-dd hh:nn:ss") & " builder=" & BUILDER_VERSION & " recipe=" & identity & _
        " step=" & failedStep & " Erl=" & CStr(lineNumber) & " Err.Number=" & CStr(errorNumber) & _
        " Err.Description=" & Replace(Replace(CleanError(description), vbCr, "\r"), vbLf, "\n")
360     Close #channel
End Sub

Private Function TryTemplate(ByVal path As String, ByRef tried As String) As String
    Dim fs As Object
365     Set fs = CreateObject("Scripting.FileSystemObject")
366     If Len(tried) > 0 Then tried = tried & "; "
367     tried = tried & path
    stepLabel = currentIdentity & ": FileExists"
369     If fs.FileExists(path) Then TryTemplate = path
End Function

Private Function ResolveTemplate(ByVal kind As String) As String
    Dim override As String, preference As Long, filename As String, extension As String
    Dim tried As String, candidate As String, defaultTemplate As String, folders As String
    Dim fs As Object, install As String, language As String, folder As Variant, match As String
376     Set fs = CreateObject("Scripting.FileSystemObject")
377     Select Case kind
        Case "part"
379             override = TEMPLATE_PART: preference = swDefaultTemplatePart: filename = "part.prtdot"
        Case "assembly"
381             override = TEMPLATE_ASSEMBLY: preference = swDefaultTemplateAssembly: filename = "assem.asmdot"
        Case "drawing"
383             override = TEMPLATE_DRAWING: preference = swDefaultTemplateDrawing: filename = "drawing.drwdot"
    End Select
385     If Len(override) > 0 Then
386         candidate = TryTemplate(override, tried)
387         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
390     defaultTemplate = app.GetUserPreferenceStringValue(preference)
391     If Len(defaultTemplate) > 0 Then
392         candidate = TryTemplate(defaultTemplate, tried)
393         If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    End If
    stepLabel = currentIdentity & ": GetUserPreferenceStringValue"
396     folders = app.GetUserPreferenceStringValue(swFileLocationsDocumentTemplates)
    stepLabel = currentIdentity & ": GetExecutablePath"
398     install = app.GetExecutablePath()
    stepLabel = currentIdentity & ": GetExtensionName"
400     If LCase$(fs.GetExtensionName(install)) = "exe" Then install = fs.GetParentFolderName(install)
    stepLabel = currentIdentity & ": BuildPath"
402     language = fs.BuildPath(fs.BuildPath(install, "lang"), app.GetCurrentLanguage())
    stepLabel = currentIdentity & ": BuildPath"
404     folders = folders & ";" & language & ";" & fs.BuildPath(language, "Tutorial")
    stepLabel = currentIdentity & ": GetExtensionName"
406     extension = fs.GetExtensionName(filename)
407     For Each folder In Split(folders, ";")
408         folder = Trim$(CStr(folder))
409         If Len(folder) > 0 Then
    stepLabel = currentIdentity & ": BuildPath"
411             candidate = TryTemplate(fs.BuildPath(folder, filename), tried)
412             If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
    stepLabel = currentIdentity & ": BuildPath"
414             match = fs.BuildPath(folder, "*." & extension)
415             If Len(tried) > 0 Then tried = tried & "; "
416             tried = tried & match
    stepLabel = currentIdentity & ": FolderExists"
418             If fs.FolderExists(folder) Then
419                 match = Dir$(match)
420                 Do While Len(match) > 0
    stepLabel = currentIdentity & ": BuildPath"
422                     candidate = TryTemplate(fs.BuildPath(folder, match), tried)
423                     If Len(candidate) > 0 Then ResolveTemplate = candidate: Exit Function
424                     match = Dir$()
                Loop
            End If
        End If
    Next folder
429     Err.Raise 5, , kind & " template unavailable. Paths tried: " & tried
End Function

Private Sub Require(ByVal value As Object, ByVal message As String)
433     If value Is Nothing Then Err.Raise 5, , message
End Sub

Private Sub SaveFile(ByVal path As String)
    Dim errors As Long, warnings As Long, success As Boolean
    stepLabel = currentIdentity & ": SaveAs"
439     success = doc.Extension.SaveAs(path, 0, 1, Nothing, errors, warnings)
440     If Not success Or errors <> 0 Then Err.Raise 5, , "SolidWorks SaveAs error " & CStr(errors)
End Sub

Private Sub BlankProperties()
    Dim configs As Variant, config As Variant, manager As Object, itemName As Variant
    stepLabel = currentIdentity & ": SummaryInfo"
446     doc.SummaryInfo(2) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
448     doc.SummaryInfo(4) = ""
    stepLabel = currentIdentity & ": SummaryInfo"
450     doc.SummaryInfo(5) = ""
    stepLabel = currentIdentity & ": CustomPropertyManager"
452     Set manager = doc.Extension.CustomPropertyManager("")
453     For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
455         manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
457         If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
    Next itemName
    stepLabel = currentIdentity & ": GetConfigurationNames"
460     configs = doc.GetConfigurationNames()
461     If Not IsEmpty(configs) Then
462         For Each config In configs
    stepLabel = currentIdentity & ": CustomPropertyManager"
464             Set manager = doc.Extension.CustomPropertyManager(CStr(config))
465             For Each itemName In Array("Author", "Company", "DrawnBy", "CheckedBy")
    stepLabel = currentIdentity & ": Delete2"
467                 manager.Delete2 CStr(itemName)
    stepLabel = currentIdentity & ": Add3"
469                 If manager.Add3(CStr(itemName), 30, "", 2) <> 0 Then Err.Raise 5, , "Custom property blanking failed"
            Next itemName
        Next config
    End If
End Sub

Private Function Quote(ByVal text As String) As String
    Dim code As Long
477     text = Replace(text, "\", "\\")
478     text = Replace(text, Chr$(34), "\" & Chr$(34))
479     text = Replace(text, vbCr, "\r")
480     text = Replace(text, vbLf, "\n")
481     text = Replace(text, vbTab, "\t")
482     For code = 0 To 31
483         text = Replace(text, Chr$(code), "\u" & Right$("0000" & Hex$(code), 4))
    Next code
485     Quote = Chr$(34) & text & Chr$(34)
End Function

Private Function CleanError(ByVal text As String) As String
    Dim regex As Object
490     If InStr(text, "Paths tried: ") > 0 Then CleanError = text: Exit Function
491     Set regex = CreateObject("VBScript.RegExp")
492     regex.Global = True
493     regex.Pattern = "([A-Za-z]:[\\/]|/)[^\s""']+"
494     CleanError = regex.Replace(text, "<path>")
End Function

Private Sub WriteUtf8(ByVal path As String, ByVal text As String)
    Dim stream As Object, binaryStream As Object
499     Set stream = CreateObject("ADODB.Stream")
500     stream.Type = 2
501     stream.Charset = "utf-8"
502     stream.Open
503     stream.WriteText text
504     stream.Position = 0
505     stream.Type = 1
506     stream.Position = 3
507     Set binaryStream = CreateObject("ADODB.Stream")
508     binaryStream.Type = 1
509     binaryStream.Open
510     stream.CopyTo binaryStream
511     binaryStream.SaveToFile path, 2
512     binaryStream.Close
513     stream.Close
End Sub

Private Function Ref(ByVal itemName As String) As Object
517     If itemName = "last" Then
518         Set Ref = lastFeature
    Else
520         Set Ref = refs(itemName)
    End If
End Function

Private Sub Remember(ByVal itemName As String, ByVal feature As Object)
525     Require feature, "Feature API returned no feature"
526     Set lastFeature = feature
527     Set refs(itemName) = feature
    stepLabel = currentIdentity & ": ClearSelection2"
529     doc.ClearSelection2 True
End Sub

Private Function PartDocument(ByVal model As Object) As SldWorks.PartDoc
533     Set PartDocument = model
End Function

Private Function AssemblyDocument(ByVal model As Object) As SldWorks.AssemblyDoc
537     Set AssemblyDocument = model
End Function

Private Sub Pick(ByVal entity As Object, ByVal appendSelection As Boolean, ByVal mark As Long)
    Dim data As Object, topology As SldWorks.Entity, sketchSegment As SldWorks.SketchSegment
    Dim selected As Boolean, before As Long, afterSelect As Long
543     callInputs = callInputs & " append=" & CStr(appendSelection) & " mark=" & CStr(mark)
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
545     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
547     data.Mark = mark
    stepLabel = currentIdentity & ": SketchSegment"
549     If TypeOf entity Is SldWorks.SketchSegment Then
550         Set sketchSegment = entity
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
552         If Not sketchSegment.Select4(appendSelection, data) Then Err.Raise 5, , "Sketch segment selection failed"
    Else
554         Set topology = entity
555         If swMajor >= 34 Then
            ' Baseline BEFORE Select4: round 3 measured it after a Select4 that
            ' returned False yet selected, and the fallback then selected twice.
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
559             before = doc.SelectionManager.GetSelectedObjectCount2(-1)
560             selected = TryTopologySelect(topology, appendSelection, data)
561             afterSelect = before
562             If Not selected Then
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
564                 afterSelect = doc.SelectionManager.GetSelectedObjectCount2(-1)
565                 callInputs = callInputs & " select4=False selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect)
566                 If Select4Grew(appendSelection, before, afterSelect) Then
567                     RecordMitigation "select4-false-but-selected", True
568                     fallbackSuccesses("select4-false-but-selected") = fallbackSuccesses("select4-false-but-selected") + 1
569                     selected = True
                End If
            End If
        Else
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
574             selected = topology.Select4(appendSelection, data)
        End If
576         If Not selected Then
577             If swMajor < 34 Then Err.Raise 5, , "Entity selection failed"
578             RecordMitigation "select4->multiselect2", True
    stepLabel = currentIdentity & ": MultiSelect2" & " " & apiInputs & " " & callInputs
580             If doc.Extension.MultiSelect2(Array(entity), appendSelection, data) <> 1 Then
581                 If Not AppendCountConfirms(appendSelection, before, afterSelect) Then Err.Raise 5, , "Entity selection failed (Select4 and MultiSelect2)"
            End If
583             fallbackSuccesses("select4->multiselect2") = fallbackSuccesses("select4->multiselect2") + 1
        End If
    End If
End Sub

Private Function Select4Grew(ByVal appendSelection As Boolean, ByVal before As Long, ByVal after As Long) As Boolean
    ' Did a Select4 that returned False select anyway? Appending: grew by one.
    ' Replacing: only from an empty selection to one; otherwise fall back.
591     If appendSelection Then
592         Select4Grew = (after = before + 1)
    Else
594         Select4Grew = (before = 0 And after = 1)
    End If
End Function

Private Function AppendCountConfirms(ByVal appendSelection As Boolean, ByVal before As Long, ByVal afterSelect As Long) As Boolean
    ' Revision 34.4.0: an appended MultiSelect2 never returned 1 while the
    ' first, non-appended entity did. Accept it if the selection grew by one
    ' since before Select4.
    Dim after As Long
603     If Not appendSelection Then Exit Function
604     RecordMitigation "multiselect2-append-count", True
605     after = doc.SelectionManager.GetSelectedObjectCount2(-1)
606     callInputs = callInputs & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
607     stepLabel = stepLabel & " selected-before=" & CStr(before) & " after-select4=" & CStr(afterSelect) & " after=" & CStr(after)
608     If after <> before + 1 Then Exit Function
609     fallbackSuccesses("multiselect2-append-count") = fallbackSuccesses("multiselect2-append-count") + 1
610     AppendCountConfirms = True
End Function

Private Function SelectionSummary() As String
    ' What a feature call saw when it returned no feature.
    Dim allMarks As Long, mark0 As Long, mark1 As Long
616     allMarks = doc.SelectionManager.GetSelectedObjectCount2(-1)
617     mark0 = doc.SelectionManager.GetSelectedObjectCount2(0)
618     mark1 = doc.SelectionManager.GetSelectedObjectCount2(1)
619     SelectionSummary = " (selected=" & CStr(allMarks) & " mark0=" & CStr(mark0) & " mark1=" & CStr(mark1) & ")"
End Function

Private Function Geom(ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim bodies As Variant, body As Variant, entities As Variant, entity As Variant
    Dim closeFlag As Variant, normal As Variant, tangent As Variant, curve As Object
    Dim count As Long, distance As Double, length As Double, matches As Boolean
626     callInputs = kind & " point(m)=" & CStr(x) & "," & CStr(y) & "," & CStr(z) & " direction=" & CStr(nx) & "," & CStr(ny) & "," & CStr(nz)
    stepLabel = currentIdentity & ": GetBodies2"
628     bodies = PartDocument(doc).GetBodies2(0, False)
629     If Not IsEmpty(bodies) Then
630         For Each body In bodies
631             If kind = "face" Then
    stepLabel = currentIdentity & ": GetFaces"
633                 entities = body.GetFaces()
            Else
    stepLabel = currentIdentity & ": GetEdges"
636                 entities = body.GetEdges()
            End If
638             If Not IsEmpty(entities) Then
639                 For Each entity In entities
    stepLabel = currentIdentity & ": GetClosestPointOn"
641                     closeFlag = entity.GetClosestPointOn(x, y, z)
642                     distance = (closeFlag(0) - x) ^ 2 + (closeFlag(1) - y) ^ 2 + (closeFlag(2) - z) ^ 2
643                     matches = False
644                     If distance <= 0.0000001 ^ 2 Then
645                         If kind = "face" Then
    stepLabel = currentIdentity & ": Normal"
647                             normal = entity.Normal
648                             If Not IsEmpty(normal) Then matches = (normal(0) - nx) ^ 2 + (normal(1) - ny) ^ 2 + (normal(2) - nz) ^ 2 <= 0.000001 ^ 2
                        Else
    stepLabel = currentIdentity & ": GetCurve"
651                             Set curve = entity.GetCurve()
    stepLabel = currentIdentity & ": Evaluate2"
653                             tangent = curve.Evaluate2(closeFlag(3), 1)
654                             length = Sqr(tangent(3) ^ 2 + tangent(4) ^ 2 + tangent(5) ^ 2)
655                             If length > 0 Then matches = Abs((tangent(3) * nx + tangent(4) * ny + tangent(5) * nz) / length) >= 0.999999
                        End If
                    End If
658                     If matches Then
659                         count = count + 1
660                         Set Geom = entity
                    End If
                Next entity
            End If
        Next body
    End If
666     If count <> 1 Then Err.Raise 5, , "Geometric selector matched " & CStr(count) & " entities"
End Function

Private Sub StartSketch(ByVal plane As String, ByVal face As Object, ByVal offset As Double)
    Dim feature As Object, count As Long, wanted As Long, referencePlane As Object
    stepLabel = currentIdentity & ": ClearSelection2"
672     doc.ClearSelection2 True
673     If Not face Is Nothing Then
674         sketchPlane = "face"
675         Pick face, False, 0
    Else
677         sketchPlane = plane
678         wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
680         Set feature = doc.FirstFeature()
681         Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
683             If feature.GetTypeName2() = "RefPlane" Then
684                 If count = wanted Then Exit Do
685                 count = count + 1
            End If
    stepLabel = currentIdentity & ": GetNextFeature"
688             Set feature = feature.GetNextFeature()
        Loop
690         Require feature, "Principal plane not found"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
692         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
693         If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
695             Set referencePlane = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
696             Require referencePlane, "Reference plane creation failed"
    stepLabel = currentIdentity & ": ClearSelection2"
698             doc.ClearSelection2 True
699             Set feature = NewestFeature()
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
701             If Not feature.Select2(False, 0) Then Err.Raise 5, , "Offset plane selection failed"
        End If
    End If
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
705     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
707     Require doc.SketchManager.ActiveSketch, "Sketch not active after InsertSketch"
End Sub

Private Function InsertComponent(ByVal recipe As String, ByVal itemName As String, ByVal transform As Variant, ByVal grounded As Boolean) As Object
    Dim path As String, model As Object, active As Object, component As Object, errors As Long, warnings As Long
712     path = currentFolder & "\" & recipe & ".sldprt"
    stepLabel = currentIdentity & ": OpenDoc6"
714     Set model = app.OpenDoc6(path, 1, 1, "", errors, warnings)
715     If errors <> 0 Then Err.Raise 5, , "SolidWorks component OpenDoc6 error " & CStr(errors)
716     Require model, "Component unavailable"
    stepLabel = currentIdentity & ": Add"
718     loadedDocs.Add model.GetTitle()
    stepLabel = currentIdentity & ": ActivateDoc3"
720     Set active = app.ActivateDoc3(doc.GetTitle(), False, swRebuildActiveDoc, errors)
721     Require active, "Assembly activation failed"
722     If errors <> 0 Then Err.Raise 5, , "SolidWorks ActivateDoc3 error " & CStr(errors)
    stepLabel = currentIdentity & ": AddComponent5"
724     Set component = AssemblyDocument(doc).AddComponent5(path, 0, "", False, "", 0#, 0#, 0#)
725     Require component, "Component insertion failed"
    stepLabel = currentIdentity & ": Transform2"
727     Set component.Transform2 = app.GetMathUtility().CreateTransform(DoubleValues(transform))
728     Set components(itemName) = component
729     Ground component, grounded
730     Set InsertComponent = component
End Function

Private Sub Ground(ByVal component As Object, ByVal grounded As Boolean)
    stepLabel = currentIdentity & ": ClearSelection2"
735     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
737     If Not component.Select4(False, Nothing, False) Then Err.Raise 5, , "Component selection failed"
738     If grounded Then
    stepLabel = currentIdentity & ": FixComponent"
740         AssemblyDocument(doc).FixComponent
    Else
    stepLabel = currentIdentity & ": UnfixComponent"
743         AssemblyDocument(doc).UnfixComponent
    End If
End Sub

Private Function ComponentGeom(ByVal componentName As String, ByVal kind As String, ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal nx As Double, ByVal ny As Double, ByVal nz As Double) As Object
    Dim assemblyDoc As Object, component As Object, entity As Object, message As String
749     Set assemblyDoc = doc
750     On Error GoTo Failed
751     Set component = components(componentName)
    stepLabel = currentIdentity & ": GetModelDoc2"
753     Set doc = component.GetModelDoc2()
754     Require doc, "Component model is not loaded"
755     Set entity = Geom(kind, x, y, z, nx, ny, nz)
756     Set doc = assemblyDoc
    stepLabel = currentIdentity & ": GetCorrespondingEntity"
758     Set ComponentGeom = component.GetCorrespondingEntity(entity)
759     Require ComponentGeom, "Component entity mapping failed"
760     Exit Function
Failed:
762     message = "(line " & CStr(Erl) & "): " & Err.Description
763     Set doc = assemblyDoc
764     Err.Raise 5, , message
End Function

Private Function CreateMate(ByVal kind As Long, ByVal alignment As Long, ByVal flip As Boolean, ByVal distance As Double, ByVal upper As Double, ByVal lower As Double, ByVal numerator As Double, ByVal denominator As Double, ByVal angle As Double, ByVal angleUpper As Double, ByVal angleLower As Double, ByVal positioning As Boolean, ByVal lockRotation As Boolean, ByVal widthValue As Long) As Object
    Dim errors As Long
    stepLabel = currentIdentity & ": AddMate5"
770     Set CreateMate = AssemblyDocument(doc).AddMate5(kind, alignment, flip, distance, upper, lower, numerator, denominator, angle, angleUpper, angleLower, positioning, lockRotation, widthValue, errors)
771     If errors <> 0 Then Err.Raise 5, , "SolidWorks AddMate5 error " & CStr(errors)
772     Require CreateMate, "Mate API returned no mate"
End Function

Private Function ReferencePlane(ByVal plane As String, ByVal offset As Double) As Object
    Dim feature As Object, count As Long, wanted As Long
777     wanted = InStr(1, "XY XZ YZ", plane, vbBinaryCompare) \ 3
    stepLabel = currentIdentity & ": FirstFeature"
779     Set feature = doc.FirstFeature()
780     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
782         If feature.GetTypeName2() = "RefPlane" Then
783             If count = wanted Then Exit Do
784             count = count + 1
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
787         Set feature = feature.GetNextFeature()
    Loop
789     Require feature, "Principal plane missing"
    stepLabel = currentIdentity & ": ClearSelection2"
791     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
793     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Plane selection failed"
794     If offset <> 0 Then
    stepLabel = currentIdentity & ": InsertRefPlane"
796         Set feature = doc.FeatureManager.InsertRefPlane(8, offset, 0, 0, 0, 0)
797         Require feature, "Reference plane failed"
798         Set feature = NewestFeature()
    End If
800     Require feature, "Reference plane failed"
801     Set ReferencePlane = feature
End Function

Private Function WorldAxis(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Object
    Dim segment As Object
    stepLabel = currentIdentity & ": ClearSelection2"
807     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
809     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
811     Set segment = doc.SketchManager.CreateLine(0#, 0#, 0#, x * 0.01, y * 0.01, z * 0.01)
812     Require segment, "Axis line failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
814     segment.ConstructionGeometry = True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
816     doc.SketchManager.Insert3DSketch True
    stepLabel = currentIdentity & ": ClearSelection2"
818     doc.ClearSelection2 True
819     Pick segment, False, 0
    stepLabel = currentIdentity & ": InsertAxis2"
821     If Not doc.InsertAxis2(True) Then Err.Raise 5, , "Reference axis failed"
822     Set WorldAxis = NewestFeature()
823     Require WorldAxis, "Reference axis missing"
End Function

Private Function EndpointRadii(ByVal edge As Object, ByVal startPoint As Variant, ByVal startRadius As Double, ByVal endPoint As Variant, ByVal endRadius As Double) As Variant
    Dim vertices As Variant, vertex As Object, point As Variant, radii(1) As Double, i As Long
    stepLabel = currentIdentity & ": GetStartVertex"
829     Set vertex = edge.GetStartVertex()
830     Require vertex, "Variable fillet start vertex missing"
    stepLabel = currentIdentity & ": GetPoint"
832     point = vertex.GetPoint()
    stepLabel = currentIdentity & ": GetStartVertex"
834     vertices = Array(edge.GetStartVertex(), edge.GetEndVertex())
835     For i = 0 To 1
836         Set vertex = vertices(i)
837         Require vertex, "Variable fillet endpoint missing"
    stepLabel = currentIdentity & ": GetPoint"
839         point = vertex.GetPoint()
840         If PointDistance(point, startPoint) <= 0.0000001 Then
841             radii(i) = startRadius
        ElseIf PointDistance(point, endPoint) <= 0.0000001 Then
843             radii(i) = endRadius
        Else
845             Err.Raise 5, , "Variable fillet radius position must match an edge endpoint"
        End If
    Next i
848     If PointDistance(startPoint, endPoint) <= 0.0000001 Then Err.Raise 5, , "Variable fillet needs distinct endpoints"
849     EndpointRadii = radii
End Function

Private Function PointDistance(ByVal a As Variant, ByVal b As Variant) As Double
853     PointDistance = Sqr((a(0)-b(0))^2 + (a(1)-b(1))^2 + (a(2)-b(2))^2)
End Function

Private Sub HolePosition(ByVal face As Object, ByVal point As Variant, ByVal normal As Variant, ByVal appendSelection As Boolean)
    Dim closeFlag As Variant
    stepLabel = currentIdentity & ": GetClosestPointOn"
859     closeFlag = face.GetClosestPointOn(point(0), point(1), point(2))
860     If PointDistance(closeFlag, point) > 0.0000001 Then Err.Raise 5, , "Hole position is not on support face"
    stepLabel = currentIdentity & ": SelectByRay" & " " & apiInputs & " " & callInputs
862     If Not doc.Extension.SelectByRay(point(0)+normal(0)*0.000001, point(1)+normal(1)*0.000001, point(2)+normal(2)*0.000001, -normal(0), -normal(1), -normal(2), 0.0000001, 2, appendSelection, 0, 0) Then Err.Raise 5, , "Hole position selection failed"
End Sub

Private Function DoubleValues(ByVal values As Variant) As Variant
    Dim result() As Double, i As Long
867     ReDim result(LBound(values) To UBound(values))
868     For i = LBound(values) To UBound(values)
869         result(i) = CDbl(values(i))
    Next i
871     DoubleValues = result
End Function

Private Function LocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    Dim point As Object, coordinates(2) As Double, values As Variant, sketchTransform As Object
876     coordinates(0) = x: coordinates(1) = y: coordinates(2) = z
    stepLabel = currentIdentity & ": CreatePoint" & " " & apiInputs & " " & callInputs
878     Set point = app.GetMathUtility().CreatePoint(coordinates)
879     Require point, "Math point creation failed"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
881     Set sketchTransform = doc.SketchManager.ActiveSketch.ModelToSketchTransform
    stepLabel = currentIdentity & ": MultiplyTransform" & " " & apiInputs & " " & callInputs
883     Set point = point.MultiplyTransform(sketchTransform)
884     Require point, "Math point transform failed"
885     If swMajor >= 34 Then
        ' Own the coordinates before another COM math call; do not retain its array.
    stepLabel = currentIdentity & ": ArrayData"
888         values = point.ArrayData
889         RecordMitigation "arraydata-copy-always"
890         If CDbl(values(0)) = 0# And CDbl(values(1)) = 0# And CDbl(values(2)) = 0# And (x <> 0# Or y <> 0# Or z <> 0#) Then
891             LocalPoint = RecoverLocalPoint(x, y, z, sketchTransform)
        Else
893             LocalPoint = CheckedLocalPoint(x, y, z, values, sketchTransform)
        End If
    Else
    stepLabel = currentIdentity & ": ArrayData"
897         LocalPoint = point.ArrayData
    End If
End Function

Private Function CheckedLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal values As Variant, ByVal sketchTransform As Object) As Variant
    ' Round 3 on revision 34.4.0: P09's sketch on the +Y end face built its boss
    ' centred at z = 0 instead of z = 5 (STEP bbox z from -2.5) with no zero
    ' detected, so a partly wrong transformed point gets past the all-zero test.
    ' The matrix path was right for all 28 recovered points, so cross-check
    ' every point against it and trust the matrix when they disagree.
    Dim matrix As Variant, localValues As Variant
908     CheckedLocalPoint = Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))
909     matrix = TransformValues(sketchTransform)
910     If Not MatrixUsable(matrix) Then Exit Function
911     localValues = MatrixPoint(matrix, x, y, z)
912     If Sqr((localValues(0) - CDbl(values(0))) ^ 2 + (localValues(1) - CDbl(values(1))) ^ 2) <= 0.000000001 Then Exit Function
913     RecordMitigation "localpoint-arraydata-mismatch"
914     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-arraydata-mismatch model(m)=" & NumberList(Array(x, y, z)) & _
        " plane=" & sketchPlane & " arraydata=" & NumberList(Array(CDbl(values(0)), CDbl(values(1)), CDbl(values(2)))) & _
        " matrix-result=" & NumberList(localValues) & " matrix=" & NumberList(matrix)
917     CheckedLocalPoint = localValues
End Function

Private Function RecoverLocalPoint(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal sketchTransform As Object) As Variant
    ' Revision 34.4.0 returned (0,0,0) for every transformed sketch point. A
    ' non-zero model point maps to exactly zero only at the sketch origin.
    ' Otherwise use the transform's own matrix, then the exact default-plane
    ' mapping; never draw a face sketch at its origin.
    Dim mapped As Variant, matrix As Variant, localValues As Variant, planar As Boolean, note As String
926     planar = (sketchPlane = "XY" Or sketchPlane = "XZ" Or sketchPlane = "YZ")
927     If planar Then
928         mapped = PlaneMap(x, y, z)
929         If Abs(mapped(0)) <= 0.000000000001 And Abs(mapped(1)) <= 0.000000000001 Then
930             RecoverLocalPoint = mapped
931             Exit Function
        End If
    End If
934     RecordMitigation "localpoint-zero-detected"
935     note = "model(m)=" & NumberList(Array(x, y, z)) & " plane=" & sketchPlane
936     If Not sketchTransform Is Nothing Then matrix = TransformValues(sketchTransform)
937     If Not matrixLogged Then
938         If IsArray(matrix) Then
939             note = note & " matrix=" & NumberList(matrix)
        Else
941             note = note & " matrix=unavailable"
        End If
943         matrixLogged = True
    End If
945     If MatrixUsable(matrix) Then
946         localValues = MatrixPoint(matrix, x, y, z)
947         If planar Then
948             If Sqr((localValues(0) - mapped(0)) ^ 2 + (localValues(1) - mapped(1)) ^ 2) > 0.000000001 Then
949                 RecordMitigation "localpoint-matrix-mismatch"
950                 note = note & " matrix-result=" & NumberList(localValues) & " planemap=" & NumberList(mapped)
951                 localValues = Empty
            End If
        End If
954         If IsArray(localValues) Then
955             RecordMitigation "localpoint-matrix"
956             AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-matrix " & note
957             RecoverLocalPoint = localValues
958             Exit Function
        End If
    End If
961     If planar Then
962         RecordMitigation "localpoint-planemap"
963         AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-planemap " & note
964         RecoverLocalPoint = mapped
965         Exit Function
    End If
967     AppendLog currentFolder, currentIdentity, "LocalPoint", 0, 0, "localpoint-refused " & note
968     Err.Raise 5, , "Sketch on a model face: SolidWorks returned (0,0,0) sketch coordinates for model point " & _
        NumberList(Array(x, y, z)) & " m and its ModelToSketchTransform matrix is unusable; refusing to draw at the sketch origin"
End Function

Private Function TransformValues(ByVal sketchTransform As Object) As Variant
    ' A failing getter is the same evidence as an unusable matrix.
974     On Error GoTo Failed
975     TransformValues = sketchTransform.ArrayData
976     Exit Function
Failed:
978     TransformValues = Empty
End Function

Private Function PlaneMap(ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Sketch (x, y) on a default plane or a plane offset from it: XY = Front
    ' (x=X, y=Y), XZ = Top (x=X, y=-Z), YZ = Right (x=-Z, y=Y). Sketch z is 0.
984     Select Case sketchPlane
        Case "XY": PlaneMap = Array(x, y, 0#)
        Case "XZ": PlaneMap = Array(x, -z, 0#)
        Case "YZ": PlaneMap = Array(-z, y, 0#)
    End Select
End Function

Private Function MatrixUsable(ByVal matrix As Variant) As Boolean
    ' IMathTransform.ArrayData: rotation 0-8, translation 9-11, scale 12.
    Dim i As Long, j As Long, k As Long, first As Long, dot As Double, expected As Double
994     If Not IsArray(matrix) Then Exit Function
995     first = LBound(matrix)
996     If UBound(matrix) - first < 12 Then Exit Function
997     For i = 0 To 12
998         If Not IsNumeric(matrix(first + i)) Then Exit Function
    Next i
1000     For i = 0 To 2
1001         For j = 0 To 2
1002             dot = 0#
1003             For k = 0 To 2
1004                 dot = dot + CDbl(matrix(first + 3 * i + k)) * CDbl(matrix(first + 3 * j + k))
            Next k
1006             expected = 0#
1007             If i = j Then expected = 1#
1008             If Abs(dot - expected) > 0.000001 Then Exit Function
        Next j
    Next i
1011     MatrixUsable = Abs(CDbl(matrix(first + 12))) > 0.000000001
End Function

Private Function MatrixPoint(ByVal matrix As Variant, ByVal x As Double, ByVal y As Double, ByVal z As Double) As Variant
    ' Row-vector convention: local = (p x R) * scale + translation.
    Dim first As Long, scaleFactor As Double, result(2) As Double, j As Long
1017     first = LBound(matrix)
1018     scaleFactor = CDbl(matrix(first + 12))
1019     For j = 0 To 2
1020         result(j) = (x * CDbl(matrix(first + j)) + y * CDbl(matrix(first + 3 + j)) + z * CDbl(matrix(first + 6 + j))) * scaleFactor + CDbl(matrix(first + 9 + j))
    Next j
1022     MatrixPoint = Array(result(0), result(1), result(2))
End Function

Private Function NumberList(ByVal values As Variant) As String
    Dim i As Long, text As String
1027     For i = LBound(values) To UBound(values)
1028         If i > LBound(values) Then text = text & ","
1029         text = text & Replace(CStr(values(i)), ",", ".")
    Next i
1031     NumberList = text
End Function

Private Sub BeginEntity()
1035     If swMajor < 34 Then Exit Sub
1036     oldAddToDB = doc.SketchManager.AddToDB
1037     entityModeSaved = True
1038     doc.SketchManager.AddToDB = True
1039     RecordMitigation "addtodb-always"
1040     callInputs = callInputs & " AddToDB=True previous=" & CStr(oldAddToDB)
End Sub

Private Sub EndEntity()
1044     If Not entityModeSaved Then Exit Sub
1045     doc.SketchManager.AddToDB = oldAddToDB
1046     entityModeSaved = False
End Sub

Private Sub Dimension(ByVal segment As Object, ByVal size As Double, ByVal x As Double, ByVal y As Double, ByVal z As Double)
    Dim display As Object, value As Object
    stepLabel = currentIdentity & ": ClearSelection2"
1052     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
1054     If Not segment.Select4(False, Nothing) Then Err.Raise 5, , "Dimension selection failed"
    stepLabel = currentIdentity & ": AddDimension2"
1056     Set display = doc.AddDimension2(x, y, z)
1057     Require display, "Dimension creation failed"
    stepLabel = currentIdentity & ": GetDimension2"
1059     Set value = display.GetDimension2(0)
1060     Require value, "Dimension value unavailable"
    stepLabel = currentIdentity & ": SystemValue"
1062     value.SystemValue = size
End Sub

Private Function NewestFeature() As Object
    ' A sheet-metal part keeps Flat-Pattern last and inserts features above it.
    Dim feature As Object
    stepLabel = currentIdentity & ": FeatureByPositionReverse"
1069     Set feature = doc.FeatureByPositionReverse(0)
1070     If Not feature Is Nothing Then
    stepLabel = currentIdentity & ": GetTypeName2"
1072         If feature.GetTypeName2() = "FlatPattern" Then Set feature = doc.FeatureByPositionReverse(1)
    End If
1074     Set NewestFeature = feature
End Function

Private Function FindFeature(ByVal wanted As String) As Object
    Dim feature As Object
    stepLabel = currentIdentity & ": FirstFeature"
1080     Set feature = doc.FirstFeature()
1081     Do While Not feature Is Nothing
    stepLabel = currentIdentity & ": GetTypeName2"
1083         If feature.GetTypeName2() = wanted Then
1084             Set FindFeature = feature
1085             Exit Function
        End If
    stepLabel = currentIdentity & ": GetNextFeature"
1088         Set feature = feature.GetNextFeature()
    Loop
End Function

Private Function SolidBodies() As Variant
    stepLabel = currentIdentity & ": GetBodies2"
1094     SolidBodies = PartDocument(doc).GetBodies2(swSolidBody, False)
1095     If IsEmpty(SolidBodies) Then Err.Raise 5, , "No solid body to check"
End Function

Private Function MeasuredVolume() As Double
    ' mm3. IBody2.GetMassProperties: index 3 is a solid body's volume (m3).
    Dim bodies As Variant, body As Variant, properties As Variant, total As Double
1101     bodies = SolidBodies()
1102     For Each body In bodies
    stepLabel = currentIdentity & ": GetMassProperties"
1104         properties = body.GetMassProperties(1#)
1105         total = total + CDbl(properties(LBound(properties) + 3))
    Next body
1107     MeasuredVolume = total * 1000000000#
End Function

Private Function MeasuredExtreme(ByVal axisIndex As Long, ByVal side As Long) As Double
    ' mm. Exact extreme of all solid bodies along +/- a world axis.
    Dim bodies As Variant, body As Variant, direction(2) As Double
    Dim ox As Double, oy As Double, oz As Double, value As Double, first As Boolean
1114     direction(axisIndex) = side
1115     bodies = SolidBodies()
1116     first = True
1117     For Each body In bodies
    stepLabel = currentIdentity & ": GetExtremePoint"
1119         If Not body.GetExtremePoint(direction(0), direction(1), direction(2), ox, oy, oz) Then Err.Raise 5, , "GetExtremePoint found no point along axis " & CStr(axisIndex) & " side " & CStr(side)
1120         Select Case axisIndex
            Case 0: value = ox * 1000#
            Case 1: value = oy * 1000#
            Case Else: value = oz * 1000#
        End Select
1125         If first Or value * side > MeasuredExtreme * side Then MeasuredExtreme = value
1126         first = False
    Next body
End Function

Private Sub ExpectVolume(ByVal expected As Double)
    Dim measured As Double, tolerance As Double
1132     measured = MeasuredVolume()
1133     tolerance = 0.0001 * Abs(expected)
1134     If tolerance < 0.05 Then tolerance = 0.05
1135     checkReport = checkReport & " volume=" & NumberList(Array(measured))
1136     If Abs(measured - expected) > tolerance Then checkFailures = checkFailures & "; volume " & NumberList(Array(measured)) & " mm3, expected " & NumberList(Array(expected)) & " (tolerance " & NumberList(Array(tolerance)) & ")"
End Sub

Private Sub ExpectBound(ByVal axisIndex As Long, ByVal side As Long, ByVal expected As Double)
    Dim measured As Double, label As String
1141     measured = MeasuredExtreme(axisIndex, side)
1142     label = IIf(side < 0, "min ", "max ") & Mid$("XYZ", axisIndex + 1, 1)
1143     checkReport = checkReport & " " & Replace(label, " ", "") & "=" & NumberList(Array(measured))
1144     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; bbox " & label & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSize(ByVal axisIndex As Long, ByVal expected As Double)
    Dim measured As Double
1149     measured = MeasuredExtreme(axisIndex, 1) - MeasuredExtreme(axisIndex, -1)
1150     checkReport = checkReport & " size" & Mid$("XYZ", axisIndex + 1, 1) & "=" & NumberList(Array(measured))
1151     If Abs(measured - expected) > 0.01 Then checkFailures = checkFailures & "; size " & Mid$("XYZ", axisIndex + 1, 1) & " " & NumberList(Array(measured)) & " mm, expected " & NumberList(Array(expected))
End Sub

Private Sub ExpectSheet(ByVal key As String, ByVal expected As Double)
    Dim feature As Object, sheetData As Object, allowance As Object, measured As Double
1156     Set feature = FindFeature("SheetMetal")
1157     Require feature, "No Sheet-Metal feature in the part"
    stepLabel = currentIdentity & ": GetDefinition"
1159     Set sheetData = feature.GetDefinition()
1160     Require sheetData, "Sheet-Metal feature data unavailable"
1161     Select Case key
        Case "thickness": measured = sheetData.Thickness * 1000#
        Case "bend_radius": measured = sheetData.BendRadius * 1000#
        Case Else
    stepLabel = currentIdentity & ": GetCustomBendAllowance"
1166             Set allowance = sheetData.GetCustomBendAllowance()
1167             Require allowance, "Sheet-Metal bend allowance unavailable"
    stepLabel = currentIdentity & ": Type"
1169             If allowance.Type <> swBendAllowanceKFactor Then checkFailures = checkFailures & "; bend allowance type " & CStr(allowance.Type) & ", expected K-factor (" & CStr(swBendAllowanceKFactor) & ")"
    stepLabel = currentIdentity & ": KFactor"
1171             measured = allowance.KFactor
    End Select
1173     checkReport = checkReport & " " & key & "=" & NumberList(Array(measured))
1174     If Abs(measured - expected) > 0.0001 Then checkFailures = checkFailures & "; sheet " & key & " " & NumberList(Array(measured)) & ", expected " & NumberList(Array(expected))
End Sub

Private Sub FinishChecks()
1178     If Len(checkFailures) > 0 Then Err.Raise 5, , "Result differs from expect.json:" & Mid$(checkFailures, 2)
1179     If Len(checkReport) > 0 Then AppendLog currentFolder, currentIdentity, "expect check", 0, 0, Trim$(checkReport)
End Sub

Private Function BaseFlange(ByVal thickness As Double, ByVal radius As Double, ByVal kFactor As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal planeOffset As Double) As Object
    ' thickness, radius and planeOffset in metres. Thickness must lie on the
    ' requested side of the sketch plane; ThickenDir's sense is not documented,
    ' so a wrong side is undone once and rebuilt with ThickenDir reversed.
    Dim profileFeature As Object, allowance As Object, feature As Object, attempt As Long
    Dim reverseSide As Boolean, near As Double, far As Double, origin As Double, depth As Double, wrong As Boolean
1188     Set profileFeature = lastFeature
1189     Require profileFeature, "Base flange profileFeature sketch missing"
1190     origin = planeOffset * 1000#
1191     depth = thickness * 1000#
1192     For attempt = 0 To 1
    stepLabel = currentIdentity & ": CreateCustomBendAllowance" & " " & apiInputs & " " & callInputs
1194         Set allowance = doc.FeatureManager.CreateCustomBendAllowance()
1195         Require allowance, "CreateCustomBendAllowance returned nothing"
    stepLabel = currentIdentity & ": Type"
1197         allowance.Type = swBendAllowanceKFactor
    stepLabel = currentIdentity & ": KFactor"
1199         allowance.KFactor = kFactor
    stepLabel = currentIdentity & ": ClearSelection2"
1201         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1203         If Not profileFeature.Select2(False, 0) Then Err.Raise 5, , "Base flange profileFeature selection failed"
1204         callInputs = "Thickness(m)=" & NumberList(Array(thickness)) & " ThickenDir=" & CStr(reverseSide) & " Radius(m)=" & NumberList(Array(radius)) & " KFactor=" & NumberList(Array(kFactor))
    stepLabel = currentIdentity & ": InsertSheetMetalBaseFlange2"
1206         Set feature = doc.FeatureManager.InsertSheetMetalBaseFlange2(thickness, reverseSide, radius, 0.01, 0.01, False, 0, 0, 0, allowance, False, swSheetMetalReliefRectangular, thickness * 0.5, thickness * 0.5, 0.5, True, True, True, True)
1207         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalBaseFlange2 returned no feature: " & callInputs
1208         near = MeasuredExtreme(axisIndex, -side)
1209         far = MeasuredExtreme(axisIndex, side)
1210         If Abs(near - origin) <= 0.001 And Abs(far - (origin + side * depth)) <= 0.001 Then Exit For
1211         wrong = Abs(far - origin) <= 0.001 And Abs(near - (origin - side * depth)) <= 0.001
1212         If attempt = 1 Or Not wrong Then Err.Raise 5, , "Base flange thickness is not on the requested side of its sketch: extent " & NumberList(Array(near, far)) & " mm, sketch plane at " & NumberList(Array(origin)) & " mm (" & callInputs & ")"
1213         RecordMitigation "baseflange-thicken-reverse", True, True
    stepLabel = currentIdentity & ": EditUndo2"
1215         doc.EditUndo2 1
1216         If Not FindFeature("SheetMetal") Is Nothing Then Err.Raise 5, , "EditUndo2 did not remove the base flange built on the wrong side (" & callInputs & ")"
1217         reverseSide = True
    Next attempt
1219     If reverseSide Then fallbackSuccesses("baseflange-thicken-reverse") = fallbackSuccesses("baseflange-thicken-reverse") + 1
1220     AppendLog currentFolder, currentIdentity, "option", 0, 0, "base flange: corner_relief and corner_gap have no Sheet-Metal setting in SolidWorks; they belong to Corner Relief features and a flat base flange has no corners"
1221     Set BaseFlange = feature
End Function

Private Function EdgeFlange(ByVal edge As Object, ByVal angle As Double, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long, ByVal spanStart As Variant, ByVal spanEnd As Variant, ByVal dimType As Long, ByVal positionType As Long, ByVal radius As Double, ByVal reliefMode As Long, ByVal reliefType As Long, ByVal reliefWidth As Double, ByVal reliefDepth As Double) As Object
    ' Lengths in metres, angle in radians. spanStart/spanEnd are model points of
    ' a part-width flange, or Empty for the whole edge.
    Dim sketchFeature As Object, profileSketch As Object, matrix As Variant, segments As Variant, profileLine As SldWorks.SketchLine
    Dim startPoint As Object, endPoint As Object, pa As Variant, pb As Variant, offsets As Variant
    Dim corners(4, 1) As Double, count As Long, i As Long, segment As Object
    Dim flangeData As Object, edges(0) As Object, sketches(0) As Object, edgeList As Variant, sketchList As Variant
    Dim result As Long, feature As Object
1232     callInputs = "DAngle(rad)=" & NumberList(Array(angle)) & " FlipDir=False"
    stepLabel = currentIdentity & ": InsertSketchForEdgeFlange" & " " & apiInputs & " " & callInputs
1234     Set sketchFeature = doc.InsertSketchForEdgeFlange(edge, angle, False)
1235     Require sketchFeature, "InsertSketchForEdgeFlange returned no sketch: " & callInputs
    stepLabel = currentIdentity & ": ClearSelection2"
1237     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1239     If Not sketchFeature.Select2(False, 0) Then Err.Raise 5, , "Edge flange sketch selection failed"
    stepLabel = currentIdentity & ": EditSketch"
1241     doc.EditSketch
    stepLabel = currentIdentity & ": ActiveSketch" & " " & apiInputs & " " & callInputs
1243     Set profileSketch = doc.SketchManager.ActiveSketch
1244     Require profileSketch, "Edge flange profileSketch sketch is not active"
    stepLabel = currentIdentity & ": ModelToSketchTransform"
1246     matrix = TransformValues(profileSketch.ModelToSketchTransform)
1247     If Not MatrixUsable(matrix) Then Err.Raise 5, , "Edge flange profileSketch sketch: ModelToSketchTransform matrix unusable"
1248     If IsArray(spanStart) Then
1249         pa = MatrixPoint(matrix, spanStart(0), spanStart(1), spanStart(2))
1250         pb = MatrixPoint(matrix, spanEnd(0), spanEnd(1), spanEnd(2))
1251         count = 5
    Else
        ' The API Help's edge-flange example: convert the edge, then draw the other sides.
    stepLabel = currentIdentity & ": ClearSelection2"
1255         doc.ClearSelection2 True
1256         Pick edge, False, 0
    stepLabel = currentIdentity & ": SketchUseEdge3"
1258         If Not doc.SketchManager.SketchUseEdge3(False, False) Then Err.Raise 5, , "SketchUseEdge3 did not convert the flange edge"
    stepLabel = currentIdentity & ": GetSketchSegments"
1260         segments = profileSketch.GetSketchSegments()
1261         If Not IsArray(segments) Then Err.Raise 5, , "Converted flange edge missing from the profileSketch sketch"
1262         Set profileLine = segments(LBound(segments))
    stepLabel = currentIdentity & ": GetStartPoint2"
1264         Set startPoint = profileLine.GetStartPoint2()
    stepLabel = currentIdentity & ": GetEndPoint2"
1266         Set endPoint = profileLine.GetEndPoint2()
1267         Require startPoint, "Converted flange edge has no start point"
1268         Require endPoint, "Converted flange edge has no end point"
    stepLabel = currentIdentity & ": X"
1270         pa = Array(startPoint.X, startPoint.Y, 0#)
    stepLabel = currentIdentity & ": X"
1272         pb = Array(endPoint.X, endPoint.Y, 0#)
1273         count = 4
    End If
1275     offsets = ProfileOffset(matrix, pa, pb, height, axisIndex, side)
1276     corners(0, 0) = pa(0): corners(0, 1) = pa(1)
1277     corners(1, 0) = pa(0) + offsets(0): corners(1, 1) = pa(1) + offsets(1)
1278     corners(2, 0) = pb(0) + offsets(0): corners(2, 1) = pb(1) + offsets(1)
1279     corners(3, 0) = pb(0): corners(3, 1) = pb(1)
1280     corners(4, 0) = pa(0): corners(4, 1) = pa(1)
1281     For i = 0 To count - 2
1282         callInputs = "coordinates(m)=" & NumberList(Array(corners(i, 0), corners(i, 1), corners(i + 1, 0), corners(i + 1, 1)))
1283         BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
1285         Set segment = doc.SketchManager.CreateLine(corners(i, 0), corners(i, 1), 0#, corners(i + 1, 0), corners(i + 1, 1), 0#)
1286         EndEntity
1287         Require segment, "Edge flange profileSketch line failed"
    Next i
    stepLabel = currentIdentity & ": ClearSelection2"
1290     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
1292     doc.SketchManager.InsertSketch True
    stepLabel = currentIdentity & ": CreateDefinition" & " " & apiInputs & " " & callInputs
1294     Set flangeData = doc.FeatureManager.CreateDefinition(swFmEdgeFlange)
1295     Require flangeData, "CreateDefinition(swFmEdgeFlange) returned nothing"
1296     Set edges(0) = edge
1297     Set sketches(0) = profileSketch
1298     edgeList = edges
1299     sketchList = sketches
    stepLabel = currentIdentity & ": AddEdges"
1301     result = flangeData.AddEdges(edgeList, sketchList)
1302     If result <> 0 Then Err.Raise 5, , "IEdgeFlangeFeatureData.AddEdges returned swEdgeFlangeError_e " & CStr(result)
    stepLabel = currentIdentity & ": BendAngle"
1304     flangeData.BendAngle = angle
    stepLabel = currentIdentity & ": OffsetType"
1306     flangeData.OffsetType = swFlangeOffsetBlind
    stepLabel = currentIdentity & ": OffsetDistance"
1308     flangeData.OffsetDistance = height
    stepLabel = currentIdentity & ": OffsetDimType"
1310     flangeData.OffsetDimType = dimType
    stepLabel = currentIdentity & ": PositionType"
1312     flangeData.PositionType = positionType
    stepLabel = currentIdentity & ": UsePositionOffset"
1314     flangeData.UsePositionOffset = False
    stepLabel = currentIdentity & ": UseDefaultBendAllowance"
1316     flangeData.UseDefaultBendAllowance = True
    stepLabel = currentIdentity & ": UseDefaultBendRadius"
1318     flangeData.UseDefaultBendRadius = (radius <= 0#)
    stepLabel = currentIdentity & ": BendRadius"
1320     If radius > 0# Then flangeData.BendRadius = radius
    stepLabel = currentIdentity & ": UseDefaultBendRelief"
1322     flangeData.UseDefaultBendRelief = (reliefMode = 0)
1323     If reliefMode <> 0 Then
    stepLabel = currentIdentity & ": AutoReliefType"
1325         flangeData.AutoReliefType = reliefType
    stepLabel = currentIdentity & ": UseReliefRatio"
1327         flangeData.UseReliefRatio = (reliefMode = 1)
1328         If reliefMode = 1 Then
    stepLabel = currentIdentity & ": ReliefRatio"
1330             flangeData.ReliefRatio = 0.5
        Else
    stepLabel = currentIdentity & ": ReliefWidth"
1333             flangeData.ReliefWidth = reliefWidth
    stepLabel = currentIdentity & ": ReliefDepth"
1335             flangeData.ReliefDepth = reliefDepth
        End If
    End If
1338     callInputs = "OffsetDistance(m)=" & NumberList(Array(height)) & " BendAngle(rad)=" & NumberList(Array(angle)) & " OffsetDimType=" & CStr(dimType) & " PositionType=" & CStr(positionType) & " radius(m)=" & NumberList(Array(radius)) & " relief=" & NumberList(Array(reliefMode, reliefType, reliefWidth, reliefDepth))
    stepLabel = currentIdentity & ": CreateFeature" & " " & apiInputs & " " & callInputs
1340     Set feature = doc.FeatureManager.CreateFeature(flangeData)
1341     If feature Is Nothing Then Err.Raise 5, , "CreateFeature(edge flange) returned no feature: " & callInputs
    stepLabel = currentIdentity & ": GetTypeName2"
1343     If feature.GetTypeName2() <> "EdgeFlange" Then Err.Raise 5, , "CreateFeature(edge flange) returned a " & feature.GetTypeName2() & " feature"
1344     If dimType <> swFlangeDimTypeOuterVirtualSharp Or positionType <> swFlangePositionTypeMaterialInside Then
1345         AppendLog currentFolder, currentIdentity, "option", 0, 0, "flange option chosen: length to the " & IIf(dimType = swFlangeDimTypeInnerVirtualSharp, "inner", "outer") & " virtual sharp, position material " & IIf(positionType = swFlangePositionTypeMaterialOutside, "outside", "inside")
    End If
1347     Set EdgeFlange = feature
End Function

Private Function FlangeSpan(ByVal edge As Object, ByVal kind As String, ByVal corner As Variant, ByVal firstValue As Double, ByVal secondValue As Double) As Variant
    ' Model end points (m) of a part-width flange. "width": firstValue from the
    ' given corner, secondValue wide. "offset": firstValue from the end with the
    ' lower coordinate along the edge, secondValue from the other end.
    Dim a As Variant, b As Variant, swap As Variant, length As Double, unit(2) As Double
    Dim startAt As Double, endAt As Double, i As Long, k As Long, startPoint(2) As Double, endPoint(2) As Double
    stepLabel = currentIdentity & ": GetPoint"
1357     a = edge.GetStartVertex().GetPoint()
    stepLabel = currentIdentity & ": GetPoint"
1359     b = edge.GetEndVertex().GetPoint()
1360     length = PointDistance(a, b)
1361     If kind = "width" Then
1362         If PointDistance(corner, b) < 0.000000001 Then
1363             swap = a: a = b: b = swap
        ElseIf PointDistance(corner, a) >= 0.000000001 Then
1365             Err.Raise 5, , "Flange width: from_corner is not an end of the flange edge"
        End If
1367         startAt = firstValue: endAt = firstValue + secondValue
    Else
1369         k = 0
1370         For i = 1 To 2
1371             If Abs(b(i) - a(i)) > Abs(b(k) - a(k)) Then k = i
        Next i
1373         If b(k) < a(k) Then
1374             swap = a: a = b: b = swap
        End If
1376         startAt = firstValue: endAt = length - secondValue
    End If
1378     If startAt < 0 Or endAt <= startAt Or endAt > length + 0.000000001 Then Err.Raise 5, , "Flange width: span " & NumberList(Array(startAt, endAt)) & " m is outside the " & NumberList(Array(length)) & " m edge"
1379     For i = 0 To 2
1380         unit(i) = (b(i) - a(i)) / length
1381         startPoint(i) = a(i) + unit(i) * startAt
1382         endPoint(i) = a(i) + unit(i) * endAt
    Next i
1384     FlangeSpan = Array(Array(startPoint(0), startPoint(1), startPoint(2)), Array(endPoint(0), endPoint(1), endPoint(2)))
End Function

Private Function ProfileOffset(ByVal matrix As Variant, ByVal pa As Variant, ByVal pb As Variant, ByVal height As Double, ByVal axisIndex As Long, ByVal side As Long) As Variant
    ' A sketch vector (u, v) is the model vector u * column 0 + v * column 1 of
    ' the transform's rotation; take the perpendicular of pa-pb along the axis.
    Dim first As Long, du As Double, dv As Double, length As Double, nu As Double, nv As Double, component As Double
1391     first = LBound(matrix)
1392     du = pb(0) - pa(0): dv = pb(1) - pa(1)
1393     length = Sqr(du * du + dv * dv)
1394     If length < 0.000000001 Then Err.Raise 5, , "Edge flange base line has zero length in the profile sketch"
1395     nu = -dv / length: nv = du / length
1396     component = nu * CDbl(matrix(first + 3 * axisIndex)) + nv * CDbl(matrix(first + 3 * axisIndex + 1))
1397     If component * side < 0 Then
1398         nu = -nu: nv = -nv: component = -component
    End If
1400     If component * side < 0.000001 Then Err.Raise 5, , "Edge flange profile plane has no component along the requested direction"
1401     ProfileOffset = Array(nu * height, nv * height)
End Function

Private Function HemFeature(ByVal x As Double, ByVal y As Double, ByVal z As Double, ByVal dx As Double, ByVal dy As Double, ByVal dz As Double, ByVal hemType As Long, ByVal length As Double, ByVal gap As Double, ByVal hemAxis As Long, ByVal hemSide As Long) As Object
    ' Point and lengths in metres. A hem folded away from the requested side is
    ' deleted once and rebuilt with Reverse; the side is measured, not assumed.
    Dim feature As Object, attempt As Long, reverseSide As Boolean, before As Double, grew As Boolean
1408     before = MeasuredExtreme(hemAxis, 1)
1409     For attempt = 0 To 1
    stepLabel = currentIdentity & ": ClearSelection2"
1411         doc.ClearSelection2 True
1412         Pick Geom("edge", x, y, z, dx, dy, dz), False, 0
1413         callInputs = "Type=" & CStr(hemType) & " Position=Inside Reverse=" & CStr(reverseSide) & " DLength(m)=" & NumberList(Array(length)) & " DGap(m)=" & NumberList(Array(gap))
    stepLabel = currentIdentity & ": InsertSheetMetalHem2"
1415         Set feature = doc.FeatureManager.InsertSheetMetalHem2(hemType, swHemPositionTypeInside, reverseSide, length, gap, 0#, 0#, 0#, Nothing, True, swSheetMetalReliefRectangular, swReliefTearTypeRip, True, 0.5, 0#, 0#)
1416         If feature Is Nothing Then Err.Raise 5, , "InsertSheetMetalHem2 returned no feature: " & callInputs
1417         grew = MeasuredExtreme(hemAxis, 1) > before + 0.001
1418         If grew = (hemSide > 0) Then Exit For
1419         If attempt = 1 Then Err.Raise 5, , "Hem folded away from the requested side with both Reverse values (" & callInputs & ")"
1420         RecordMitigation "hem-reverse-retry", True, True
    stepLabel = currentIdentity & ": ClearSelection2"
1422         doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
1424         If Not feature.Select2(False, 0) Then Err.Raise 5, , "Wrong-side hem selection failed"
    stepLabel = currentIdentity & ": DeleteSelection2"
1426         If Not doc.Extension.DeleteSelection2(0) Then Err.Raise 5, , "DeleteSelection2 could not remove the hem folded the wrong way"
1427         reverseSide = True
    Next attempt
1429     If reverseSide Then fallbackSuccesses("hem-reverse-retry") = fallbackSuccesses("hem-reverse-retry") + 1
    stepLabel = currentIdentity & ": GetTypeName2"
1431     If feature.GetTypeName2() <> "Hem" Then Err.Raise 5, , "InsertSheetMetalHem2 returned a " & feature.GetTypeName2() & " feature"
1432     Set HemFeature = feature
End Function

Private Function FlangeTop(ByVal recipeValue As Double, ByVal axisIndex As Long, ByVal side As Long) As Double
    ' metres. The flange's free edge is at its measured far end.
1437     FlangeTop = MeasuredExtreme(axisIndex, side) / 1000#
1438     If Abs(FlangeTop - recipeValue) > 0.000000001 Then
1439         RecordMitigation "hem-edge-at-flange-top", False, True
1440         AppendLog currentFolder, currentIdentity, "option", 0, 0, "hem edge: recipe coordinate " & NumberList(Array(recipeValue)) & " m, flange free edge at " & NumberList(Array(FlangeTop)) & " m"
    End If
End Function

Private Function BreakCornerFeature(ByVal radius As Double) As Object
    stepLabel = currentIdentity & ": InsertSheetMetalBreakCorner"
1446     doc.InsertSheetMetalBreakCorner swBreakCornerTypeFillet, radius
1447     Set BreakCornerFeature = NewestFeature()
1448     Require BreakCornerFeature, "InsertSheetMetalBreakCorner created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
1450     If BreakCornerFeature.GetTypeName2() <> "BreakCorner" Then Err.Raise 5, , "InsertSheetMetalBreakCorner created no BreakCorner feature (newest: " & BreakCornerFeature.GetTypeName2() & ", radius(m)=" & NumberList(Array(radius)) & ")"
End Function

Private Function FoldedFlatPattern() As Object
    ' Every SolidWorks sheet-metal part has a Flat-Pattern feature, suppressed while folded.
    Dim states As Variant
1456     Set FoldedFlatPattern = FindFeature("FlatPattern")
1457     Require FoldedFlatPattern, "No Flat-Pattern feature in the sheet-metal part"
    stepLabel = currentIdentity & ": IsSuppressed2"
1459     states = FoldedFlatPattern.IsSuppressed2(swThisConfiguration, Empty)
1460     If Not IsArray(states) Then Err.Raise 5, , "Flat-Pattern suppression state unavailable"
1461     If Not CBool(states(LBound(states))) Then Err.Raise 5, , "The flat pattern is unfolded; the recipe saves the folded part"
End Function

Private Function VariableFilletDocumented(ByVal edge As Object, ByVal radii As Variant, ByVal options As Long) As Object
    ' Round 3 (revision 34.4.0): FeatureFillet3 returned no feature with the edge
    ' at mark 1 (P04d/e). Retry in the API Help example's shape: options
    ' Propagate|UniformRadius|AttachEdges|KeepFeatures (195), 0 for unused arrays.
1468     RecordMitigation "fillet3-variable-doc-example", True, True
1469     callInputs = "first call: options=" & CStr(options) & " arrays=Empty" & SelectionSummary()
    stepLabel = currentIdentity & ": GetSelectedObjectCount2"
1471     If doc.SelectionManager.GetSelectedObjectCount2(1) <> 1 Then
    stepLabel = currentIdentity & ": ClearSelection2"
1473         doc.ClearSelection2 True
1474         Pick edge, False, 1
    End If
    stepLabel = currentIdentity & ": FeatureFillet3"
1477     Set VariableFilletDocumented = doc.FeatureManager.FeatureFillet3(195 Or (options And 4), 0#, 0#, 0#, 1, 0, 0, radii, 0, 0, 0, 0, 0, 0)
1478     If Not VariableFilletDocumented Is Nothing Then fallbackSuccesses("fillet3-variable-doc-example") = fallbackSuccesses("fillet3-variable-doc-example") + 1
End Function

Private Function DesignId(ByVal index As Long) As String
1482     Select Case index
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
1586     Select Case index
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
        Case 38: Unsupported = ""
        Case 39: Unsupported = ""
        Case 40: Unsupported = ""
        Case 41: Unsupported = ""
        Case 42: Unsupported = ""
        Case 43: Unsupported = ""
        Case 44: Unsupported = ""
        Case 45: Unsupported = ""
        Case 46: Unsupported = ""
        Case 47: Unsupported = ""
        Case 48: Unsupported = "sheetmetal flange bend transition: IEdgeFlangeFeatureData has no bend-transition member (the documented members cover relief type, ratio, width and depth only); not mapped"
        Case 49: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 50: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 51: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 52: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 53: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 54: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 55: Unsupported = ""
        Case 56: Unsupported = ""
        Case 57: Unsupported = "sheetmetal hem double: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 58: Unsupported = "sheetmetal hem teardrop: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 59: Unsupported = "sheetmetal hem rolled: ""its other values as they come"" are SolidWorks PropertyManager defaults that the API does not expose (InsertSheetMetalHem2 needs explicit length, gap, angle and radius); not guessed"
        Case 60: Unsupported = ""
        Case 61: Unsupported = ""
        Case 62: Unsupported = "sheetmetal flange on several edges: SolidWorks two-bend corner reliefs (round, square or tear shape and its size) need the Corner Relief feature (ICornerReliefFeatureData, SolidWorks 2022+) with face-triple corner selection; not implemented"
        Case 63: Unsupported = ""
        Case 64: Unsupported = ""
        Case 65: Unsupported = ""
        Case 66: Unsupported = ""
        Case 67: Unsupported = ""
        Case 68: Unsupported = ""
        Case 69: Unsupported = ""
        Case 70: Unsupported = ""
        Case 71: Unsupported = ""
        Case 72: Unsupported = ""
        Case 73: Unsupported = ""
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
1690     Select Case index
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

Private Sub VerifyDesign(ByVal index As Long)
1794     checkFailures = ""
1795     checkReport = ""
1796     Select Case index
        Case 0
1798             ExpectVolume 6000.0#
1799             ExpectBound 0, -1, -10.0#
1800             ExpectBound 1, -1, -15.0#
1801             ExpectBound 2, -1, 0.0#
1802             ExpectBound 0, 1, 10.0#
1803             ExpectBound 1, 1, 15.0#
1804             ExpectBound 2, 1, 10.0#
        Case 1
1806             ExpectVolume 7200.0#
1807             ExpectBound 0, -1, -10.0#
1808             ExpectBound 1, -1, -15.0#
1809             ExpectBound 2, -1, 0.0#
1810             ExpectBound 0, 1, 10.0#
1811             ExpectBound 1, 1, 15.0#
1812             ExpectBound 2, 1, 12.0#
        Case 2
1814             ExpectVolume 62831.85#
1815             ExpectBound 0, -1, -30.0#
1816             ExpectBound 1, -1, -30.0#
1817             ExpectBound 2, -1, 0.0#
1818             ExpectBound 0, 1, 30.0#
1819             ExpectBound 1, 1, 30.0#
1820             ExpectBound 2, 1, 40.0#
        Case 3
1822             ExpectVolume 47123.89#
1823             ExpectBound 2, -1, 0.0#
1824             ExpectBound 2, 1, 40.0#
        Case 4
1826             ExpectVolume 5803.65#
1827             ExpectBound 0, -1, -10.0#
1828             ExpectBound 1, -1, -15.0#
1829             ExpectBound 2, -1, 0.0#
1830             ExpectBound 0, 1, 10.0#
1831             ExpectBound 1, 1, 15.0#
1832             ExpectBound 2, 1, 10.0#
        Case 5
1834             ExpectVolume 5671.7#
1835             ExpectBound 0, -1, -10.0#
1836             ExpectBound 1, -1, -15.0#
1837             ExpectBound 2, -1, 0.0#
1838             ExpectBound 0, 1, 10.0#
1839             ExpectBound 1, 1, 15.0#
1840             ExpectBound 2, 1, 10.0#
        Case 6
1842             ExpectVolume 5991.42#
1843             ExpectBound 0, -1, -10.0#
1844             ExpectBound 1, -1, -15.0#
1845             ExpectBound 2, -1, 0.0#
1846             ExpectBound 0, 1, 10.0#
1847             ExpectBound 1, 1, 15.0#
1848             ExpectBound 2, 1, 10.0#
        Case 7
1850             ExpectVolume 5980.69#
1851             ExpectBound 0, -1, -10.0#
1852             ExpectBound 1, -1, -15.0#
1853             ExpectBound 2, -1, 0.0#
1854             ExpectBound 0, 1, 10.0#
1855             ExpectBound 1, 1, 15.0#
1856             ExpectBound 2, 1, 10.0#
        Case 8
1858             ExpectVolume 5982.83#
1859             ExpectBound 0, -1, -10.0#
1860             ExpectBound 1, -1, -15.0#
1861             ExpectBound 2, -1, 0.0#
1862             ExpectBound 0, 1, 10.0#
1863             ExpectBound 1, 1, 15.0#
1864             ExpectBound 2, 1, 10.0#
        Case 9
1866             ExpectBound 0, -1, -10.0#
1867             ExpectBound 1, -1, -15.0#
1868             ExpectBound 2, -1, 0.0#
1869             ExpectBound 0, 1, 10.0#
1870             ExpectBound 1, 1, 15.0#
1871             ExpectBound 2, 1, 10.0#
        Case 10
1873             ExpectBound 0, -1, -10.0#
1874             ExpectBound 1, -1, -15.0#
1875             ExpectBound 2, -1, 0.0#
1876             ExpectBound 0, 1, 10.0#
1877             ExpectBound 1, 1, 15.0#
1878             ExpectBound 2, 1, 10.0#
        Case 11
1880             ExpectVolume 5990.0#
1881             ExpectBound 0, -1, -10.0#
1882             ExpectBound 1, -1, -15.0#
1883             ExpectBound 2, -1, 0.0#
1884             ExpectBound 0, 1, 10.0#
1885             ExpectBound 1, 1, 15.0#
1886             ExpectBound 2, 1, 10.0#
        Case 12
1888             ExpectVolume 5977.5#
1889             ExpectBound 0, -1, -10.0#
1890             ExpectBound 1, -1, -15.0#
1891             ExpectBound 2, -1, 0.0#
1892             ExpectBound 0, 1, 10.0#
1893             ExpectBound 1, 1, 15.0#
1894             ExpectBound 2, 1, 10.0#
        Case 13
1896             ExpectVolume 5980.0#
1897             ExpectBound 0, -1, -10.0#
1898             ExpectBound 1, -1, -15.0#
1899             ExpectBound 2, -1, 0.0#
1900             ExpectBound 0, 1, 10.0#
1901             ExpectBound 1, 1, 15.0#
1902             ExpectBound 2, 1, 10.0#
        Case 14
1904             ExpectVolume 5980.0#
1905             ExpectBound 0, -1, -10.0#
1906             ExpectBound 1, -1, -15.0#
1907             ExpectBound 2, -1, 0.0#
1908             ExpectBound 0, 1, 10.0#
1909             ExpectBound 1, 1, 15.0#
1910             ExpectBound 2, 1, 10.0#
        Case 17
1912             ExpectVolume 2098.5#
1913             ExpectBound 0, -1, -10.0#
1914             ExpectBound 1, -1, -15.0#
1915             ExpectBound 2, -1, 0.0#
1916             ExpectBound 0, 1, 10.0#
1917             ExpectBound 1, 1, 15.0#
1918             ExpectBound 2, 1, 10.0#
        Case 18
1920             ExpectVolume 2672.0#
1921             ExpectBound 0, -1, -10.0#
1922             ExpectBound 1, -1, -15.0#
1923             ExpectBound 2, -1, 0.0#
1924             ExpectBound 0, 1, 10.0#
1925             ExpectBound 1, 1, 15.0#
1926             ExpectBound 2, 1, 10.0#
        Case 19
1928             ExpectVolume 11623.01#
1929             ExpectBound 0, -1, 0.0#
1930             ExpectBound 1, -1, 0.0#
1931             ExpectBound 2, -1, 0.0#
1932             ExpectBound 0, 1, 60.0#
1933             ExpectBound 1, 1, 40.0#
1934             ExpectBound 2, 1, 5.0#
        Case 20
1936             ExpectVolume 11497.35#
1937             ExpectBound 0, -1, 0.0#
1938             ExpectBound 1, -1, 0.0#
1939             ExpectBound 2, -1, 0.0#
1940             ExpectBound 0, 1, 60.0#
1941             ExpectBound 1, 1, 40.0#
1942             ExpectBound 2, 1, 5.0#
        Case 21
1944             ExpectVolume 13288.94#
1945             ExpectBound 0, -1, -30.0#
1946             ExpectBound 1, -1, -30.0#
1947             ExpectBound 2, -1, 0.0#
1948             ExpectBound 0, 1, 30.0#
1949             ExpectBound 1, 1, 30.0#
1950             ExpectBound 2, 1, 5.0#
        Case 22
1952             ExpectVolume 13006.19#
1953             ExpectBound 0, -1, -30.0#
1954             ExpectBound 1, -1, -30.0#
1955             ExpectBound 2, -1, 0.0#
1956             ExpectBound 0, 1, 30.0#
1957             ExpectBound 1, 1, 30.0#
1958             ExpectBound 2, 1, 5.0#
        Case 23
1960             ExpectVolume 6250.0#
1961             ExpectBound 0, -1, -10.0#
1962             ExpectBound 1, -1, -20.0#
1963             ExpectBound 2, -1, 0.0#
1964             ExpectBound 0, 1, 10.0#
1965             ExpectBound 1, 1, 20.0#
1966             ExpectBound 2, 1, 10.0#
        Case 24
1968             ExpectVolume 6300.0#
1969             ExpectBound 0, -1, -10.0#
1970             ExpectBound 1, -1, -20.0#
1971             ExpectBound 2, -1, 0.0#
1972             ExpectBound 0, 1, 10.0#
1973             ExpectBound 1, 1, 20.0#
1974             ExpectBound 2, 1, 10.0#
        Case 25
1976             ExpectVolume 825.71#
        Case 26
1978             ExpectVolume 1290.17#
        Case 27
1980             ExpectBound 0, -1, -10.0#
1981             ExpectBound 1, -1, -10.0#
1982             ExpectBound 2, -1, 0.0#
1983             ExpectBound 0, 1, 10.0#
1984             ExpectBound 1, 1, 10.0#
1985             ExpectBound 2, 1, 30.0#
        Case 28
1987             ExpectBound 0, -1, -10.0#
1988             ExpectBound 1, -1, -10.0#
1989             ExpectBound 2, -1, 0.0#
1990             ExpectBound 0, 1, 10.0#
1991             ExpectBound 1, 1, 10.0#
1992             ExpectBound 2, 1, 40.0#
        Case 31
1994             ExpectVolume 392.7#
1995             ExpectBound 0, -1, -5.0#
1996             ExpectBound 1, -1, -5.0#
1997             ExpectBound 2, -1, 15.0#
1998             ExpectBound 0, 1, 5.0#
1999             ExpectBound 1, 1, 5.0#
2000             ExpectBound 2, 1, 20.0#
        Case 32
2002             ExpectVolume 392.7#
2003             ExpectBound 0, -1, -5.0#
2004             ExpectBound 1, -1, -5.0#
2005             ExpectBound 2, -1, 20.0#
2006             ExpectBound 0, 1, 5.0#
2007             ExpectBound 1, 1, 5.0#
2008             ExpectBound 2, 1, 25.0#
        Case 33
2010             ExpectVolume 299.43#
        Case 34
2012             ExpectVolume 318.09#
        Case 35
2014             ExpectVolume 6000.0#
2015             ExpectBound 0, -1, -10.0#
2016             ExpectBound 1, -1, -15.0#
2017             ExpectBound 2, -1, 0.0#
2018             ExpectBound 0, 1, 10.0#
2019             ExpectBound 1, 1, 15.0#
2020             ExpectBound 2, 1, 10.0#
        Case 36
2022             ExpectVolume 6000.0#
2023             ExpectBound 0, -1, -10.0#
2024             ExpectBound 1, -1, -15.0#
2025             ExpectBound 2, -1, 0.0#
2026             ExpectBound 0, 1, 10.0#
2027             ExpectBound 1, 1, 15.0#
2028             ExpectBound 2, 1, 10.0#
        Case 37
2030             ExpectVolume 392.7#
2031             ExpectSize 0, 5.0#
2032             ExpectSize 1, 5.0#
2033             ExpectSize 2, 20.0#
        Case 38
2035             ExpectVolume 12000.0#
2036             ExpectBound 0, -1, 0.0#
2037             ExpectBound 1, -1, 0.0#
2038             ExpectBound 2, -1, 0.0#
2039             ExpectBound 0, 1, 100.0#
2040             ExpectBound 1, 1, 60.0#
2041             ExpectBound 2, 1, 2.0#
2042             ExpectSheet "bend_radius", 1.0#
2043             ExpectSheet "k_factor", 0.44#
2044             ExpectSheet "thickness", 2.0#
        Case 39
2046             ExpectVolume 15000.0#
2047             ExpectBound 0, -1, 0.0#
2048             ExpectBound 1, -1, 0.0#
2049             ExpectBound 2, -1, 0.0#
2050             ExpectBound 0, 1, 100.0#
2051             ExpectBound 1, 1, 60.0#
2052             ExpectBound 2, 1, 2.5#
2053             ExpectSheet "bend_radius", 1.0#
2054             ExpectSheet "k_factor", 0.44#
2055             ExpectSheet "thickness", 2.5#
        Case 40
2057             ExpectVolume 15428.32#
2058             ExpectBound 0, -1, 0.0#
2059             ExpectBound 1, -1, 0.0#
2060             ExpectBound 2, -1, 0.0#
2061             ExpectBound 0, 1, 100.0#
2062             ExpectBound 2, 1, 20.0#
2063             ExpectSheet "bend_radius", 1.0#
2064             ExpectSheet "k_factor", 0.44#
2065             ExpectSheet "thickness", 2.0#
        Case 41
2067             ExpectVolume 16428.32#
2068             ExpectBound 0, -1, 0.0#
2069             ExpectBound 1, -1, 0.0#
2070             ExpectBound 2, -1, 0.0#
2071             ExpectBound 0, 1, 100.0#
2072             ExpectBound 2, 1, 25.0#
2073             ExpectSheet "bend_radius", 1.0#
2074             ExpectSheet "k_factor", 0.44#
2075             ExpectSheet "thickness", 2.0#
        Case 42
2077             ExpectSheet "bend_radius", 1.0#
2078             ExpectSheet "k_factor", 0.44#
2079             ExpectSheet "thickness", 2.0#
        Case 43
2081             ExpectSheet "bend_radius", 1.0#
2082             ExpectSheet "k_factor", 0.44#
2083             ExpectSheet "thickness", 2.0#
        Case 44
2085             ExpectSheet "bend_radius", 1.0#
2086             ExpectSheet "k_factor", 0.44#
2087             ExpectSheet "thickness", 2.0#
        Case 45
2089             ExpectBound 0, -1, 0.0#
2090             ExpectBound 1, -1, 0.0#
2091             ExpectBound 2, -1, 0.0#
2092             ExpectBound 0, 1, 100.0#
2093             ExpectBound 2, 1, 20.0#
2094             ExpectSheet "bend_radius", 1.0#
2095             ExpectSheet "k_factor", 0.44#
2096             ExpectSheet "thickness", 2.0#
        Case 46
2098             ExpectBound 0, -1, 0.0#
2099             ExpectBound 1, -1, 0.0#
2100             ExpectBound 2, -1, 0.0#
2101             ExpectBound 0, 1, 100.0#
2102             ExpectBound 2, 1, 20.0#
2103             ExpectSheet "bend_radius", 1.0#
2104             ExpectSheet "k_factor", 0.44#
2105             ExpectSheet "thickness", 2.0#
        Case 47
2107             ExpectVolume 15428.32#
2108             ExpectBound 0, -1, 0.0#
2109             ExpectBound 1, -1, 0.0#
2110             ExpectBound 2, -1, 0.0#
2111             ExpectBound 0, 1, 100.0#
2112             ExpectBound 2, 1, 20.0#
2113             ExpectSheet "bend_radius", 1.0#
2114             ExpectSheet "k_factor", 0.44#
2115             ExpectSheet "thickness", 2.0#
        Case 55
2117             ExpectVolume 16970.8#
2118             ExpectSheet "bend_radius", 1.0#
2119             ExpectSheet "k_factor", 0.44#
2120             ExpectSheet "thickness", 2.0#
        Case 56
2122             ExpectVolume 17027.88#
2123             ExpectSheet "bend_radius", 1.0#
2124             ExpectSheet "k_factor", 0.44#
2125             ExpectSheet "thickness", 2.0#
        Case 60
2127             ExpectVolume 16970.8#
2128             ExpectSheet "bend_radius", 1.0#
2129             ExpectSheet "k_factor", 0.44#
2130             ExpectSheet "thickness", 2.0#
        Case 61
2132             ExpectSheet "bend_radius", 1.0#
2133             ExpectSheet "k_factor", 0.44#
2134             ExpectSheet "thickness", 2.0#
        Case 63
2136             ExpectVolume 15428.32#
2137             ExpectSheet "bend_radius", 1.0#
2138             ExpectSheet "k_factor", 0.44#
2139             ExpectSheet "thickness", 2.0#
        Case 64
2141             ExpectVolume 15428.32#
2142             ExpectSheet "bend_radius", 1.0#
2143             ExpectSheet "k_factor", 0.44#
2144             ExpectSheet "thickness", 2.0#
        Case 65
2146             ExpectVolume 15428.32#
2147             ExpectSheet "bend_radius", 1.0#
2148             ExpectSheet "k_factor", 0.44#
2149             ExpectSheet "thickness", 2.0#
        Case 66
2151             ExpectVolume 15428.32#
2152             ExpectSheet "bend_radius", 1.0#
2153             ExpectSheet "k_factor", 0.44#
2154             ExpectSheet "thickness", 2.0#
        Case 67
2156             ExpectVolume 11996.14#
2157             ExpectBound 0, -1, 0.0#
2158             ExpectBound 1, -1, 0.0#
2159             ExpectBound 2, -1, 0.0#
2160             ExpectBound 0, 1, 100.0#
2161             ExpectBound 1, 1, 60.0#
2162             ExpectBound 2, 1, 2.0#
2163             ExpectSheet "bend_radius", 1.0#
2164             ExpectSheet "k_factor", 0.44#
2165             ExpectSheet "thickness", 2.0#
        Case 68
2167             ExpectVolume 11989.27#
2168             ExpectBound 0, -1, 0.0#
2169             ExpectBound 1, -1, 0.0#
2170             ExpectBound 2, -1, 0.0#
2171             ExpectBound 0, 1, 100.0#
2172             ExpectBound 1, 1, 60.0#
2173             ExpectBound 2, 1, 2.0#
2174             ExpectSheet "bend_radius", 1.0#
2175             ExpectSheet "k_factor", 0.44#
2176             ExpectSheet "thickness", 2.0#
        Case 69
2178             ExpectVolume 11984.55#
2179             ExpectBound 0, -1, 0.0#
2180             ExpectBound 1, -1, 0.0#
2181             ExpectBound 2, -1, 0.0#
2182             ExpectBound 0, 1, 100.0#
2183             ExpectBound 1, 1, 60.0#
2184             ExpectBound 2, 1, 2.0#
2185             ExpectSheet "bend_radius", 1.0#
2186             ExpectSheet "k_factor", 0.44#
2187             ExpectSheet "thickness", 2.0#
        Case 70
2189             ExpectVolume 11943.45#
2190             ExpectBound 0, -1, 0.0#
2191             ExpectBound 1, -1, 0.0#
2192             ExpectBound 2, -1, 0.0#
2193             ExpectBound 0, 1, 100.0#
2194             ExpectBound 1, 1, 60.0#
2195             ExpectBound 2, 1, 2.0#
2196             ExpectSheet "bend_radius", 1.0#
2197             ExpectSheet "k_factor", 0.44#
2198             ExpectSheet "thickness", 2.0#
        Case 71
2200             ExpectVolume 11830.35#
2201             ExpectBound 0, -1, 0.0#
2202             ExpectBound 1, -1, 0.0#
2203             ExpectBound 2, -1, 0.0#
2204             ExpectBound 0, 1, 100.0#
2205             ExpectBound 1, 1, 60.0#
2206             ExpectBound 2, 1, 2.0#
2207             ExpectSheet "bend_radius", 1.0#
2208             ExpectSheet "k_factor", 0.44#
2209             ExpectSheet "thickness", 2.0#
        Case 72
2211             ExpectVolume 11660.71#
2212             ExpectBound 0, -1, 0.0#
2213             ExpectBound 1, -1, 0.0#
2214             ExpectBound 2, -1, 0.0#
2215             ExpectBound 0, 1, 100.0#
2216             ExpectBound 1, 1, 60.0#
2217             ExpectBound 2, 1, 2.0#
2218             ExpectSheet "bend_radius", 1.0#
2219             ExpectSheet "k_factor", 0.44#
2220             ExpectSheet "thickness", 2.0#
        Case 73
2222             ExpectVolume 11660.71#
2223             ExpectBound 0, -1, 0.0#
2224             ExpectBound 1, -1, 0.0#
2225             ExpectBound 2, -1, 0.0#
2226             ExpectBound 0, 1, 100.0#
2227             ExpectBound 1, 1, 60.0#
2228             ExpectBound 2, 1, 2.0#
2229             ExpectSheet "bend_radius", 1.0#
2230             ExpectSheet "k_factor", 0.44#
2231             ExpectSheet "thickness", 2.0#
        Case 97
2233             ExpectVolume 9608.63#
2234             ExpectBound 0, -1, 0.0#
2235             ExpectBound 1, -1, 0.0#
2236             ExpectBound 2, -1, 0.0#
2237             ExpectBound 0, 1, 40.0#
2238             ExpectBound 1, 1, 30.0#
2239             ExpectBound 2, 1, 30.0#
    End Select
2241     FinishChecks
End Sub

Private Function IsAssembly(ByVal index As Long) As Boolean
2245     Select Case index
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
2349     Select Case index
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
2425             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2426             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 75
2428             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2429             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 76
2431             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2432             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 77
2434             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2435             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 78
2437             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2438             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 79
2440             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2441             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 80
2443             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2444             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 81
2446             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2447             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 82
2449             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2450             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 83
2452             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2453             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 84
2455             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2456             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 85
2458             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
2459             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 86
2461             If Len(Dir$(folder & "\" & "P03a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P03a was not built successfully"
2462             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 87
2464             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2465             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 88
2467             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2468             If Len(Dir$(folder & "\" & "P16a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P16a was not built successfully"
        Case 89
2470             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2471             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 90
2473             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2474             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 91
2476             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2477             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 92
2479             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2480             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 93
2482             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2483             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 94
2485             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2486             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 95
2488             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2489             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 96
2491             If Len(Dir$(folder & "\" & "P01a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P01a was not built successfully"
2492             If Len(Dir$(folder & "\" & "P02a.sldprt")) = 0 Then MissingDependency = "assembly insert: component P02a was not built successfully"
        Case 97
        Case 98
    End Select
End Function

Private Sub Build0()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2503     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2504     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2506     doc.ClearSelection2 True
2507     StartSketch "XY", Nothing, 0.0#
2508     p = LocalPoint(0.0#, 0.0#, 0.0#)
2509     q = p
2510     p(0) = p(0) - 0.01#
2511     p(1) = p(1) - 0.015#
2512     q(0) = q(0) + 0.01#
2513     q(1) = q(1) + 0.015#
2514     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2515     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2517     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2518     EndEntity
2519     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2520     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2521     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2523     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2525     doc.SketchManager.InsertSketch True
2526     Set feature = NewestFeature()
2527     Remember "0", feature
2528     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2531     doc.ClearSelection2 True
2532     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2534     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2536     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2537     Remember "1", feature
End Sub

Private Sub Build1()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2545     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2546     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2548     doc.ClearSelection2 True
2549     StartSketch "XY", Nothing, 0.0#
2550     p = LocalPoint(0.0#, 0.0#, 0.0#)
2551     q = p
2552     p(0) = p(0) - 0.01#
2553     p(1) = p(1) - 0.015#
2554     q(0) = q(0) + 0.01#
2555     q(1) = q(1) + 0.015#
2556     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2557     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2559     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2560     EndEntity
2561     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2562     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2563     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2565     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2567     doc.SketchManager.InsertSketch True
2568     Set feature = NewestFeature()
2569     Remember "0", feature
2570     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 12, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2571     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2573     doc.ClearSelection2 True
2574     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2576     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2578     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.012#, 0.012#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2579     Remember "1", feature
End Sub

Private Sub Build2()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
2588     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
2589     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2591     doc.ClearSelection2 True
2592     StartSketch "XZ", Nothing, 0.0#
2593     p = LocalPoint(0.02#, 0.0#, 0.0#)
2594     q = LocalPoint(0.03#, 0.0#, 0.04#)
2595     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2596     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2598     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2599     EndEntity
2600     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2601     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2602     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2604     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2606     doc.SketchManager.InsertSketch True
2607     Set feature = NewestFeature()
2608     Remember "0", feature
2609     apiInputs = "op=1 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
2610     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2612     doc.ClearSelection2 True
2613     Set feature = Ref("last")
2614     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2616     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2618     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2620     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
2622     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 6.283185307179586#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
2623     Remember "1", feature
End Sub

Private Sub Build3()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim axis1 As Object
2632     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [20, 0, 0], ""p2"": [30, 0, 40], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
2633     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2635     doc.ClearSelection2 True
2636     StartSketch "XZ", Nothing, 0.0#
2637     p = LocalPoint(0.02#, 0.0#, 0.0#)
2638     q = LocalPoint(0.03#, 0.0#, 0.04#)
2639     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2640     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2642     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2643     EndEntity
2644     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2645     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2646     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2648     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2650     doc.SketchManager.InsertSketch True
2651     Set feature = NewestFeature()
2652     Remember "0", feature
2653     apiInputs = "op=1 inputs(mm)={""angle"": 270, ""axis"": ""Z"", ""kind"": ""revolve"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""revolve""}"
2654     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2656     doc.ClearSelection2 True
2657     Set feature = Ref("last")
2658     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
2660     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2662     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Revolve selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2664     If Not axis1.Select2(True, 16) Then Err.Raise 5, , "Revolve axis selection failed"
    stepLabel = currentIdentity & ": FeatureRevolve2"
2666     Set feature = doc.FeatureManager.FeatureRevolve2(True, True, False, False, False, False, 0, 0, 4.71238898038469#, 0#, False, False, 0#, 0#, 0, 0#, 0#, False, True, True)
2667     Remember "1", feature
End Sub

Private Sub Build4()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
2676     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2677     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2679     doc.ClearSelection2 True
2680     StartSketch "XY", Nothing, 0.0#
2681     p = LocalPoint(0.0#, 0.0#, 0.0#)
2682     q = p
2683     p(0) = p(0) - 0.01#
2684     p(1) = p(1) - 0.015#
2685     q(0) = q(0) + 0.01#
2686     q(1) = q(1) + 0.015#
2687     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2688     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2690     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2691     EndEntity
2692     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2693     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2694     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2696     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2698     doc.SketchManager.InsertSketch True
2699     Set feature = NewestFeature()
2700     Remember "0", feature
2701     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2702     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2704     doc.ClearSelection2 True
2705     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2707     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2709     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2710     Remember "1", feature
2711     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""dia"": 5, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2712     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2714     doc.ClearSelection2 True
2715     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
2716     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2718     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.005#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
2719     Remember "2", feature
End Sub

Private Sub Build5()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
2728     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2729     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2731     doc.ClearSelection2 True
2732     StartSketch "XY", Nothing, 0.0#
2733     p = LocalPoint(0.0#, 0.0#, 0.0#)
2734     q = p
2735     p(0) = p(0) - 0.01#
2736     p(1) = p(1) - 0.015#
2737     q(0) = q(0) + 0.01#
2738     q(1) = q(1) + 0.015#
2739     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2740     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2742     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2743     EndEntity
2744     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2745     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2746     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2748     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2750     doc.SketchManager.InsertSketch True
2751     Set feature = NewestFeature()
2752     Remember "0", feature
2753     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2754     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2756     doc.ClearSelection2 True
2757     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2759     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2761     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2762     Remember "1", feature
2763     apiInputs = "op=2 inputs(mm)={""at"": [0, 0, 10], ""cb_depth"": 3, ""cb_dia"": 9, ""dia"": 5, ""hole_type"": ""counterbore"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
2764     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2766     doc.ClearSelection2 True
2767     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
2768     HolePosition support, Array(0.0#, 0.0#, 0.01#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
2770     Set feature = doc.FeatureManager.HoleWizard5(0, 8, 139, "M5", 1, 0.005#, 0.0#, -1, 0.009000000000000001#, 0.003#, 0, 0, 3.141592653589793#, 0, 0, 0, 0, 0, 0, -1.0#, "", False, False, True, False, False, False)
2771     Remember "2", feature
End Sub

Private Sub Build6()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2779     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2780     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2782     doc.ClearSelection2 True
2783     StartSketch "XY", Nothing, 0.0#
2784     p = LocalPoint(0.0#, 0.0#, 0.0#)
2785     q = p
2786     p(0) = p(0) - 0.01#
2787     p(1) = p(1) - 0.015#
2788     q(0) = q(0) + 0.01#
2789     q(1) = q(1) + 0.015#
2790     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2791     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2793     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2794     EndEntity
2795     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2796     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2797     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2799     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2801     doc.SketchManager.InsertSketch True
2802     Set feature = NewestFeature()
2803     Remember "0", feature
2804     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2807     doc.ClearSelection2 True
2808     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2810     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2812     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2813     Remember "1", feature
2814     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
2815     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2817     doc.ClearSelection2 True
2818     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2820     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
2821     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2822     Remember "2", feature
End Sub

Private Sub Build7()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2830     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2831     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2833     doc.ClearSelection2 True
2834     StartSketch "XY", Nothing, 0.0#
2835     p = LocalPoint(0.0#, 0.0#, 0.0#)
2836     q = p
2837     p(0) = p(0) - 0.01#
2838     p(1) = p(1) - 0.015#
2839     q(0) = q(0) + 0.01#
2840     q(1) = q(1) + 0.015#
2841     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2842     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2844     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2845     EndEntity
2846     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2847     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2848     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2850     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2852     doc.SketchManager.InsertSketch True
2853     Set feature = NewestFeature()
2854     Remember "0", feature
2855     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2856     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2858     doc.ClearSelection2 True
2859     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2861     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2863     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2864     Remember "1", feature
2865     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 3, ""type"": ""fillet""}"
2866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2868     doc.ClearSelection2 True
2869     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2871     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.003#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
2872     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2873     Remember "2", feature
End Sub

Private Sub Build8()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
2881     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2884     doc.ClearSelection2 True
2885     StartSketch "XY", Nothing, 0.0#
2886     p = LocalPoint(0.0#, 0.0#, 0.0#)
2887     q = p
2888     p(0) = p(0) - 0.01#
2889     p(1) = p(1) - 0.015#
2890     q(0) = q(0) + 0.01#
2891     q(1) = q(1) + 0.015#
2892     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2893     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2895     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2896     EndEntity
2897     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2898     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2899     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2901     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2903     doc.SketchManager.InsertSketch True
2904     Set feature = NewestFeature()
2905     Remember "0", feature
2906     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2907     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2909     doc.ClearSelection2 True
2910     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2912     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2914     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2915     Remember "1", feature
2916     apiInputs = "op=2 inputs(mm)={""edges"": [{""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, {""edge"": {""dir"": ""Z"", ""through"": [-10, 15, 5]}}], ""kind"": ""fillet"", ""r"": 2, ""type"": ""fillet""}"
2917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2919     doc.ClearSelection2 True
2920     Pick Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1), False, 1
2921     Pick Geom("edge", -0.01#, 0.015#, 0.005#, 0, 0, 1), True, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2923     Set feature = doc.FeatureManager.FeatureFillet3(195, 0.002#, 0#, 0#, 0, 0, 0, Empty, Empty, Empty, Empty, Empty, Empty, Empty)
2924     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
2925     Remember "2", feature
End Sub

Private Sub Build9()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
2935     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2936     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2938     doc.ClearSelection2 True
2939     StartSketch "XY", Nothing, 0.0#
2940     p = LocalPoint(0.0#, 0.0#, 0.0#)
2941     q = p
2942     p(0) = p(0) - 0.01#
2943     p(1) = p(1) - 0.015#
2944     q(0) = q(0) + 0.01#
2945     q(1) = q(1) + 0.015#
2946     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
2947     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
2949     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
2950     EndEntity
2951     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
2952     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
2953     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
2955     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
2957     doc.SketchManager.InsertSketch True
2958     Set feature = NewestFeature()
2959     Remember "0", feature
2960     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
2961     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2963     doc.ClearSelection2 True
2964     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
2966     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
2968     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
2969     Remember "1", feature
2970     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 3}, ""r_start"": {""at"": [10, 15, 0], ""r"": 1}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
2971     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2973     doc.ClearSelection2 True
2974     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
2975     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.001#, Array(0.01#, 0.015#, 0.01#), 0.003#)
2976     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
2978     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
2979     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
2980     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
2981     Remember "2", feature
End Sub

Private Sub Build10()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim radii As Variant
2991     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
2992     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
2994     doc.ClearSelection2 True
2995     StartSketch "XY", Nothing, 0.0#
2996     p = LocalPoint(0.0#, 0.0#, 0.0#)
2997     q = p
2998     p(0) = p(0) - 0.01#
2999     p(1) = p(1) - 0.015#
3000     q(0) = q(0) + 0.01#
3001     q(1) = q(1) + 0.015#
3002     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3003     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3005     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3006     EndEntity
3007     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3008     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3009     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3011     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3013     doc.SketchManager.InsertSketch True
3014     Set feature = NewestFeature()
3015     Remember "0", feature
3016     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3017     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3019     doc.ClearSelection2 True
3020     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3022     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3024     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3025     Remember "1", feature
3026     apiInputs = "op=2 inputs(mm)={""edge"": {""edge"": {""dir"": ""Z"", ""through"": [10, 15, 5]}}, ""intermediate_points"": [], ""kind"": ""fillet_variable"", ""r_end"": {""at"": [10, 15, 10], ""r"": 1}, ""r_start"": {""at"": [10, 15, 0], ""r"": 3}, ""transition"": ""default"", ""type"": ""fillet_variable""}"
3027     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3029     doc.ClearSelection2 True
3030     Set segment = Geom("edge", 0.01#, 0.015#, 0.005#, 0, 0, 1)
3031     radii = EndpointRadii(segment, Array(0.01#, 0.015#, 0.0#), 0.003#, Array(0.01#, 0.015#, 0.01#), 0.001#)
3032     Pick segment, False, 1
    stepLabel = currentIdentity & ": FeatureFillet3"
3034     Set feature = doc.FeatureManager.FeatureFillet3(33, 0#, 0#, 0#, 1, 0, 0, radii, Empty, Empty, Empty, Empty, Empty, Empty)
3035     If feature Is Nothing Then Set feature = VariableFilletDocumented(segment, radii, 33)
3036     If feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary() & "; " & callInputs
3037     Remember "2", feature
End Sub

Private Sub Build11()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3045     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3046     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3048     doc.ClearSelection2 True
3049     StartSketch "XY", Nothing, 0.0#
3050     p = LocalPoint(0.0#, 0.0#, 0.0#)
3051     q = p
3052     p(0) = p(0) - 0.01#
3053     p(1) = p(1) - 0.015#
3054     q(0) = q(0) + 0.01#
3055     q(1) = q(1) + 0.015#
3056     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3057     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3059     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3060     EndEntity
3061     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3062     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3063     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3065     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3067     doc.SketchManager.InsertSketch True
3068     Set feature = NewestFeature()
3069     Remember "0", feature
3070     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3071     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3073     doc.ClearSelection2 True
3074     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3076     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3078     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3079     Remember "1", feature
3080     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3083     doc.ClearSelection2 True
3084     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3086     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.001#, 0.7853981633974483#, 0, 0, 0, 0)
3087     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3088     Remember "2", feature
End Sub

Private Sub Build12()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3096     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3097     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3099     doc.ClearSelection2 True
3100     StartSketch "XY", Nothing, 0.0#
3101     p = LocalPoint(0.0#, 0.0#, 0.0#)
3102     q = p
3103     p(0) = p(0) - 0.01#
3104     p(1) = p(1) - 0.015#
3105     q(0) = q(0) + 0.01#
3106     q(1) = q(1) + 0.015#
3107     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3108     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3110     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3111     EndEntity
3112     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3113     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3114     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3116     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3118     doc.SketchManager.InsertSketch True
3119     Set feature = NewestFeature()
3120     Remember "0", feature
3121     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3122     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3124     doc.ClearSelection2 True
3125     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3127     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3129     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3130     Remember "1", feature
3131     apiInputs = "op=2 inputs(mm)={""d1"": 1.5, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""distance"", ""type"": ""chamfer""}"
3132     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3134     doc.ClearSelection2 True
3135     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3137     Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 1, 0.0015#, 0.7853981633974483#, 0, 0, 0, 0)
3138     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3139     Remember "2", feature
End Sub

Private Sub Build13()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3147     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3148     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3150     doc.ClearSelection2 True
3151     StartSketch "XY", Nothing, 0.0#
3152     p = LocalPoint(0.0#, 0.0#, 0.0#)
3153     q = p
3154     p(0) = p(0) - 0.01#
3155     p(1) = p(1) - 0.015#
3156     q(0) = q(0) + 0.01#
3157     q(1) = q(1) + 0.015#
3158     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3159     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3161     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3162     EndEntity
3163     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3164     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3165     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3167     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3169     doc.SketchManager.InsertSketch True
3170     Set feature = NewestFeature()
3171     Remember "0", feature
3172     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3173     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3175     doc.ClearSelection2 True
3176     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3178     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3180     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3181     Remember "1", feature
3182     apiInputs = "op=2 inputs(mm)={""d1"": 1, ""d2"": 2, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
3183     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3185     doc.ClearSelection2 True
3186     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
3187     If swMajor >= 34 Then
3188         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3190         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.001#, 0, 0.002#, 0.001#, 0.002#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3193         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.001#, 0.002#, 0)
    End If
3195     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3196     Remember "2", feature
End Sub

Private Sub Build14()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3204     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3205     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3207     doc.ClearSelection2 True
3208     StartSketch "XY", Nothing, 0.0#
3209     p = LocalPoint(0.0#, 0.0#, 0.0#)
3210     q = p
3211     p(0) = p(0) - 0.01#
3212     p(1) = p(1) - 0.015#
3213     q(0) = q(0) + 0.01#
3214     q(1) = q(1) + 0.015#
3215     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3216     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3218     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3219     EndEntity
3220     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3221     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3222     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3224     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3226     doc.SketchManager.InsertSketch True
3227     Set feature = NewestFeature()
3228     Remember "0", feature
3229     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3230     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3232     doc.ClearSelection2 True
3233     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3235     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3237     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3238     Remember "1", feature
3239     apiInputs = "op=2 inputs(mm)={""d1"": 2, ""d2"": 1, ""edge"": {""edge"": {""dir"": ""X"", ""through"": [0, 15, 10]}}, ""flip"": false, ""kind"": ""chamfer"", ""mode"": ""two_distances"", ""type"": ""chamfer""}"
3240     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3242     doc.ClearSelection2 True
3243     Pick Geom("edge", 0.0#, 0.015#, 0.01#, 1, 0, 0), False, 0
3244     If swMajor >= 34 Then
3245         RecordMitigation "chamfer-dd-both-slots"
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3247         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0.002#, 0, 0.001#, 0.002#, 0.001#, 0)
    Else
    stepLabel = currentIdentity & ": InsertFeatureChamfer"
3250         Set feature = doc.FeatureManager.InsertFeatureChamfer(4, 2, 0, 0, 0, 0.002#, 0.001#, 0)
    End If
3252     If swMajor >= 34 And feature Is Nothing Then Err.Raise 5, , "Feature API returned no feature" & SelectionSummary()
3253     Remember "2", feature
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
3269     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3270     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3272     doc.ClearSelection2 True
3273     StartSketch "XY", Nothing, 0.0#
3274     p = LocalPoint(0.0#, 0.0#, 0.0#)
3275     q = p
3276     p(0) = p(0) - 0.01#
3277     p(1) = p(1) - 0.015#
3278     q(0) = q(0) + 0.01#
3279     q(1) = q(1) + 0.015#
3280     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3281     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3283     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3284     EndEntity
3285     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3286     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3287     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3289     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3291     doc.SketchManager.InsertSketch True
3292     Set feature = NewestFeature()
3293     Remember "0", feature
3294     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3295     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3297     doc.ClearSelection2 True
3298     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3300     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3302     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3303     Remember "1", feature
3304     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 1.5, ""type"": ""shell""}"
3305     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3307     doc.ClearSelection2 True
3308     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
3310     doc.InsertFeatureShell 0.0015#, False
3311     Set feature = NewestFeature()
3312     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3314     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
3315     Remember "2", feature
End Sub

Private Sub Build18()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3323     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3324     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3326     doc.ClearSelection2 True
3327     StartSketch "XY", Nothing, 0.0#
3328     p = LocalPoint(0.0#, 0.0#, 0.0#)
3329     q = p
3330     p(0) = p(0) - 0.01#
3331     p(1) = p(1) - 0.015#
3332     q(0) = q(0) + 0.01#
3333     q(1) = q(1) + 0.015#
3334     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3335     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3337     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3338     EndEntity
3339     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3340     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3341     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3343     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3345     doc.SketchManager.InsertSketch True
3346     Set feature = NewestFeature()
3347     Remember "0", feature
3348     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3349     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3351     doc.ClearSelection2 True
3352     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3354     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3356     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3357     Remember "1", feature
3358     apiInputs = "op=2 inputs(mm)={""direction"": ""inside"", ""kind"": ""shell"", ""remove_faces"": [{""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}], ""thickness"": 2, ""type"": ""shell""}"
3359     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3361     doc.ClearSelection2 True
3362     Pick Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
    stepLabel = currentIdentity & ": InsertFeatureShell"
3364     doc.InsertFeatureShell 0.002#, False
3365     Set feature = NewestFeature()
3366     Require feature, "Shell API created no feature"
    stepLabel = currentIdentity & ": GetTypeName2"
3368     If feature.GetTypeName2() <> "Shell" Then Err.Raise 5, , "Shell API created no shell feature"
3369     Remember "2", feature
End Sub

Private Sub Build19()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
3380     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3381     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3383     doc.ClearSelection2 True
3384     StartSketch "XY", Nothing, 0.0#
3385     p = LocalPoint(0.0#, 0.0#, 0.0#)
3386     q = LocalPoint(0.06#, 0.04#, 0.0#)
3387     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3388     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3390     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3391     EndEntity
3392     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3393     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3394     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3396     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3398     doc.SketchManager.InsertSketch True
3399     Set feature = NewestFeature()
3400     Remember "0", feature
3401     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3402     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3404     doc.ClearSelection2 True
3405     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3407     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3409     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3410     Remember "1", feature
3411     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3412     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3414     doc.ClearSelection2 True
3415     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
3416     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3418     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3419     Remember "hole", feature
3420     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
3421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3423     doc.ClearSelection2 True
3424     Set axis1 = WorldAxis(1, 0, 0)
3425     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3427     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3429     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3431     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
3432     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3434     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3436     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.01#, 2, 0.01#, False, False, "", "", False, False)
3437     Remember "3", feature
End Sub

Private Sub Build20()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
3448     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [60, 40, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3449     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3451     doc.ClearSelection2 True
3452     StartSketch "XY", Nothing, 0.0#
3453     p = LocalPoint(0.0#, 0.0#, 0.0#)
3454     q = LocalPoint(0.06#, 0.04#, 0.0#)
3455     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3456     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3458     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3459     EndEntity
3460     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3461     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3462     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3464     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3466     doc.SketchManager.InsertSketch True
3467     Set feature = NewestFeature()
3468     Remember "0", feature
3469     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3470     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3472     doc.ClearSelection2 True
3473     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3475     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3477     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3478     Remember "1", feature
3479     apiInputs = "op=2 inputs(mm)={""at"": [5, 5, 5], ""dia"": 4, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [5, 5, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3480     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3482     doc.ClearSelection2 True
3483     Set support = Geom("face", 0.005#, 0.005#, 0.005#, 0, 0, 1)
3484     HolePosition support, Array(0.005#, 0.005#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3486     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.004#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3487     Remember "hole", feature
3488     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 10}, ""dir2"": {""axis"": ""Y"", ""count"": 2, ""spacing"": 10}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""type"": ""pattern_rect""}"
3489     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3491     doc.ClearSelection2 True
3492     Set axis1 = WorldAxis(1, 0, 0)
3493     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
3495     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3497     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3499     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
3500     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3502     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
3504     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.01#, 2, 0.01#, False, False, "", "", False, False)
3505     Remember "3", feature
End Sub

Private Sub Build21()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
3514     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3517     doc.ClearSelection2 True
3518     StartSketch "XY", Nothing, 0.0#
3519     p = LocalPoint(0.0#, 0.0#, 0.0#)
3520     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
3521     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3523     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
3524     EndEntity
3525     Require segment, "Sketch entity creation failed"
3526     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3528     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3530     doc.SketchManager.InsertSketch True
3531     Set feature = NewestFeature()
3532     Remember "0", feature
3533     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3534     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3536     doc.ClearSelection2 True
3537     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3539     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3541     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3542     Remember "1", feature
3543     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3544     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3546     doc.ClearSelection2 True
3547     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
3548     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3550     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3551     Remember "hole", feature
3552     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 6, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
3553     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3555     doc.ClearSelection2 True
3556     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3558     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3560     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
3561     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3563     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
3565     Set feature = doc.FeatureManager.FeatureCircularPattern4(6, 6.283185307179586#, False, "", False, True, False)
3566     Remember "3", feature
End Sub

Private Sub Build22()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim support As Object
    Dim axis1 As Object
3575     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 30, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3576     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3578     doc.ClearSelection2 True
3579     StartSketch "XY", Nothing, 0.0#
3580     p = LocalPoint(0.0#, 0.0#, 0.0#)
3581     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.03#)
3582     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3584     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.03#)
3585     EndEntity
3586     Require segment, "Sketch entity creation failed"
3587     Dimension segment, 0.06#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3589     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3591     doc.SketchManager.InsertSketch True
3592     Set feature = NewestFeature()
3593     Remember "0", feature
3594     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3595     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3597     doc.ClearSelection2 True
3598     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3600     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3602     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3603     Remember "1", feature
3604     apiInputs = "op=2 inputs(mm)={""at"": [20, 0, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [20, 0, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
3605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3607     doc.ClearSelection2 True
3608     Set support = Geom("face", 0.02#, 0.0#, 0.005#, 0, 0, 1)
3609     HolePosition support, Array(0.02#, 0.0#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
3611     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
3612     Remember "hole", feature
3613     apiInputs = "op=3 inputs(mm)={""angle"": 360, ""axis"": ""Z"", ""count"": 8, ""feature"": ""hole"", ""kind"": ""pattern_circ"", ""type"": ""pattern_circ""}"
3614     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3616     doc.ClearSelection2 True
3617     Set axis1 = WorldAxis(0, 0, 1)
    stepLabel = currentIdentity & ": ClearSelection2"
3619     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3621     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
3622     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3624     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureCircularPattern4"
3626     Set feature = doc.FeatureManager.FeatureCircularPattern4(8, 6.283185307179586#, False, "", False, True, False)
3627     Remember "3", feature
End Sub

Private Sub Build23()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3635     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3636     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3638     doc.ClearSelection2 True
3639     StartSketch "XY", Nothing, 0.0#
3640     p = LocalPoint(0.0#, 0.0#, 0.0#)
3641     q = p
3642     p(0) = p(0) - 0.01#
3643     p(1) = p(1) - 0.015#
3644     q(0) = q(0) + 0.01#
3645     q(1) = q(1) + 0.015#
3646     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3647     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3649     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3650     EndEntity
3651     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3652     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3653     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3655     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3657     doc.SketchManager.InsertSketch True
3658     Set feature = NewestFeature()
3659     Remember "0", feature
3660     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3661     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3663     doc.ClearSelection2 True
3664     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3666     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3668     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3669     Remember "1", feature
3670     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 5}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
3671     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3673     doc.ClearSelection2 True
3674     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
3675     p = LocalPoint(0.0#, 0.015#, 0.005#)
3676     q = p
3677     p(0) = p(0) - 0.0025#
3678     p(1) = p(1) - 0.0025#
3679     q(0) = q(0) + 0.0025#
3680     q(1) = q(1) + 0.0025#
3681     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3682     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3684     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3685     EndEntity
3686     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3687     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3688     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3690     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3692     doc.SketchManager.InsertSketch True
3693     Set feature = NewestFeature()
3694     Remember "boss_profile", feature
3695     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
3696     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3698     doc.ClearSelection2 True
3699     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3701     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3703     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
3704     Remember "boss", feature
3705     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
3706     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3708     doc.ClearSelection2 True
3709     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
3711     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3713     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
3714     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3716     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
3718     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
3719     Remember "4", feature
End Sub

Private Sub Build24()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3727     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
3728     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3730     doc.ClearSelection2 True
3731     StartSketch "XY", Nothing, 0.0#
3732     p = LocalPoint(0.0#, 0.0#, 0.0#)
3733     q = p
3734     p(0) = p(0) - 0.01#
3735     p(1) = p(1) - 0.015#
3736     q(0) = q(0) + 0.01#
3737     q(1) = q(1) + 0.015#
3738     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3739     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3741     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3742     EndEntity
3743     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3744     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3745     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3747     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3749     doc.SketchManager.InsertSketch True
3750     Set feature = NewestFeature()
3751     Remember "0", feature
3752     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
3753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3755     doc.ClearSelection2 True
3756     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3758     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3760     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
3761     Remember "1", feature
3762     apiInputs = "op=2 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 15, 5], ""h"": 5, ""type"": ""rect_center"", ""w"": 6}], ""kind"": ""sketch"", ""name"": ""boss_profile"", ""on_face"": {""face"": {""contains"": [0, 15, 5], ""normal"": ""+Y""}}, ""plane"": ""XY"", ""type"": ""sketch""}"
3763     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3765     doc.ClearSelection2 True
3766     StartSketch "XY", Geom("face", 0.0#, 0.015#, 0.005#, 0, 1, 0), 0.0#
3767     p = LocalPoint(0.0#, 0.015#, 0.005#)
3768     q = p
3769     p(0) = p(0) - 0.003#
3770     p(1) = p(1) - 0.0025#
3771     q(0) = q(0) + 0.003#
3772     q(1) = q(1) + 0.0025#
3773     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3774     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
3776     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
3777     EndEntity
3778     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
3779     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
3780     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
3782     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3784     doc.SketchManager.InsertSketch True
3785     Set feature = NewestFeature()
3786     Remember "boss_profile", feature
3787     apiInputs = "op=3 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""name"": ""boss"", ""op"": ""join"", ""profile"": ""last"", ""type"": ""extrude""}"
3788     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3790     doc.ClearSelection2 True
3791     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3793     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
3795     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, True, True, True, 0, 0#, False)
3796     Remember "boss", feature
3797     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""boss""], ""plane"": ""XZ""}, ""type"": ""app_specific""}"
3798     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3800     doc.ClearSelection2 True
3801     Set feature = ReferencePlane("XZ", 0.0#)
    stepLabel = currentIdentity & ": ClearSelection2"
3803     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3805     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
3806     Set feature = Ref("boss")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3808     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
3810     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
3811     Remember "4", feature
End Sub

Private Sub Build25()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
3820     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
3821     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3823     doc.ClearSelection2 True
3824     StartSketch "XY", Nothing, 0.0#
3825     p = LocalPoint(0.0#, 0.0#, 0.0#)
3826     q = LocalPoint(0.03#, 0.0#, 0.0#)
3827     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3828     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3830     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3831     EndEntity
3832     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3834     segment.ConstructionGeometry = False
3835     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3836     p = LocalPoint(0.03#, 0.0#, 0.0#)
3837     q = LocalPoint(0.04#, 0.01#, 0.0#)
3838     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
3839     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
3840     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
3842     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
3843     EndEntity
3844     Require segment, "Sketch entity creation failed"
3845     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
3846     p = LocalPoint(0.04#, 0.01#, 0.0#)
3847     q = LocalPoint(0.04#, 0.03#, 0.0#)
3848     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3849     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3851     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3852     EndEntity
3853     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3855     segment.ConstructionGeometry = False
3856     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3858     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3860     doc.SketchManager.InsertSketch True
3861     Set feature = NewestFeature()
3862     Remember "path", feature
3863     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3864     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3866     doc.ClearSelection2 True
3867     StartSketch "YZ", Nothing, 0.0#
3868     p = LocalPoint(0.0#, 0.0#, 0.0#)
3869     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.002#)
3870     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3872     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.002#)
3873     EndEntity
3874     Require segment, "Sketch entity creation failed"
3875     Dimension segment, 0.004#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3877     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3879     doc.SketchManager.InsertSketch True
3880     Set feature = NewestFeature()
3881     Remember "profile", feature
3882     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3883     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3885     doc.ClearSelection2 True
3886     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3888     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3889     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3891     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3893     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3894     Remember "2", feature
End Sub

Private Sub Build26()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim middle As Variant
3903     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [30, 0, 0], ""type"": ""line""}, {""a"": [30, 0, 0], ""b"": [40, 10, 0], ""c"": [30, 10, 0], ""r"": 10, ""type"": ""arc""}, {""a"": [40, 10, 0], ""b"": [40, 30, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""plane"": ""XY"", ""type"": ""sketch""}"
3904     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3906     doc.ClearSelection2 True
3907     StartSketch "XY", Nothing, 0.0#
3908     p = LocalPoint(0.0#, 0.0#, 0.0#)
3909     q = LocalPoint(0.03#, 0.0#, 0.0#)
3910     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3911     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3913     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3914     EndEntity
3915     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3917     segment.ConstructionGeometry = False
3918     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
3919     p = LocalPoint(0.03#, 0.0#, 0.0#)
3920     q = LocalPoint(0.04#, 0.01#, 0.0#)
3921     middle = LocalPoint(0.03707106781186548#, 0.0029289321881345253#, 0.0#)
3922     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2)) & "," & CStr(middle(0)) & "," & CStr(middle(1)) & "," & CStr(middle(2))
3923     BeginEntity
    stepLabel = currentIdentity & ": Create3PointArc" & " " & apiInputs & " " & callInputs
3925     Set segment = doc.SketchManager.Create3PointArc(p(0), p(1), p(2), q(0), q(1), q(2), middle(0), middle(1), middle(2))
3926     EndEntity
3927     Require segment, "Sketch entity creation failed"
3928     Dimension segment, 0.01#, middle(0), middle(1), middle(2)
3929     p = LocalPoint(0.04#, 0.01#, 0.0#)
3930     q = LocalPoint(0.04#, 0.03#, 0.0#)
3931     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3932     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
3934     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
3935     EndEntity
3936     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
3938     segment.ConstructionGeometry = False
3939     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3941     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3943     doc.SketchManager.InsertSketch True
3944     Set feature = NewestFeature()
3945     Remember "path", feature
3946     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
3947     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3949     doc.ClearSelection2 True
3950     StartSketch "YZ", Nothing, 0.0#
3951     p = LocalPoint(0.0#, 0.0#, 0.0#)
3952     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
3953     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
3955     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
3956     EndEntity
3957     Require segment, "Sketch entity creation failed"
3958     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
3960     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
3962     doc.SketchManager.InsertSketch True
3963     Set feature = NewestFeature()
3964     Remember "profile", feature
3965     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
3966     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3968     doc.ClearSelection2 True
3969     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3971     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
3972     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
3974     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
3976     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
3977     Remember "2", feature
End Sub

Private Sub Build27()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
3986     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
3987     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
3989     doc.ClearSelection2 True
3990     StartSketch "XY", Nothing, 0.0#
3991     p = LocalPoint(0.0#, 0.0#, 0.0#)
3992     q = p
3993     p(0) = p(0) - 0.01#
3994     p(1) = p(1) - 0.01#
3995     q(0) = q(0) + 0.01#
3996     q(1) = q(1) + 0.01#
3997     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
3998     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4000     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4001     EndEntity
4002     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4003     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4004     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4006     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4008     doc.SketchManager.InsertSketch True
4009     Set feature = NewestFeature()
4010     Remember "bottom", feature
4011     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 30], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 30}, ""type"": ""sketch""}"
4012     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4014     doc.ClearSelection2 True
4015     StartSketch "XY", Nothing, 0.03#
4016     p = LocalPoint(0.0#, 0.0#, 0.03#)
4017     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4018     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4020     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4021     EndEntity
4022     Require segment, "Sketch entity creation failed"
4023     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4025     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4027     doc.SketchManager.InsertSketch True
4028     Set feature = NewestFeature()
4029     Remember "top", feature
4030     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4031     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4033     doc.ClearSelection2 True
4034     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4036     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4037     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4039     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4041     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4042     Remember "2", feature
End Sub

Private Sub Build28()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4051     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 20, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""name"": ""bottom"", ""plane"": ""XY"", ""type"": ""sketch""}"
4052     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4054     doc.ClearSelection2 True
4055     StartSketch "XY", Nothing, 0.0#
4056     p = LocalPoint(0.0#, 0.0#, 0.0#)
4057     q = p
4058     p(0) = p(0) - 0.01#
4059     p(1) = p(1) - 0.01#
4060     q(0) = q(0) + 0.01#
4061     q(1) = q(1) + 0.01#
4062     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4063     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4065     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4066     EndEntity
4067     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4068     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4069     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4071     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4073     doc.SketchManager.InsertSketch True
4074     Set feature = NewestFeature()
4075     Remember "bottom", feature
4076     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 40], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""top"", ""plane"": {""base"": ""XY"", ""offset"": 40}, ""type"": ""sketch""}"
4077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4079     doc.ClearSelection2 True
4080     StartSketch "XY", Nothing, 0.04#
4081     p = LocalPoint(0.0#, 0.0#, 0.04#)
4082     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4083     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4085     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4086     EndEntity
4087     Require segment, "Sketch entity creation failed"
4088     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4090     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4092     doc.SketchManager.InsertSketch True
4093     Set feature = NewestFeature()
4094     Remember "top", feature
4095     apiInputs = "op=2 inputs(mm)={""kind"": ""loft"", ""profiles"": [""bottom"", ""top""], ""type"": ""loft""}"
4096     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4098     doc.ClearSelection2 True
4099     Set feature = Ref("bottom")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4101     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Loft selection failed"
4102     Set feature = Ref("top")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4104     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Loft selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionBlend2"
4106     Set feature = doc.FeatureManager.InsertProtrusionBlend2(False, True, False, 1, 0, 0, 1, 1, True, True, False, 0, 0, 0, True, True, True, 0)
4107     Remember "2", feature
End Sub

Private Sub Build29()

End Sub

Private Sub Build30()

End Sub

Private Sub Build31()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
4122     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 15], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 15}, ""type"": ""sketch""}"
4123     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4125     doc.ClearSelection2 True
4126     StartSketch "XY", Nothing, 0.015#
4127     p = LocalPoint(0.0#, 0.0#, 0.015#)
4128     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4129     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4131     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4132     EndEntity
4133     Require segment, "Sketch entity creation failed"
4134     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4136     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4138     doc.SketchManager.InsertSketch True
4139     Set feature = NewestFeature()
4140     Remember "0", feature
4141     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4142     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4144     doc.ClearSelection2 True
4145     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4147     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4149     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4150     Remember "1", feature
End Sub

Private Sub Build32()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
4157     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 20], ""r"": 5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": {""base"": ""XY"", ""offset"": 20}, ""type"": ""sketch""}"
4158     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4160     doc.ClearSelection2 True
4161     StartSketch "XY", Nothing, 0.02#
4162     p = LocalPoint(0.0#, 0.0#, 0.02#)
4163     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.005#)
4164     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4166     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.005#)
4167     EndEntity
4168     Require segment, "Sketch entity creation failed"
4169     Dimension segment, 0.01#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4171     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4173     doc.SketchManager.InsertSketch True
4174     Set feature = NewestFeature()
4175     Remember "0", feature
4176     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 5, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4177     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4179     doc.ClearSelection2 True
4180     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4182     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4184     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.005#, 0.005#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4185     Remember "1", feature
End Sub

Private Sub Build33()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
4193     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 10], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
4194     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4196     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4198     doc.SketchManager.Insert3DSketch True
4199     p = Array(0.0#, 0.0#, 0.0#)
4200     q = Array(0.02#, 0.0#, 0.0#)
4201     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4202     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4204     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4205     EndEntity
4206     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4208     segment.ConstructionGeometry = False
4209     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4210     p = Array(0.02#, 0.0#, 0.0#)
4211     q = Array(0.02#, 0.02#, 0.01#)
4212     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4213     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4215     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4216     EndEntity
4217     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4219     segment.ConstructionGeometry = False
4220     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4222     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4224     doc.SketchManager.Insert3DSketch True
4225     Set feature = NewestFeature()
4226     Remember "path", feature
4227     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4230     doc.ClearSelection2 True
4231     StartSketch "YZ", Nothing, 0.0#
4232     p = LocalPoint(0.0#, 0.0#, 0.0#)
4233     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
4234     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4236     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
4237     EndEntity
4238     Require segment, "Sketch entity creation failed"
4239     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4241     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4243     doc.SketchManager.InsertSketch True
4244     Set feature = NewestFeature()
4245     Remember "profile", feature
4246     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4247     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4249     doc.ClearSelection2 True
4250     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4252     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4253     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4255     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4257     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4258     Remember "2", feature
End Sub

Private Sub Build34()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
4266     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [20, 0, 0], ""type"": ""line""}, {""a"": [20, 0, 0], ""b"": [20, 20, 15], ""type"": ""line""}], ""kind"": ""sketch"", ""name"": ""path"", ""three_d"": true}"
4267     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4269     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4271     doc.SketchManager.Insert3DSketch True
4272     p = Array(0.0#, 0.0#, 0.0#)
4273     q = Array(0.02#, 0.0#, 0.0#)
4274     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4275     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4277     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4278     EndEntity
4279     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4281     segment.ConstructionGeometry = False
4282     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
4283     p = Array(0.02#, 0.0#, 0.0#)
4284     q = Array(0.02#, 0.02#, 0.015#)
4285     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4286     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
4288     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
4289     EndEntity
4290     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
4292     segment.ConstructionGeometry = False
4293     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4295     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Insert3DSketch" & " " & apiInputs & " " & callInputs
4297     doc.SketchManager.Insert3DSketch True
4298     Set feature = NewestFeature()
4299     Remember "path", feature
4300     apiInputs = "op=1 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 1.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""name"": ""profile"", ""plane"": {""normal"": ""X"", ""origin"": [0, 0, 0]}, ""type"": ""sketch""}"
4301     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4303     doc.ClearSelection2 True
4304     StartSketch "YZ", Nothing, 0.0#
4305     p = LocalPoint(0.0#, 0.0#, 0.0#)
4306     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0015#)
4307     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4309     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0015#)
4310     EndEntity
4311     Require segment, "Sketch entity creation failed"
4312     Dimension segment, 0.003#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4314     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4316     doc.SketchManager.InsertSketch True
4317     Set feature = NewestFeature()
4318     Remember "profile", feature
4319     apiInputs = "op=2 inputs(mm)={""kind"": ""sweep"", ""path"": ""path"", ""profile"": ""profile"", ""type"": ""sweep""}"
4320     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4322     doc.ClearSelection2 True
4323     Set feature = Ref("profile")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4325     If Not feature.Select2(False, 1) Then Err.Raise 5, , "Sweep selection failed"
4326     Set feature = Ref("path")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4328     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Sweep selection failed"
    stepLabel = currentIdentity & ": InsertProtrusionSwept3"
4330     Set feature = doc.FeatureManager.InsertProtrusionSwept3(False, False, 0, False, False, 0, 0, False, 0#, 0#, 0, 0, True, True, True, 0#, True)
4331     Remember "2", feature
End Sub

Private Sub Build35()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4340     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4343     doc.ClearSelection2 True
4344     StartSketch "XY", Nothing, 0.0#
4345     p = LocalPoint(0.0#, 0.0#, 0.0#)
4346     q = p
4347     p(0) = p(0) - 0.01#
4348     p(1) = p(1) - 0.015#
4349     q(0) = q(0) + 0.01#
4350     q(1) = q(1) + 0.015#
4351     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4352     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4354     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4355     EndEntity
4356     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4357     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4358     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4360     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4362     doc.SketchManager.InsertSketch True
4363     Set feature = NewestFeature()
4364     Remember "0", feature
4365     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4366     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4368     doc.ClearSelection2 True
4369     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4371     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4373     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4374     Remember "1", feature
4375     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
4376     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4378     doc.ClearSelection2 True
4379     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4381     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4383     doc.GraphicsRedraw2
4384     Set feature = lastFeature
4385     Remember "2", feature
End Sub

Private Sub Build36()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
4394     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""h"": 30, ""type"": ""rect_center"", ""w"": 20}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4395     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4397     doc.ClearSelection2 True
4398     StartSketch "XY", Nothing, 0.0#
4399     p = LocalPoint(0.0#, 0.0#, 0.0#)
4400     q = p
4401     p(0) = p(0) - 0.01#
4402     p(1) = p(1) - 0.015#
4403     q(0) = q(0) + 0.01#
4404     q(1) = q(1) + 0.015#
4405     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4406     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4408     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4409     EndEntity
4410     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4411     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4412     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4414     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4416     doc.SketchManager.InsertSketch True
4417     Set feature = NewestFeature()
4418     Remember "0", feature
4419     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 10, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4420     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4422     doc.ClearSelection2 True
4423     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4425     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4427     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.01#, 0.01#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4428     Remember "1", feature
4429     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""red"", ""target"": ""part""}, ""type"": ""app_specific""}"
4430     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4432     doc.ClearSelection2 True
4433     Set support = PartDocument(doc)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4435     support.MaterialPropertyValues = DoubleValues(Array(1, 0, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4437     doc.GraphicsRedraw2
4438     Set feature = lastFeature
4439     Remember "2", feature
4440     apiInputs = "op=3 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}}, ""type"": ""app_specific""}"
4441     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4443     doc.ClearSelection2 True
4444     Set support = Geom("face", 0.0#, 0.0#, 0.01#, 0, 0, 1)
    stepLabel = currentIdentity & ": MaterialPropertyValues"
4446     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
4448     doc.GraphicsRedraw2
4449     Set feature = lastFeature
4450     Remember "3", feature
End Sub

Private Sub Build37()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
4457     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""c"": [0, 0, 0], ""r"": 2.5, ""type"": ""circle""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4458     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4460     doc.ClearSelection2 True
4461     StartSketch "XY", Nothing, 0.0#
4462     p = LocalPoint(0.0#, 0.0#, 0.0#)
4463     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(0.0025#)
4464     BeginEntity
    stepLabel = currentIdentity & ": CreateCircleByRadius" & " " & apiInputs & " " & callInputs
4466     Set segment = doc.SketchManager.CreateCircleByRadius(p(0), p(1), p(2), 0.0025#)
4467     EndEntity
4468     Require segment, "Sketch entity creation failed"
4469     Dimension segment, 0.005#, p(0) + 0.01, p(1) + 0.01, p(2)
    stepLabel = currentIdentity & ": ClearSelection2"
4471     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4473     doc.SketchManager.InsertSketch True
4474     Set feature = NewestFeature()
4475     Remember "0", feature
4476     apiInputs = "op=1 inputs(mm)={""direction"": ""+"", ""distance"": 20, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
4477     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4479     doc.ClearSelection2 True
4480     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
4482     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
4484     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.02#, 0.02#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
4485     Remember "1", feature
End Sub

Private Sub Build38()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4493     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4494     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4496     doc.ClearSelection2 True
4497     StartSketch "XY", Nothing, 0.0#
4498     p = LocalPoint(0.0#, 0.0#, 0.0#)
4499     q = LocalPoint(0.1#, 0.06#, 0.0#)
4500     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4501     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4503     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4504     EndEntity
4505     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4506     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4507     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4509     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4511     doc.SketchManager.InsertSketch True
4512     Set feature = NewestFeature()
4513     Remember "0", feature
4514     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4515     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4517     doc.ClearSelection2 True
4518     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4519     Remember "1", feature
End Sub

Private Sub Build39()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4527     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4528     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4530     doc.ClearSelection2 True
4531     StartSketch "XY", Nothing, 0.0#
4532     p = LocalPoint(0.0#, 0.0#, 0.0#)
4533     q = LocalPoint(0.1#, 0.06#, 0.0#)
4534     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4535     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4537     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4538     EndEntity
4539     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4540     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4541     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4543     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4545     doc.SketchManager.InsertSketch True
4546     Set feature = NewestFeature()
4547     Remember "0", feature
4548     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2.5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4549     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4551     doc.ClearSelection2 True
4552     Set feature = BaseFlange(0.0025#, 0.001#, 0.44#, 2, 1, 0.0#)
4553     Remember "1", feature
End Sub

Private Sub Build40()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4562     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4563     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4565     doc.ClearSelection2 True
4566     StartSketch "XY", Nothing, 0.0#
4567     p = LocalPoint(0.0#, 0.0#, 0.0#)
4568     q = LocalPoint(0.1#, 0.06#, 0.0#)
4569     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4570     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4572     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4573     EndEntity
4574     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4575     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4576     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4578     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4580     doc.SketchManager.InsertSketch True
4581     Set feature = NewestFeature()
4582     Remember "0", feature
4583     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4586     doc.ClearSelection2 True
4587     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4588     Remember "1", feature
4589     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4590     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4592     doc.ClearSelection2 True
4593     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4594     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4595     Remember "2", feature
End Sub

Private Sub Build41()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4604     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4605     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4607     doc.ClearSelection2 True
4608     StartSketch "XY", Nothing, 0.0#
4609     p = LocalPoint(0.0#, 0.0#, 0.0#)
4610     q = LocalPoint(0.1#, 0.06#, 0.0#)
4611     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4612     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4614     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4615     EndEntity
4616     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4617     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4618     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4620     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4622     doc.SketchManager.InsertSketch True
4623     Set feature = NewestFeature()
4624     Remember "0", feature
4625     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4626     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4628     doc.ClearSelection2 True
4629     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4630     Remember "1", feature
4631     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 25, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4632     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4634     doc.ClearSelection2 True
4635     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4636     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.025#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4637     Remember "2", feature
End Sub

Private Sub Build42()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4646     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4647     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4649     doc.ClearSelection2 True
4650     StartSketch "XY", Nothing, 0.0#
4651     p = LocalPoint(0.0#, 0.0#, 0.0#)
4652     q = LocalPoint(0.1#, 0.06#, 0.0#)
4653     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4654     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4656     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4657     EndEntity
4658     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4659     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4660     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4662     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4664     doc.SketchManager.InsertSketch True
4665     Set feature = NewestFeature()
4666     Remember "0", feature
4667     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4668     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4670     doc.ClearSelection2 True
4671     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4672     Remember "1", feature
4673     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 60, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4674     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4676     doc.ClearSelection2 True
4677     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4678     Set feature = EdgeFlange(segment, 1.0471975511965976#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4679     Remember "2", feature
End Sub

Private Sub Build43()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4688     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4689     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4691     doc.ClearSelection2 True
4692     StartSketch "XY", Nothing, 0.0#
4693     p = LocalPoint(0.0#, 0.0#, 0.0#)
4694     q = LocalPoint(0.1#, 0.06#, 0.0#)
4695     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4696     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4698     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4699     EndEntity
4700     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4701     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4702     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4704     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4706     doc.SketchManager.InsertSketch True
4707     Set feature = NewestFeature()
4708     Remember "0", feature
4709     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4710     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4712     doc.ClearSelection2 True
4713     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4714     Remember "1", feature
4715     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""alternative_default_record_option""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4716     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4718     doc.ClearSelection2 True
4719     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4720     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 2, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4721     Remember "2", feature
End Sub

Private Sub Build44()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4730     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4731     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4733     doc.ClearSelection2 True
4734     StartSketch "XY", Nothing, 0.0#
4735     p = LocalPoint(0.0#, 0.0#, 0.0#)
4736     q = LocalPoint(0.1#, 0.06#, 0.0#)
4737     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4738     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4740     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4741     EndEntity
4742     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4743     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4744     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4746     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4748     doc.SketchManager.InsertSketch True
4749     Set feature = NewestFeature()
4750     Remember "0", feature
4751     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4752     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4754     doc.ClearSelection2 True
4755     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4756     Remember "1", feature
4757     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""alternative_default_record_option"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4758     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4760     doc.ClearSelection2 True
4761     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4762     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 2, 0.0#, 0, 1, 0.0#, 0.0#)
4763     Remember "2", feature
End Sub

Private Sub Build45()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
4773     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4774     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4776     doc.ClearSelection2 True
4777     StartSketch "XY", Nothing, 0.0#
4778     p = LocalPoint(0.0#, 0.0#, 0.0#)
4779     q = LocalPoint(0.1#, 0.06#, 0.0#)
4780     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4781     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4783     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4784     EndEntity
4785     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4786     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4787     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4789     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4791     doc.SketchManager.InsertSketch True
4792     Set feature = NewestFeature()
4793     Remember "0", feature
4794     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4795     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4797     doc.ClearSelection2 True
4798     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4799     Remember "1", feature
4800     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""from_corner"": [0, 60, 2], ""height"": 20, ""height_datum"": ""default"", ""offset"": 20, ""width"": 50, ""width_type"": ""width""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4801     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4803     doc.ClearSelection2 True
4804     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4805     span = FlangeSpan(segment, "width", Array(0.0#, 0.06#, 0.002#), 0.02#, 0.05#)
4806     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4807     Remember "2", feature
End Sub

Private Sub Build46()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim span As Variant
4817     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4818     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4820     doc.ClearSelection2 True
4821     StartSketch "XY", Nothing, 0.0#
4822     p = LocalPoint(0.0#, 0.0#, 0.0#)
4823     q = LocalPoint(0.1#, 0.06#, 0.0#)
4824     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4825     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4827     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4828     EndEntity
4829     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4830     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4831     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4833     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4835     doc.SketchManager.InsertSketch True
4836     Set feature = NewestFeature()
4837     Remember "0", feature
4838     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4841     doc.ClearSelection2 True
4842     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4843     Remember "1", feature
4844     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default"", ""offset1"": 10, ""offset2"": 30, ""width_type"": ""offset""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4845     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4847     doc.ClearSelection2 True
4848     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4849     span = FlangeSpan(segment, "offset", Empty, 0.01#, 0.03#)
4850     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, span(0), span(1), 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4851     Remember "2", feature
End Sub

Private Sub Build47()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4860     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4861     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4863     doc.ClearSelection2 True
4864     StartSketch "XY", Nothing, 0.0#
4865     p = LocalPoint(0.0#, 0.0#, 0.0#)
4866     q = LocalPoint(0.1#, 0.06#, 0.0#)
4867     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4868     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4870     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4871     EndEntity
4872     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4873     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4874     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4876     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4878     doc.SketchManager.InsertSketch True
4879     Set feature = NewestFeature()
4880     Remember "0", feature
4881     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4882     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4884     doc.ClearSelection2 True
4885     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4886     Remember "1", feature
4887     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief_depth"": 1, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4890     doc.ClearSelection2 True
4891     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4892     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.001#, 0.001#)
4893     Remember "2", feature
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
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4930     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4933     doc.ClearSelection2 True
4934     StartSketch "XY", Nothing, 0.0#
4935     p = LocalPoint(0.0#, 0.0#, 0.0#)
4936     q = LocalPoint(0.1#, 0.06#, 0.0#)
4937     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4938     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4940     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4941     EndEntity
4942     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4943     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4944     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4946     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4948     doc.SketchManager.InsertSketch True
4949     Set feature = NewestFeature()
4950     Remember "0", feature
4951     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4952     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4954     doc.ClearSelection2 True
4955     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
4956     Remember "1", feature
4957     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4958     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4960     doc.ClearSelection2 True
4961     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
4962     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
4963     Remember "2", feature
4964     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
4965     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4967     doc.ClearSelection2 True
4968     p = Array(0.05#, 0.06#, 0.022#)
4969     p(2) = FlangeTop(p(2), 2, 1)
4970     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, -1)
4971     Remember "3", feature
End Sub

Private Sub Build56()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
4980     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
4981     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
4983     doc.ClearSelection2 True
4984     StartSketch "XY", Nothing, 0.0#
4985     p = LocalPoint(0.0#, 0.0#, 0.0#)
4986     q = LocalPoint(0.1#, 0.06#, 0.0#)
4987     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
4988     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
4990     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
4991     EndEntity
4992     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
4993     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
4994     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
4996     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
4998     doc.SketchManager.InsertSketch True
4999     Set feature = NewestFeature()
5000     Remember "0", feature
5001     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5002     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5004     doc.ClearSelection2 True
5005     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5006     Remember "1", feature
5007     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5008     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5010     doc.ClearSelection2 True
5011     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5012     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5013     Remember "2", feature
5014     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1.5, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5015     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5017     doc.ClearSelection2 True
5018     p = Array(0.05#, 0.06#, 0.022#)
5019     p(2) = FlangeTop(p(2), 2, 1)
5020     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.0015#, 1, -1)
5021     Remember "3", feature
End Sub

Private Sub Build57()

End Sub

Private Sub Build58()

End Sub

Private Sub Build59()

End Sub

Private Sub Build60()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5042     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5043     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5045     doc.ClearSelection2 True
5046     StartSketch "XY", Nothing, 0.0#
5047     p = LocalPoint(0.0#, 0.0#, 0.0#)
5048     q = LocalPoint(0.1#, 0.06#, 0.0#)
5049     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5050     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5052     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5053     EndEntity
5054     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5055     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5056     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5058     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5060     doc.SketchManager.InsertSketch True
5061     Set feature = NewestFeature()
5062     Remember "0", feature
5063     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5064     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5066     doc.ClearSelection2 True
5067     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5068     Remember "1", feature
5069     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5070     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5072     doc.ClearSelection2 True
5073     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5074     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5075     Remember "2", feature
5076     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""+Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 8}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5077     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5079     doc.ClearSelection2 True
5080     p = Array(0.05#, 0.06#, 0.022#)
5081     p(2) = FlangeTop(p(2), 2, 1)
5082     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.008#, 0.001#, 1, 1)
5083     Remember "3", feature
End Sub

Private Sub Build61()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5092     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5093     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5095     doc.ClearSelection2 True
5096     StartSketch "XY", Nothing, 0.0#
5097     p = LocalPoint(0.0#, 0.0#, 0.0#)
5098     q = LocalPoint(0.1#, 0.06#, 0.0#)
5099     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5100     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5102     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5103     EndEntity
5104     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5105     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5106     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5108     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5110     doc.SketchManager.InsertSketch True
5111     Set feature = NewestFeature()
5112     Remember "0", feature
5113     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5114     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5116     doc.ClearSelection2 True
5117     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5118     Remember "1", feature
5119     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5120     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5122     doc.ClearSelection2 True
5123     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5124     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 0, 1, 0.0#, 0.0#)
5125     Remember "2", feature
5126     apiInputs = "op=3 inputs(mm)={""action"": ""hem"", ""app"": {""direction"": ""-Y"", ""edge"": {""edge"": {""dir"": ""X"", ""through"": [50, 60, 22]}, ""feature"": ""flange_free_edge""}, ""gap"": 1, ""hem_type"": ""single"", ""length"": 12}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5127     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5129     doc.ClearSelection2 True
5130     p = Array(0.05#, 0.06#, 0.022#)
5131     p(2) = FlangeTop(p(2), 2, 1)
5132     Set feature = HemFeature(p(0), p(1), p(2), 1, 0, 0, 0, 0.012#, 0.001#, 1, -1)
5133     Remember "3", feature
End Sub

Private Sub Build62()

End Sub

Private Sub Build63()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5146     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5147     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5149     doc.ClearSelection2 True
5150     StartSketch "XY", Nothing, 0.0#
5151     p = LocalPoint(0.0#, 0.0#, 0.0#)
5152     q = LocalPoint(0.1#, 0.06#, 0.0#)
5153     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5154     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5156     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5157     EndEntity
5158     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5159     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5160     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5162     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5164     doc.SketchManager.InsertSketch True
5165     Set feature = NewestFeature()
5166     Remember "0", feature
5167     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5168     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5170     doc.ClearSelection2 True
5171     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5172     Remember "1", feature
5173     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5174     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5176     doc.ClearSelection2 True
5177     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5178     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 3, 0.003#, 0.001#)
5179     Remember "2", feature
End Sub

Private Sub Build64()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5188     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5189     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5191     doc.ClearSelection2 True
5192     StartSketch "XY", Nothing, 0.0#
5193     p = LocalPoint(0.0#, 0.0#, 0.0#)
5194     q = LocalPoint(0.1#, 0.06#, 0.0#)
5195     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5196     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5198     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5199     EndEntity
5200     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5201     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5202     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5204     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5206     doc.SketchManager.InsertSketch True
5207     Set feature = NewestFeature()
5208     Remember "0", feature
5209     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5210     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5212     doc.ClearSelection2 True
5213     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5214     Remember "1", feature
5215     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""straight"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5216     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5218     doc.ClearSelection2 True
5219     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5220     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
5221     Remember "2", feature
End Sub

Private Sub Build65()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5230     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5231     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5233     doc.ClearSelection2 True
5234     StartSketch "XY", Nothing, 0.0#
5235     p = LocalPoint(0.0#, 0.0#, 0.0#)
5236     q = LocalPoint(0.1#, 0.06#, 0.0#)
5237     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5238     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5240     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5241     EndEntity
5242     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5243     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5244     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5246     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5248     doc.SketchManager.InsertSketch True
5249     Set feature = NewestFeature()
5250     Remember "0", feature
5251     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5254     doc.ClearSelection2 True
5255     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5256     Remember "1", feature
5257     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""default"", ""bend_relief_width"": 3, ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5258     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5260     doc.ClearSelection2 True
5261     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5262     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 2, 1, 0.003#, 0.001#)
5263     Remember "2", feature
End Sub

Private Sub Build66()
    Dim feature As Object
    Dim segment As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5272     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5273     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5275     doc.ClearSelection2 True
5276     StartSketch "XY", Nothing, 0.0#
5277     p = LocalPoint(0.0#, 0.0#, 0.0#)
5278     q = LocalPoint(0.1#, 0.06#, 0.0#)
5279     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5280     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5282     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5283     EndEntity
5284     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5285     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5286     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5288     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5290     doc.SketchManager.InsertSketch True
5291     Set feature = NewestFeature()
5292     Remember "0", feature
5293     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5294     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5296     doc.ClearSelection2 True
5297     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5298     Remember "1", feature
5299     apiInputs = "op=2 inputs(mm)={""action"": ""flange"", ""app"": {""angle"": 90, ""bend_position"": ""default"", ""bend_relief"": ""round"", ""bend_relief_width"": ""default"", ""direction"": ""+Z"", ""edges"": [{""edge"": {""dir"": ""X"", ""through"": [50, 60, 2]}}], ""height"": 20, ""height_datum"": ""default""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5300     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5302     doc.ClearSelection2 True
5303     Set segment = Geom("edge", 0.05#, 0.06#, 0.002#, 1, 0, 0)
5304     Set feature = EdgeFlange(segment, 1.5707963267948966#, 0.02#, 2, 1, Empty, Empty, 1, 1, 0.0#, 1, 3, 0.0#, 0.0#)
5305     Remember "2", feature
End Sub

Private Sub Build67()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5313     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5314     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5316     doc.ClearSelection2 True
5317     StartSketch "XY", Nothing, 0.0#
5318     p = LocalPoint(0.0#, 0.0#, 0.0#)
5319     q = LocalPoint(0.1#, 0.06#, 0.0#)
5320     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5321     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5323     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5324     EndEntity
5325     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5326     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5327     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5329     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5331     doc.SketchManager.InsertSketch True
5332     Set feature = NewestFeature()
5333     Remember "0", feature
5334     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5335     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5337     doc.ClearSelection2 True
5338     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5339     Remember "1", feature
5340     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5341     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5343     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5345     doc.ClearSelection2 True
5346     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
5347     Set feature = BreakCornerFeature(0.003#)
5348     Remember "2", feature
End Sub

Private Sub Build68()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5356     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5357     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5359     doc.ClearSelection2 True
5360     StartSketch "XY", Nothing, 0.0#
5361     p = LocalPoint(0.0#, 0.0#, 0.0#)
5362     q = LocalPoint(0.1#, 0.06#, 0.0#)
5363     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5364     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5366     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5367     EndEntity
5368     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5369     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5370     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5372     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5374     doc.SketchManager.InsertSketch True
5375     Set feature = NewestFeature()
5376     Remember "0", feature
5377     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5378     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5380     doc.ClearSelection2 True
5381     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5382     Remember "1", feature
5383     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[100, 60, 2]], ""r"": 5}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5384     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5386     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5388     doc.ClearSelection2 True
5389     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), False, 0
5390     Set feature = BreakCornerFeature(0.005#)
5391     Remember "2", feature
End Sub

Private Sub Build69()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
5399     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5400     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5402     doc.ClearSelection2 True
5403     StartSketch "XY", Nothing, 0.0#
5404     p = LocalPoint(0.0#, 0.0#, 0.0#)
5405     q = LocalPoint(0.1#, 0.06#, 0.0#)
5406     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5407     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5409     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5410     EndEntity
5411     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5412     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5413     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5415     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5417     doc.SketchManager.InsertSketch True
5418     Set feature = NewestFeature()
5419     Remember "0", feature
5420     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5421     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5423     doc.ClearSelection2 True
5424     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5425     Remember "1", feature
5426     apiInputs = "op=2 inputs(mm)={""action"": ""corner_round"", ""app"": {""corners"": [[0, 0, 2], [100, 0, 2], [100, 60, 2], [0, 60, 2]], ""r"": 3}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5427     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5429     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5431     doc.ClearSelection2 True
5432     Pick Geom("edge", 0.0#, 0.0#, 0.002#, 0, 0, 1), False, 0
5433     Pick Geom("edge", 0.1#, 0.0#, 0.002#, 0, 0, 1), True, 0
5434     Pick Geom("edge", 0.1#, 0.06#, 0.002#, 0, 0, 1), True, 0
5435     Pick Geom("edge", 0.0#, 0.06#, 0.002#, 0, 0, 1), True, 0
5436     Set feature = BreakCornerFeature(0.003#)
5437     Remember "2", feature
End Sub

Private Sub Build70()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
5446     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5447     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5449     doc.ClearSelection2 True
5450     StartSketch "XY", Nothing, 0.0#
5451     p = LocalPoint(0.0#, 0.0#, 0.0#)
5452     q = LocalPoint(0.1#, 0.06#, 0.0#)
5453     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5454     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5456     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5457     EndEntity
5458     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5459     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5460     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5462     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5464     doc.SketchManager.InsertSketch True
5465     Set feature = NewestFeature()
5466     Remember "0", feature
5467     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5468     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5470     doc.ClearSelection2 True
5471     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5472     Remember "1", feature
5473     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5474     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5476     doc.ClearSelection2 True
5477     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
5478     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5480     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5481     Remember "hole", feature
End Sub

Private Sub Build71()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5492     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5493     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5495     doc.ClearSelection2 True
5496     StartSketch "XY", Nothing, 0.0#
5497     p = LocalPoint(0.0#, 0.0#, 0.0#)
5498     q = LocalPoint(0.1#, 0.06#, 0.0#)
5499     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5500     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5502     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5503     EndEntity
5504     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5505     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5506     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5508     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5510     doc.SketchManager.InsertSketch True
5511     Set feature = NewestFeature()
5512     Remember "0", feature
5513     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5514     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5516     doc.ClearSelection2 True
5517     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5518     Remember "1", feature
5519     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5520     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5522     doc.ClearSelection2 True
5523     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
5524     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5526     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5527     Remember "hole", feature
5528     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
5529     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5531     doc.ClearSelection2 True
5532     Set axis1 = WorldAxis(1, 0, 0)
5533     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5535     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5537     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5539     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5540     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5542     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5544     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
5545     Remember "pattern", feature
End Sub

Private Sub Build72()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5556     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5557     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5559     doc.ClearSelection2 True
5560     StartSketch "XY", Nothing, 0.0#
5561     p = LocalPoint(0.0#, 0.0#, 0.0#)
5562     q = LocalPoint(0.1#, 0.06#, 0.0#)
5563     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5564     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5566     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5567     EndEntity
5568     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5569     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5570     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5572     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5574     doc.SketchManager.InsertSketch True
5575     Set feature = NewestFeature()
5576     Remember "0", feature
5577     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5578     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5580     doc.ClearSelection2 True
5581     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5582     Remember "1", feature
5583     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5584     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5586     doc.ClearSelection2 True
5587     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
5588     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5590     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5591     Remember "hole", feature
5592     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
5593     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5595     doc.ClearSelection2 True
5596     Set axis1 = WorldAxis(1, 0, 0)
5597     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5599     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5601     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5603     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5604     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5606     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5608     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
5609     Remember "pattern", feature
5610     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
5611     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5613     doc.ClearSelection2 True
5614     Set feature = ReferencePlane("YZ", 0.05#)
5615     Remember "4", feature
5616     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
5617     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5619     doc.ClearSelection2 True
5620     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
5622     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5624     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5625     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5627     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
5628     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5630     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5632     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5633     Remember "5", feature
End Sub

Private Sub Build73()
    Dim feature As Object
    Dim segments As Variant
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
    Dim axis1 As Object
    Dim axis2 As Object
5644     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""p1"": [0, 0, 0], ""p2"": [100, 60, 0], ""type"": ""rect_2pt""}], ""kind"": ""sketch"", ""plane"": ""XY"", ""type"": ""sketch""}"
5645     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5647     doc.ClearSelection2 True
5648     StartSketch "XY", Nothing, 0.0#
5649     p = LocalPoint(0.0#, 0.0#, 0.0#)
5650     q = LocalPoint(0.1#, 0.06#, 0.0#)
5651     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
5652     BeginEntity
    stepLabel = currentIdentity & ": CreateCornerRectangle" & " " & apiInputs & " " & callInputs
5654     segments = doc.SketchManager.CreateCornerRectangle(p(0), p(1), p(2), q(0), q(1), q(2))
5655     EndEntity
5656     If Not IsArray(segments) Then Err.Raise 5, , "Rectangle creation failed"
5657     Dimension segments(0), Abs(q(0) - p(0)), q(0), p(1) - 0.005, 0#
5658     Dimension segments(1), Abs(q(1) - p(1)), q(0) + 0.005, q(1), 0#
    stepLabel = currentIdentity & ": ClearSelection2"
5660     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
5662     doc.SketchManager.InsertSketch True
5663     Set feature = NewestFeature()
5664     Remember "0", feature
5665     apiInputs = "op=1 inputs(mm)={""action"": ""base_flange"", ""app"": {""bend_radius"": 1, ""bend_relief"": ""default"", ""corner_gap"": 0.5, ""corner_relief"": ""round"", ""corner_relief_size"": 4, ""direction"": ""+Z"", ""k_factor"": 0.44, ""profile"": ""last"", ""thickness"": 2}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5666     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5668     doc.ClearSelection2 True
5669     Set feature = BaseFlange(0.002#, 0.001#, 0.44#, 2, 1, 0.0#)
5670     Remember "1", feature
5671     apiInputs = "op=2 inputs(mm)={""at"": [10, 10, 2], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""name"": ""hole"", ""on_face"": {""face"": {""contains"": [10, 10, 2], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
5672     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5674     doc.ClearSelection2 True
5675     Set support = Geom("face", 0.01#, 0.01#, 0.002#, 0, 0, 1)
5676     HolePosition support, Array(0.01#, 0.01#, 0.002#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
5678     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
5679     Remember "hole", feature
5680     apiInputs = "op=3 inputs(mm)={""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 15}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 15}, ""feature"": ""hole"", ""kind"": ""pattern_rect"", ""name"": ""pattern"", ""type"": ""pattern_rect""}"
5681     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5683     doc.ClearSelection2 True
5684     Set axis1 = WorldAxis(1, 0, 0)
5685     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
5687     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5689     If Not axis1.Select2(False, 1) Then Err.Raise 5, , "Pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5691     If Not axis2.Select2(True, 2) Then Err.Raise 5, , "Pattern axis selection failed"
5692     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5694     If Not feature.Select2(True, 4) Then Err.Raise 5, , "Pattern seed selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
5696     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.015#, 1, 0.015#, False, False, "", "", False, False)
5697     Remember "pattern", feature
5698     apiInputs = "op=4 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""work_plane"", ""params"": {""offset"": 50, ""plane"": ""YZ""}, ""type"": ""app_specific""}"
5699     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5701     doc.ClearSelection2 True
5702     Set feature = ReferencePlane("YZ", 0.05#)
5703     Remember "4", feature
5704     apiInputs = "op=5 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""mirror"", ""params"": {""features"": [""hole"", ""pattern""], ""plane"": {""base"": ""YZ"", ""offset"": 50}}, ""type"": ""app_specific""}"
5705     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5707     doc.ClearSelection2 True
5708     Set feature = ReferencePlane("YZ", 0.05#)
    stepLabel = currentIdentity & ": ClearSelection2"
5710     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5712     If Not feature.Select2(False, 2) Then Err.Raise 5, , "Mirror plane selection failed"
5713     Set feature = Ref("hole")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5715     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
5716     Set feature = Ref("pattern")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
5718     If Not feature.Select2(True, 1) Then Err.Raise 5, , "Mirror seed selection failed"
    stepLabel = currentIdentity & ": InsertMirrorFeature"
5720     Set feature = doc.FeatureManager.InsertMirrorFeature(False, False, False, False)
5721     Remember "5", feature
5722     apiInputs = "op=6 inputs(mm)={""action"": ""flat_pattern"", ""app"": {""save_state"": ""folded""}, ""kind"": ""sheetmetal"", ""type"": ""sheetmetal""}"
5723     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5725     doc.ClearSelection2 True
5726     Set feature = FoldedFlatPattern()
5727     Remember "6", feature
End Sub

Private Sub Build74()
    Dim feature As Object
    Dim transform As Variant
5733     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5734     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5736     doc.ClearSelection2 True
5737     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5738     Set feature = InsertComponent("P01a", "block", transform, True)
5739     Remember "0", feature
5740     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5741     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5743     doc.ClearSelection2 True
5744     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5745     Set feature = InsertComponent("P02a", "ring", transform, False)
5746     Remember "1", feature
End Sub

Private Sub Build75()
    Dim feature As Object
    Dim transform As Variant
5752     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5753     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5755     doc.ClearSelection2 True
5756     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5757     Set feature = InsertComponent("P01a", "block", transform, True)
5758     Remember "0", feature
5759     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5760     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5762     doc.ClearSelection2 True
5763     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5764     Set feature = InsertComponent("P02a", "ring", transform, False)
5765     Remember "1", feature
5766     apiInputs = "op=2 inputs(mm)={""component"": ""block"", ""grounded"": false, ""kind"": ""assembly"", ""type"": ""assembly""}"
5767     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5769     doc.ClearSelection2 True
5770     Set feature = components("block")
5771     Ground feature, False
5772     Remember "2", feature
End Sub

Private Sub Build76()
    Dim feature As Object
    Dim transform As Variant
5778     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5779     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5781     doc.ClearSelection2 True
5782     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5783     Set feature = InsertComponent("P01a", "block", transform, True)
5784     Remember "0", feature
5785     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5786     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5788     doc.ClearSelection2 True
5789     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5790     Set feature = InsertComponent("P02a", "ring", transform, False)
5791     Remember "1", feature
5792     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""grounded"": true, ""kind"": ""assembly"", ""type"": ""assembly""}"
5793     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5795     doc.ClearSelection2 True
5796     Set feature = components("ring")
5797     Ground feature, True
5798     Remember "2", feature
End Sub

Private Sub Build77()
    Dim feature As Object
    Dim transform As Variant
5804     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5805     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5807     doc.ClearSelection2 True
5808     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5809     Set feature = InsertComponent("P01a", "block", transform, True)
5810     Remember "0", feature
5811     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5812     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5814     doc.ClearSelection2 True
5815     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5816     Set feature = InsertComponent("P02a", "ring", transform, False)
5817     Remember "1", feature
5818     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""type"": ""assembly"", ""visible"": false}"
5819     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5821     doc.ClearSelection2 True
5822     Set feature = components("ring")
    stepLabel = currentIdentity & ": Visible"
5824     feature.Visible = 0
5825     Remember "2", feature
End Sub

Private Sub Build78()
    Dim feature As Object
    Dim transform As Variant
5831     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5832     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5834     doc.ClearSelection2 True
5835     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5836     Set feature = InsertComponent("P01a", "block", transform, True)
5837     Remember "0", feature
5838     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5839     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5841     doc.ClearSelection2 True
5842     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5843     Set feature = InsertComponent("P02a", "ring", transform, False)
5844     Remember "1", feature
5845     apiInputs = "op=2 inputs(mm)={""component"": ""ring"", ""kind"": ""assembly"", ""suppressed"": true, ""type"": ""assembly""}"
5846     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5848     doc.ClearSelection2 True
5849     Set feature = components("ring")
    stepLabel = currentIdentity & ": SetSuppression2"
5851     If feature.SetSuppression2(0) <> swSuppressionChangeOk Then Err.Raise 5, , "Component suppression failed: SetSuppression2 did not return swSuppressionChangeOk (2)"
5852     Remember "2", feature
End Sub

Private Sub Build79()
    Dim feature As Object
    Dim transform As Variant
5858     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5859     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5861     doc.ClearSelection2 True
5862     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5863     Set feature = InsertComponent("P01a", "block", transform, True)
5864     Remember "0", feature
5865     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5866     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5868     doc.ClearSelection2 True
5869     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5870     Set feature = InsertComponent("P02a", "ring", transform, False)
5871     Remember "1", feature
5872     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 0, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5873     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5875     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5877     doc.ClearSelection2 True
5878     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
5879     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
5880     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
5881     Remember "2", feature
End Sub

Private Sub Build80()
    Dim feature As Object
    Dim transform As Variant
5887     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5888     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5890     doc.ClearSelection2 True
5891     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5892     Set feature = InsertComponent("P01a", "block", transform, True)
5893     Remember "0", feature
5894     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5895     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5897     doc.ClearSelection2 True
5898     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5899     Set feature = InsertComponent("P02a", "ring", transform, False)
5900     Remember "1", feature
5901     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""offset"": 5, ""type"": ""mate""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5902     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5904     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5906     doc.ClearSelection2 True
5907     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
5908     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), True, 1
5909     Set feature = CreateMate(5, 1, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
5910     Remember "2", feature
End Sub

Private Sub Build81()
    Dim feature As Object
    Dim transform As Variant
5916     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5917     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5919     doc.ClearSelection2 True
5920     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5921     Set feature = InsertComponent("P01a", "block", transform, True)
5922     Remember "0", feature
5923     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5924     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5926     doc.ClearSelection2 True
5927     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5928     Set feature = InsertComponent("P02a", "ring", transform, False)
5929     Remember "1", feature
5930     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 0, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5931     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5933     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5935     doc.ClearSelection2 True
5936     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
5937     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
5938     Set feature = CreateMate(0, 0, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
5939     Remember "2", feature
End Sub

Private Sub Build82()
    Dim feature As Object
    Dim transform As Variant
5945     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5946     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5948     doc.ClearSelection2 True
5949     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5950     Set feature = InsertComponent("P01a", "block", transform, True)
5951     Remember "0", feature
5952     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5953     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5955     doc.ClearSelection2 True
5956     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5957     Set feature = InsertComponent("P02a", "ring", transform, False)
5958     Remember "1", feature
5959     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 0], ""normal"": ""-Z""}}, ""b"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 0], ""normal"": ""-Z""}}, ""offset"": 5, ""type"": ""flush""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5960     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5962     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5964     doc.ClearSelection2 True
5965     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.0#, 0, 0, -1), False, 1
5966     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.0#, 0, 0, -1), True, 1
5967     Set feature = CreateMate(5, 0, False, 0.005#, 0.005#, 0.005#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
5968     Remember "2", feature
End Sub

Private Sub Build83()
    Dim feature As Object
    Dim transform As Variant
5974     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5975     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5977     doc.ClearSelection2 True
5978     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
5979     Set feature = InsertComponent("P01a", "block", transform, True)
5980     Remember "0", feature
5981     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5982     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5984     doc.ClearSelection2 True
5985     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
5986     Set feature = InsertComponent("P02a", "ring", transform, False)
5987     Remember "1", feature
5988     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 30, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
5989     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
5991     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
5993     doc.ClearSelection2 True
5994     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
5995     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
5996     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.5235987755982988#, 0.5235987755982988#, 0.5235987755982988#, False, False, 0)
5997     Remember "2", feature
End Sub

Private Sub Build84()
    Dim feature As Object
    Dim transform As Variant
6003     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6004     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6006     doc.ClearSelection2 True
6007     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6008     Set feature = InsertComponent("P01a", "block", transform, True)
6009     Remember "0", feature
6010     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6011     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6013     doc.ClearSelection2 True
6014     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6015     Set feature = InsertComponent("P02a", "ring", transform, False)
6016     Remember "1", feature
6017     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""block"", ""face"": {""contains"": [0, 0, 10], ""normal"": ""+Z""}}, ""angle"": 45, ""b"": {""component"": ""ring"", ""face"": {""contains"": [25, 0, 40], ""normal"": ""+Z""}}, ""type"": ""angle""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6018     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6020     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6022     doc.ClearSelection2 True
6023     Pick ComponentGeom("block", "face", 0.0#, 0.0#, 0.01#, 0, 0, 1), False, 1
6024     Pick ComponentGeom("ring", "face", 0.025#, 0.0#, 0.04#, 0, 0, 1), True, 1
6025     Set feature = CreateMate(6, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.7853981633974483#, 0.7853981633974483#, 0.7853981633974483#, False, False, 0)
6026     Remember "2", feature
End Sub

Private Sub Build85()
    Dim feature As Object
    Dim transform As Variant
6032     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6033     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6035     doc.ClearSelection2 True
6036     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6037     Set feature = InsertComponent("P03a", "P03a", transform, True)
6038     Remember "0", feature
6039     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6040     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6042     doc.ClearSelection2 True
6043     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6044     Set feature = InsertComponent("P16a", "P16a", transform, False)
6045     Remember "1", feature
6046     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 0, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6047     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6049     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6051     doc.ClearSelection2 True
6052     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6053     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6054     Set feature = CreateMate(1, 2, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6056     doc.ClearSelection2 True
6057     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6058     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6059     Set feature = CreateMate(0, 1, False, 0.0#, 0.0#, 0.0#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6060     Remember "2", feature
End Sub

Private Sub Build86()
    Dim feature As Object
    Dim transform As Variant
6066     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""recipe"": ""P03a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6067     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6069     doc.ClearSelection2 True
6070     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6071     Set feature = InsertComponent("P03a", "P03a", transform, True)
6072     Remember "0", feature
6073     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""default"", ""recipe"": ""P16a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6074     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6076     doc.ClearSelection2 True
6077     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6078     Set feature = InsertComponent("P16a", "P16a", transform, False)
6079     Remember "1", feature
6080     apiInputs = "op=2 inputs(mm)={""constraint"": {""a"": {""component"": ""P16a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 0]}}, ""b"": {""component"": ""P03a"", ""edge"": {""tangent"": [0, 1, 0], ""through"": [2.5, 0, 10]}}, ""offset"": 2, ""type"": ""insert""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6081     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6083     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": ClearSelection2"
6085     doc.ClearSelection2 True
6086     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6087     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6088     Set feature = CreateMate(1, 2, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6090     doc.ClearSelection2 True
6091     Pick ComponentGeom("P16a", "edge", 0.0025#, 0.0#, 0.0#, 0, 1, 0), False, 1
6092     Pick ComponentGeom("P03a", "edge", 0.0025#, 0.0#, 0.01#, 0, 1, 0), True, 1
6093     Set feature = CreateMate(5, 1, False, 0.002#, 0.002#, 0.002#, 1, 1, 0.0#, 0.0#, 0.0#, False, False, 0)
6094     Remember "2", feature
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
6111     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6112     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6114     doc.ClearSelection2 True
6115     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6116     Set feature = InsertComponent("P01a", "block", transform, True)
6117     Remember "0", feature
6118     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6119     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6121     doc.ClearSelection2 True
6122     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6123     Set feature = InsertComponent("P02a", "ring", transform, False)
6124     Remember "1", feature
6125     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 3, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
6126     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6128     doc.ClearSelection2 True
6129     Set axis1 = WorldAxis(1, 0, 0)
6130     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6132     doc.ClearSelection2 True
6133     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
6135     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
6137     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
6139     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6141     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6143     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6145     Set feature = doc.FeatureManager.FeatureLinearPattern3(3, 0.07#, 1, 0.07#, False, False, "", "", False, False)
6146     Remember "2", feature
End Sub

Private Sub Build90()
    Dim data As Object
    Dim feature As Object
    Dim axis1 As Object
    Dim axis2 As Object
    Dim transform As Variant
6155     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6156     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6158     doc.ClearSelection2 True
6159     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6160     Set feature = InsertComponent("P01a", "block", transform, True)
6161     Remember "0", feature
6162     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6163     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6165     doc.ClearSelection2 True
6166     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6167     Set feature = InsertComponent("P02a", "ring", transform, False)
6168     Remember "1", feature
6169     apiInputs = "op=2 inputs(mm)={""kind"": ""assembly"", ""pattern"": {""component"": ""ring"", ""dir1"": {""axis"": ""X"", ""count"": 4, ""spacing"": 70}, ""dir2"": {""axis"": ""Y"", ""count"": 1, ""spacing"": 70}}, ""type"": ""assembly""}"
6170     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6172     doc.ClearSelection2 True
6173     Set axis1 = WorldAxis(1, 0, 0)
6174     Set axis2 = WorldAxis(0, 1, 0)
    stepLabel = currentIdentity & ": ClearSelection2"
6176     doc.ClearSelection2 True
6177     Set feature = components("ring")
    stepLabel = currentIdentity & ": CreateSelectData" & " " & apiInputs & " " & callInputs
6179     Set data = doc.SelectionManager.CreateSelectData()
    stepLabel = currentIdentity & ": Mark"
6181     data.Mark = 1
    stepLabel = currentIdentity & ": Select4" & " " & apiInputs & " " & callInputs
6183     If Not feature.Select4(False, data, False) Then Err.Raise 5, , "Component pattern selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6185     If Not axis1.Select2(True, 2) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6187     If Not axis2.Select2(True, 4) Then Err.Raise 5, , "Component pattern axis selection failed"
    stepLabel = currentIdentity & ": FeatureLinearPattern3"
6189     Set feature = doc.FeatureManager.FeatureLinearPattern3(4, 0.07#, 1, 0.07#, False, False, "", "", False, False)
6190     Remember "2", feature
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
6213     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6214     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6216     doc.ClearSelection2 True
6217     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6218     Set feature = InsertComponent("P01a", "block", transform, True)
6219     Remember "0", feature
6220     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6221     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6223     doc.ClearSelection2 True
6224     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6225     Set feature = InsertComponent("P02a", "ring", transform, False)
6226     Remember "1", feature
6227     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""blue"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
6228     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6230     doc.ClearSelection2 True
6231     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6233     support.MaterialPropertyValues = DoubleValues(Array(0, 0, 1, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6235     doc.GraphicsRedraw2
6236     Set feature = lastFeature
6237     Remember "2", feature
End Sub

Private Sub Build96()
    Dim feature As Object
    Dim support As Object
    Dim transform As Variant
6244     apiInputs = "op=0 inputs(mm)={""insert"": {""at"": [0, 0, 0], ""grounded"": true, ""name"": ""block"", ""recipe"": ""P01a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6245     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6247     doc.ClearSelection2 True
6248     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.0#, 0.0#, 0.0#, 1, 0, 0, 0)
6249     Set feature = InsertComponent("P01a", "block", transform, True)
6250     Remember "0", feature
6251     apiInputs = "op=1 inputs(mm)={""insert"": {""at"": ""off_to_side_default"", ""grounded"": false, ""name"": ""ring"", ""recipe"": ""P02a""}, ""kind"": ""assembly"", ""type"": ""assembly""}"
6252     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6254     doc.ClearSelection2 True
6255     transform = Array(1, 0, 0, 0, 1, 0, 0, 0, 1, 0.1#, 0.0#, 0.0#, 1, 0, 0, 0)
6256     Set feature = InsertComponent("P02a", "ring", transform, False)
6257     Remember "1", feature
6258     apiInputs = "op=2 inputs(mm)={""app"": ""solidworks"", ""kind"": ""app_specific"", ""op"": ""appearance"", ""params"": {""color"": ""green"", ""target"": {""component"": ""block""}}, ""type"": ""app_specific""}"
6259     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6261     doc.ClearSelection2 True
6262     Set support = components("block")
    stepLabel = currentIdentity & ": MaterialPropertyValues"
6264     support.MaterialPropertyValues = DoubleValues(Array(0, 1, 0, 0.3#, 0.8#, 0.3#, 0.3#, 0, 0))
    stepLabel = currentIdentity & ": GraphicsRedraw2"
6266     doc.GraphicsRedraw2
6267     Set feature = lastFeature
6268     Remember "2", feature
End Sub

Private Sub Build97()
    Dim feature As Object
    Dim segment As Object
    Dim p As Variant
    Dim q As Variant
    Dim support As Object
6277     apiInputs = "op=0 inputs(mm)={""dims"": true, ""entities"": [{""a"": [0, 0, 0], ""b"": [40, 0, 0], ""type"": ""line""}, {""a"": [40, 0, 0], ""b"": [40, 0, 5], ""type"": ""line""}, {""a"": [40, 0, 5], ""b"": [5, 0, 5], ""type"": ""line""}, {""a"": [5, 0, 5], ""b"": [5, 0, 30], ""type"": ""line""}, {""a"": [5, 0, 30], ""b"": [0, 0, 30], ""type"": ""line""}, {""a"": [0, 0, 30], ""b"": [0, 0, 0], ""type"": ""line""}], ""kind"": ""sketch"", ""plane"": ""XZ"", ""type"": ""sketch""}"
6278     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6280     doc.ClearSelection2 True
6281     StartSketch "XZ", Nothing, 0.0#
6282     p = LocalPoint(0.0#, 0.0#, 0.0#)
6283     q = LocalPoint(0.04#, 0.0#, 0.0#)
6284     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6285     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6287     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6288     EndEntity
6289     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6291     segment.ConstructionGeometry = False
6292     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6293     p = LocalPoint(0.04#, 0.0#, 0.0#)
6294     q = LocalPoint(0.04#, 0.0#, 0.005#)
6295     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6296     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6298     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6299     EndEntity
6300     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6302     segment.ConstructionGeometry = False
6303     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6304     p = LocalPoint(0.04#, 0.0#, 0.005#)
6305     q = LocalPoint(0.005#, 0.0#, 0.005#)
6306     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6307     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6309     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6310     EndEntity
6311     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6313     segment.ConstructionGeometry = False
6314     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6315     p = LocalPoint(0.005#, 0.0#, 0.005#)
6316     q = LocalPoint(0.005#, 0.0#, 0.03#)
6317     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6318     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6320     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6321     EndEntity
6322     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6324     segment.ConstructionGeometry = False
6325     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6326     p = LocalPoint(0.005#, 0.0#, 0.03#)
6327     q = LocalPoint(0.0#, 0.0#, 0.03#)
6328     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6329     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6331     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6332     EndEntity
6333     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6335     segment.ConstructionGeometry = False
6336     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
6337     p = LocalPoint(0.0#, 0.0#, 0.03#)
6338     q = LocalPoint(0.0#, 0.0#, 0.0#)
6339     callInputs = "coordinates(m)=" & CStr(p(0)) & "," & CStr(p(1)) & "," & CStr(p(2)) & "," & CStr(q(0)) & "," & CStr(q(1)) & "," & CStr(q(2))
6340     BeginEntity
    stepLabel = currentIdentity & ": CreateLine" & " " & apiInputs & " " & callInputs
6342     Set segment = doc.SketchManager.CreateLine(p(0), p(1), p(2), q(0), q(1), q(2))
6343     EndEntity
6344     Require segment, "Sketch entity creation failed"
    stepLabel = currentIdentity & ": ConstructionGeometry"
6346     segment.ConstructionGeometry = False
6347     Dimension segment, Sqr((p(0)-q(0))^2 + (p(1)-q(1))^2 + (p(2)-q(2))^2), q(0), q(1), q(2)
    stepLabel = currentIdentity & ": ClearSelection2"
6349     doc.ClearSelection2 True
    stepLabel = currentIdentity & ": InsertSketch" & " " & apiInputs & " " & callInputs
6351     doc.SketchManager.InsertSketch True
6352     Set feature = NewestFeature()
6353     Remember "0", feature
6354     apiInputs = "op=1 inputs(mm)={""axis"": ""Y"", ""direction"": ""+"", ""distance"": 30, ""extent"": ""distance"", ""kind"": ""extrude"", ""op"": ""new"", ""profile"": ""last"", ""type"": ""extrude""}"
6355     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6357     doc.ClearSelection2 True
6358     Set feature = Ref("last")
    stepLabel = currentIdentity & ": Select2" & " " & apiInputs & " " & callInputs
6360     If Not feature.Select2(False, 0) Then Err.Raise 5, , "Profile selection failed"
    stepLabel = currentIdentity & ": FeatureExtrusion3"
6362     Set feature = doc.FeatureManager.FeatureExtrusion3(True, False, False, 0, 0, 0.03#, 0.03#, False, False, False, False, 0#, 0#, False, False, False, False, False, True, True, 0, 0#, False)
6363     Remember "1", feature
6364     apiInputs = "op=2 inputs(mm)={""at"": [25, 15, 5], ""dia"": 6, ""hole_type"": ""simple"", ""kind"": ""hole"", ""on_face"": {""face"": {""contains"": [25, 15, 5], ""normal"": ""+Z""}}, ""through_all"": true, ""type"": ""hole""}"
6365     callInputs = ""
    stepLabel = currentIdentity & ": ClearSelection2"
6367     doc.ClearSelection2 True
6368     Set support = Geom("face", 0.025#, 0.015#, 0.005#, 0, 0, 1)
6369     HolePosition support, Array(0.025#, 0.015#, 0.005#), Array(0, 0, 1), False
    stepLabel = currentIdentity & ": HoleWizard5"
6371     Set feature = doc.FeatureManager.HoleWizard5(2, 8, 144, "M5", 1, 0.006#, 0.0#, -1, 0, 3.141592653589793#, 0, 0, 0, 0, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, -1.0#, "", False, False, True, False, False, False)
6372     Remember "2", feature
End Sub

Private Sub Build98()

End Sub
